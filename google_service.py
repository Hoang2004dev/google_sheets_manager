from __future__ import annotations
import json
import time
import uuid
from datetime import datetime
from pathlib import Path
from core import key, rename_requests, signature, POLICIES

SCOPES = ['https://www.googleapis.com/auth/spreadsheets',
          'https://www.googleapis.com/auth/drive.metadata.readonly',
          'https://www.googleapis.com/auth/drive.file']

MIMES = {'.xlsx': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
         '.xlsm': 'application/vnd.ms-excel.sheet.macroEnabled.12', '.xls': 'application/vnd.ms-excel'}


def login(credentials: Path, token: Path, force: bool = False):
    from google.auth.transport.requests import Request
    from google.oauth2.credentials import Credentials
    from google_auth_oauthlib.flow import InstalledAppFlow
    from googleapiclient.discovery import build
    cfg = json.loads(credentials.read_text(encoding='utf-8-sig'))
    if 'installed' not in cfg:
        raise ValueError('Cần OAuth Client ID loại Desktop app, không phải Web app/service account.')
    creds = None
    if token.exists() and not force:
        try:
            creds = Credentials.from_authorized_user_file(str(token), SCOPES)
            if creds.client_id != cfg['installed']['client_id']:
                creds = None
            if creds and not creds.valid and creds.refresh_token:
                creds.refresh(Request())
        except Exception:
            creds = None
    if not creds or not creds.valid:
        flow = InstalledAppFlow.from_client_secrets_file(str(credentials), SCOPES)
        creds = flow.run_local_server(port=0, timeout_seconds=180, prompt='select_account consent', access_type='offline')
    if creds.granted_scopes and not set(SCOPES).issubset(creds.granted_scopes):
        raise PermissionError('Chưa cấp đủ quyền Sheets/Drive cho app.')
    token.parent.mkdir(parents=True, exist_ok=True)
    tmp = token.with_suffix('.tmp')
    tmp.write_text(creds.to_json(), encoding='utf-8')
    try:
        tmp.chmod(0o600)
    except OSError:
        pass
    tmp.replace(token)
    return GoogleService(build('sheets', 'v4', credentials=creds, cache_discovery=False), build('drive', 'v3', credentials=creds, cache_discovery=False))


class GoogleService:
    def __init__(self, sheets, drive):
        self.sheets = sheets
        self.drive = drive
        self.last_write = 0.0

    def account(self):
        return self.drive.about().get(fields='user(displayName,emailAddress)').execute(num_retries=3).get('user', {})

    def metadata(self, sid):
        obj = self.sheets.spreadsheets().get(spreadsheetId=sid, fields='spreadsheetId,properties(title),sheets(properties(sheetId,title,index,hidden,sheetType,gridProperties))').execute(num_retries=3)
        tabs = {key(x['properties']['title']): x['properties'] for x in obj.get('sheets', [])}
        return obj['properties']['title'], tabs

    def access(self, sid):
        name, tabs = self.metadata(sid)
        try:
            info = self.drive.files().get(fileId=sid, supportsAllDrives=True, fields='capabilities(canEdit),trashed,mimeType').execute(num_retries=3)
            if info.get('trashed'):
                return name, tabs, False, 'Trang tính nằm trong thùng rác.'
            can_edit = info.get('capabilities', {}).get('canEdit', False)
            return name, tabs, can_edit, 'Có quyền chỉnh sửa' if can_edit else 'Chỉ xem / không có quyền sửa'
        except Exception as exc:
            return name, tabs, False, f'Đọc được nhưng chưa xác minh quyền ghi: {exc}'

    def write(self, request):
        # Non-idempotent operations are never blindly retried.
        delay = 2.2 - (time.monotonic() - self.last_write)
        if delay > 0:
            time.sleep(delay)
        self.last_write = time.monotonic()
        return request.execute(num_retries=0)

    def upload(self, sid, entry, policy, log):
        from googleapiclient.http import MediaFileUpload
        if policy not in POLICIES:
            raise ValueError('Chính sách không hợp lệ.')
        if entry.error or entry.status == 'Trùng nội bộ':
            raise ValueError('File lỗi hoặc trùng nội bộ.')
        if signature(entry.path) != entry.signature:
            raise ValueError('File đã thay đổi sau khi quét. Hãy quét lại.')
        _, remote, editable, reason = self.access(sid)
        if not editable:
            raise PermissionError(reason)
        planned = [(src, dest) for src, dest in entry.targets if policy != 'skip' or key(dest) not in remote]
        skipped = len(entry.targets) - len(planned)
        if not planned:
            return 0, skipped, []
        temp_id = None
        copied = 0
        problems = []
        temp_name = '_ESM_TEMP_' + uuid.uuid4().hex
        try:
            media = MediaFileUpload(str(entry.path), mimetype=MIMES[entry.path.suffix.lower()], resumable=False)
            try:
                tmp = self.write(self.drive.files().create(body={'name': temp_name, 'mimeType': 'application/vnd.google-apps.spreadsheet'}, media_body=media, fields='id'))
                temp_id = tmp['id']
            except Exception as exc:
                raise RuntimeError(f'Không xác nhận được import. Nếu file tạm đã được tạo, tìm {temp_name} trên Drive. {exc}') from exc
            _, source = self.metadata(temp_id)
            for src, desired in planned:
                new_id = None
                try:
                    if key(src) not in source:
                        raise ValueError(f'Google đổi/mất tên tab nguồn {src!r}; không tự đoán tab.')
                    _, remote = self.metadata(sid)
                    existing = remote.get(key(desired))
                    if existing and policy == 'skip':
                        skipped += 1
                        continue
                    response = self.write(self.sheets.spreadsheets().sheets().copyTo(spreadsheetId=temp_id, sheetId=source[key(src)]['sheetId'], body={'destinationSpreadsheetId': sid}))
                    new_id = response['sheetId']
                    # Re-read after copy, including concurrent edits and generated title.
                    _, remote = self.metadata(sid)
                    new_props = next((p for p in remote.values() if p['sheetId'] == new_id), None)
                    if not new_props:
                        raise RuntimeError('Không xác nhận được tab vừa sao chép.')
                    other = {k: v for k, v in remote.items() if v['sheetId'] != new_id}
                    existing = other.get(key(desired))
                    if existing and policy == 'skip':
                        # Never delete any remote tab automatically, even a newly copied one.
                        raise RuntimeError('Tab đích vừa xuất hiện trong lúc sao chép; giữ bản sao để kiểm tra.')
                    requests, actual, backup = rename_requests(new_id, desired, existing, set(other), policy, datetime.now().strftime('%Y%m%d-%H%M%S'))
                    self.write(self.sheets.spreadsheets().batchUpdate(spreadsheetId=sid, body={'requests': requests}))
                    copied += 1
                    log(f'  ✓ {src} → {actual}' + (f' | bản cũ: {backup}' if backup else ''))
                except Exception as exc:
                    msg = f'{src}: {exc}'
                    if new_id is not None:
                        msg += f' | Kiểm tra tab gid={new_id}; có thể đã sao chép/đổi tên.'
                    else:
                        msg += ' | Nếu copyTo đã gửi, kiểm tra tab Copy of… trước khi chạy lại.'
                    problems.append(msg)
                    log('  ! ' + msg)
        finally:
            if temp_id:
                try:
                    self.write(self.drive.files().update(fileId=temp_id, body={'trashed': True}, fields='id,trashed'))
                except Exception as exc:
                    msg = f'Không dọn được file tạm {temp_name} ({temp_id}): {exc}'
                    problems.append(msg)
                    log('  ! ' + msg)
        return copied, skipped, problems
