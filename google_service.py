from __future__ import annotations
import json
import time
import uuid
from datetime import datetime
from pathlib import Path
from core import POLICIES, content_requests, key, rename_requests, signature
from platform_support import private_write

SCOPES = ['https://www.googleapis.com/auth/spreadsheets',
          'https://www.googleapis.com/auth/drive.readonly',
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
            saved_scopes = json.loads(token.read_text(encoding='utf-8')).get('scopes') or []
            if not set(SCOPES).issubset(saved_scopes):
                raise ValueError('Cần cấp lại quyền để sao lưu XLSX.')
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
    private_write(token, creds.to_json())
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
        tabs = {}
        for sheet in obj.get('sheets', []):
            properties = sheet['properties']
            normalized = key(properties['title'])
            if normalized in tabs:
                normalized += '\x00' + str(properties['sheetId'])
            tabs[normalized] = properties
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

    def column_widths(self, sid, sheet):
        sheet_id = sheet['sheetId']
        columns = sheet['gridProperties']['columnCount']
        response = self.sheets.spreadsheets().getByDataFilter(
            spreadsheetId=sid,
            body={'dataFilters': [{'gridRange': {
                'sheetId': sheet_id, 'startRowIndex': 0, 'endRowIndex': 1,
                'startColumnIndex': 0, 'endColumnIndex': columns}}]},
            fields='sheets(properties(sheetId),data(startColumn,columnMetadata(pixelSize)))',
        ).execute(num_retries=3)
        for item in response.get('sheets', []):
            if item['properties']['sheetId'] == sheet_id:
                widths = [None] * columns
                for grid in item.get('data', []):
                    for index, column in enumerate(grid.get('columnMetadata', []), grid.get('startColumn', 0)):
                        widths[index] = column.get('pixelSize')
                return widths
        raise ValueError('Không đọc được kích thước cột của tab vừa sao chép.')

    @staticmethod
    def matching_tab(tabs, title):
        matches = [p for p in tabs.values() if key(p['title']) == key(title)]
        if len(matches) > 1:
            raise ValueError(f'Tên {title!r} khớp nhiều tab. Hãy đổi tên trước khi tải lên.')
        return matches[0] if matches else None

    def upload(self, sid, entry, policy, log, history=None, account=''):
        if policy not in POLICIES:
            raise ValueError('Chính sách không hợp lệ.')
        planned = list(entry.targets)
        if entry.error or entry.status == 'Trùng nội bộ':
            raise ValueError('File lỗi hoặc trùng nội bộ.')
        if not planned:
            return 0, 0, []
        try:
            if signature(entry.path) != entry.signature:
                raise ValueError('File đã thay đổi sau khi quét. Hãy quét lại.')
            _, remote, editable, reason = self.access(sid)
            if not editable:
                raise PermissionError(reason)
            existing_tabs = [self.matching_tab(remote, destination) for _, destination in planned]
        except Exception as exc:
            if history:
                history.add(sid, account, entry.path.name, ', '.join(t for _, t in planned), policy, 'Lỗi', str(exc))
            raise
        if policy == 'skip' and any(existing_tabs):
            message = 'File có tên sheet đã tồn tại. Hãy chọn chế độ tải lên khác.'
            if history:
                history.add(sid, account, entry.path.name, ', '.join(t for _, t in planned), policy, 'Bị chặn', message)
            raise ValueError(message)

        from googleapiclient.http import MediaFileUpload

        temp_id = None
        copied = blocked = 0
        problems = []
        run_id = uuid.uuid4().hex
        temp_name = '_ESM_TEMP_' + run_id
        events = {}
        sent = set()
        try:
            if history:
                for _, desired in planned:
                    events[desired] = history.add(sid, account, entry.path.name, desired, policy,
                                                  'Đang xử lý / chưa xác nhận', run_id=run_id)
            media = MediaFileUpload(str(entry.path), mimetype=MIMES[entry.path.suffix.lower()], resumable=False)
            try:
                tmp = self.write(self.drive.files().create(
                    body={'name': temp_name, 'mimeType': 'application/vnd.google-apps.spreadsheet'},
                    media_body=media, fields='id'))
                temp_id = tmp['id']
            except Exception as exc:
                raise RuntimeError(f'Không xác nhận được import. Nếu file tạm đã được tạo, tìm {temp_name} trên Drive. {exc}') from exc

            _, source = self.metadata(temp_id)
            if policy == 'skip':
                _, remote = self.metadata(sid)
                if any(self.matching_tab(remote, dest) for _, dest in planned):
                    message = 'Tên tab đích vừa xuất hiện; dừng trước khi sao chép.'
                    if history:
                        for desired in list(events):
                            history.finish(events[desired], 'Bị chặn', message)
                            del events[desired]
                    log('  ! ' + message)
                    return 0, len(planned), problems
            for src, desired in planned:
                new_id = None
                try:
                    source_tab = self.matching_tab(source, src)
                    if not source_tab:
                        raise ValueError(f'Google đổi hoặc mất tên tab nguồn {src!r}.')
                    _, remote = self.metadata(sid)
                    existing = self.matching_tab(remote, desired)
                    if existing and policy == 'skip':
                        blocked += 1
                        raise ValueError('Tab đích vừa xuất hiện; chặn đẩy trùng tên.')
                    original_id = existing['sheetId'] if existing else None
                    sent.add(desired)
                    response = self.write(self.sheets.spreadsheets().sheets().copyTo(
                        spreadsheetId=temp_id, sheetId=source_tab['sheetId'], body={'destinationSpreadsheetId': sid}))
                    new_id = response['sheetId']

                    _, remote = self.metadata(sid)
                    new_props = next((p for p in remote.values() if p['sheetId'] == new_id), None)
                    if not new_props:
                        raise RuntimeError('Không xác nhận được tab vừa sao chép.')
                    other = {k: p for k, p in remote.items() if p['sheetId'] != new_id}
                    existing = self.matching_tab(other, desired)
                    current_id = existing['sheetId'] if existing else None
                    if policy in ('replace', 'content', 'backup') and current_id != original_id:
                        raise RuntimeError('Sheet đích đã thay đổi trong lúc đẩy; giữ bản sao để kiểm tra.')
                    if existing and policy == 'skip':
                        raise RuntimeError('Tab đích vừa xuất hiện trong lúc sao chép; giữ bản sao để kiểm tra.')
                    result_id = new_id
                    if policy == 'content' and existing:
                        if existing.get('sheetType', 'GRID') != 'GRID':
                            raise ValueError('Chỉ thay thế nội dung sheet dạng lưới.')
                        requests = content_requests(new_props, existing, self.column_widths(sid, new_props))
                        actual, backup, result_id = existing['title'], None, existing['sheetId']
                    else:
                        titles = {key(p['title']) for p in other.values()}
                        requests, actual, backup = rename_requests(
                            new_id, desired, existing, titles, 'skip' if policy == 'content' else policy,
                            datetime.now().strftime('%Y%m%d-%H%M%S'))
                    self.write(self.sheets.spreadsheets().batchUpdate(spreadsheetId=sid, body={'requests': requests}))
                except Exception as exc:
                    msg = f'{src}: {exc}'
                    if new_id is not None:
                        msg += f' | Kiểm tra tab gid={new_id}; có thể đã sao chép hoặc đổi tên.'
                    elif desired in sent:
                        msg += ' | Kiểm tra tab vừa sao chép trước khi chạy lại.'
                    problems.append(msg)
                    log('  ! ' + msg)
                    if history:
                        history.finish(events[desired], 'Chưa xác nhận' if desired in sent else 'Lỗi', msg)
                        del events[desired]
                else:
                    copied += 1
                    if history:
                        history.finish(events[desired], 'Thành công', f'{actual} | gid={result_id}')
                        del events[desired]
                    log(f'  ✓ {src} → {actual}' + (f' | bản cũ: {backup}' if backup else ''))
        finally:
            if temp_id:
                try:
                    self.write(self.drive.files().update(fileId=temp_id, body={'trashed': True}, fields='id,trashed'))
                except Exception as exc:
                    msg = f'Không dọn được file tạm {temp_name} ({temp_id}): {exc}'
                    problems.append(msg)
                    log('  ! ' + msg)
            if history:
                for dest, event in events.items():
                    history.finish(event, 'Chưa xác nhận' if dest in sent else 'Lỗi',
                                   'Lượt đẩy chưa hoàn tất; xem nhật ký trước khi thử lại.')
        return copied, blocked, problems

    def delete_sheets(self, sid, selected):
        _, remote, editable, reason = self.access(sid)
        if not editable:
            raise PermissionError(reason)
        current = {p['sheetId']: p for p in remote.values()}
        chosen = {p['sheetId']: p['title'] for p in selected}
        if not chosen:
            raise ValueError('Hãy chọn sheet cần xóa.')
        if any(i not in current or current[i]['title'] != title for i, title in chosen.items()):
            raise ValueError('Danh sách sheet đã thay đổi. Hãy kiểm tra quyền và chọn lại.')
        if not any(i not in chosen and not p.get('hidden') for i, p in current.items()):
            raise ValueError('Phải giữ lại ít nhất một sheet hiển thị.')
        self.write(self.sheets.spreadsheets().batchUpdate(spreadsheetId=sid, body={'requests': [
            {'deleteSheet': {'sheetId': identifier}} for identifier in chosen]}))
