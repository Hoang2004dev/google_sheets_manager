import tempfile
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import Mock

import pytest

from core import rename_requests, content_requests, signature
from google_service import GoogleService
from upload_history import UploadHistory
from sheet_ops import plan_scan


def props(i, name, index=0):
    return dict(sheetId=i, title=name, index=index, gridProperties=dict(rowCount=10, columnCount=8))


def test_new_suffix_and_collision():
    old=props(1,'5-6')
    requests,actual,_=rename_requests(2,'5-6',old,{'5-6','5-6 (mới)'},'new','')
    assert actual=='5-6 (mới) (2)'
    assert all('deleteSheet' not in r for r in requests)
    assert rename_requests(2,'5-6',None,set(),'new','')[1]=='5-6 (mới)'
    long_title = rename_requests(2, 'a' * 100, None, set(), 'new', '')[1]
    assert len(long_title) == 100
    numbered = rename_requests(2, 'a' * 100, None, {long_title}, 'new', '')[1]
    assert len(numbered) == 100 and numbered.endswith(' (mới) (2)')


def test_replace_deletes_correct_id_and_restores_index():
    requests,actual,_=rename_requests(2,'5-6',props(1,'5-6',3),{'5-6'},'replace','')
    assert requests[0]=={'deleteSheet':{'sheetId':1}}
    assert requests[1]['updateSheetProperties']['properties']=={'sheetId':2,'index':3}
    assert actual=='5-6'


def test_content_preserves_target_id_and_clears_old_tail():
    old,new=props(1,'5-6'),props(2,'copy')
    old['gridProperties']['rowCount']=100
    requests=content_requests(new,old)
    assert requests[0]['updateSheetProperties']['properties']['gridProperties']['rowCount']==100
    assert requests[2]['updateCells']['range']=={'sheetId':1}
    copies=[r['copyPaste'] for r in requests if 'copyPaste' in r]
    assert all(r['source']['sheetId']==2 and r['destination']['sheetId']==1 for r in copies)
    assert requests[-1]=={'deleteSheet':{'sheetId':2}}
    assert not any(r.get('deleteSheet',{}).get('sheetId')==1 for r in requests)


def test_history_is_persistent_and_isolated_and_counts_runs():
    with tempfile.TemporaryDirectory() as d:
        path=Path(d)/'history.db'; h=UploadHistory(path)
        for target in ['a','b']:
            event=h.add('one','me','File.xlsx',target,'new','Đang xử lý',run_id='same')
            h.finish(event,'Thành công')
        h.add('two','me','File.xlsx','a','new','Thành công')
        h.add('one','me','File.xlsx','a','new','Chưa xác nhận')
        h=UploadHistory(path)
        assert h.summaries('one')==({'file.xlsx':1},{'file.xlsx':'Chưa xác nhận'})
        assert len(h.rows('two'))==1
        assert h.rows('unknown')==[]


def test_default_blocks_partial_duplicate_before_import():
    with tempfile.TemporaryDirectory() as d:
        path=Path(d)/'File.xlsx'; path.write_bytes(b'placeholder')
        entry=SimpleNamespace(path=path,signature=signature(path),error='',status='Có một phần',targets=[('A','a'),('B','b')])
        s=GoogleService(Mock(),Mock())
        s.access=lambda sid: ('test',{'a':props(1,'a')},True,'')
        with pytest.raises(ValueError,match='đã tồn tại'): s.upload('id',entry,'skip',lambda s:None)
        assert not s.drive.mock_calls and not s.sheets.mock_calls


def test_delete_rechecks_identity_and_keeps_visible_sheet():
    s=GoogleService(Mock(),None)
    s.access=lambda sid: ('test',{'a':props(1,'a'),'b':dict(props(2,'b'),hidden=True)},True,'')
    with pytest.raises(ValueError,match='hiển thị'): s.delete_sheets('id',[props(1,'a')])
    with pytest.raises(ValueError,match='thay đổi'): s.delete_sheets('id',[props(1,'renamed')])
    s.write=Mock()
    s.delete_sheets('id',[props(2,'b')])
    assert s.write.call_count==1


def test_scan_marks_unknown_and_missing_text_without_brackets():
    raw=[['KHÔNG CÓ','không rõ','[không có]','Không   rõ','không còn','akhông có']]
    plan=plan_scan(props(1,'test'),raw,raw)
    assert 'ô đỏ 4' in plan.detail


@pytest.mark.parametrize('policy', ['new','replace','content'])
@pytest.mark.parametrize('lost_response', [False,True])
def test_upload_modes_and_audit_end_to_end(tmp_path, policy, lost_response):
    path=tmp_path/'5-6.xlsx'; path.write_bytes(b'placeholder')
    entry=SimpleNamespace(path=path,signature=signature(path),error='',status='Đã có',targets=[('Sheet1','5-6')])
    remote={'5-6':props(1,'5-6')}
    batches=[]
    class Request:
        def __init__(self, call): self.call=call
        def execute(self,num_retries=0):
            assert num_retries in (0, 3)
            return self.call()
    class API:
        def spreadsheets(self): return self
        def sheets(self): return self
        def files(self): return self
        def create(self, **kwargs): return Request(lambda: {'id':'temporary'})
        def update(self, **kwargs): return Request(lambda: {})
        def copyTo(self, **kwargs):
            def copy():
                remote['copy']=props(2,'copy')
                return {'sheetId':2}
            return Request(copy)
        def getByDataFilter(self, **kwargs):
            grid = kwargs['body']['dataFilters'][0]['gridRange']
            assert grid['sheetId'] == 2
            assert kwargs['fields'] == 'sheets(properties(sheetId),data(startColumn,columnMetadata(pixelSize)))'
            return Request(lambda: {'sheets': [{
                'properties': {'sheetId': 2}, 'data': [{'columnMetadata': [{'pixelSize': 150}] * 8}]
            }]})
        def batchUpdate(self, **kwargs):
            def batch():
                batches.append(kwargs['body']['requests'])
                if lost_response: raise TimeoutError('Response lost after write')
                return {}
            return Request(batch)
    api=API(); service=GoogleService(api,api)
    service.access=lambda sid: ('Test',remote.copy(),True,'')
    service.metadata=lambda sid: ('Test',{'sheet1':props(9,'Sheet1')} if sid=='temporary' else remote.copy())
    service.write=lambda request:request.execute(num_retries=0)
    h=UploadHistory(tmp_path/'history.db')
    result=service.upload('destination',entry,policy,lambda s:None,h,'me')
    if lost_response:
        assert result[0]==0 and len(result[2])==1
        assert h.summaries('destination')==({},{'5-6.xlsx':'Chưa xác nhận'})
        assert len(batches)==1
        return
    assert result==(1,0,[])
    assert h.summaries('destination')==({'5-6.xlsx':1},{'5-6.xlsx':'Thành công'})
    requests=batches[0]
    if policy=='new': assert requests[-1]['updateSheetProperties']['properties']['title']=='5-6 (mới)'
    if policy=='replace': assert requests[0]=={'deleteSheet':{'sheetId':1}}
    if policy == 'content':
        assert requests[-1] == {'deleteSheet': {'sheetId': 2}}
        widths = [r['updateDimensionProperties'] for r in requests if 'updateDimensionProperties' in r]
        assert widths == [{
            'range': {'sheetId': 1, 'dimension': 'COLUMNS', 'startIndex': 0, 'endIndex': 8},
            'properties': {'pixelSize': 150}, 'fields': 'pixelSize',
        }]
        assert {r['copyPaste']['pasteType'] for r in requests if 'copyPaste' in r} == {
            'PASTE_NORMAL', 'PASTE_DATA_VALIDATION',
        }


def test_delete_ui_requires_confirmation(tmp_path, monkeypatch):
    import tkinter as tk
    from app import App
    try: app=App()
    except tk.TclError as exc: pytest.skip(str(exc))
    try:
        app.withdraw(); app.sid='destination'; app.editable=True
        app.history=UploadHistory(tmp_path/'history.db')
        app.remote={'a':props(1,'a'),'b':props(2,'b')}; app.render_remote()
        app.remote_tree.selection_set('1')
        launch=Mock(); app.launch=launch
        confirmation=Mock(return_value=False)
        monkeypatch.setattr('app.messagebox.askyesno',confirmation)
        app.delete_remote_sheets()
        confirmation.assert_called_once()
        launch.assert_not_called()
        confirmation.return_value=True
        app.delete_remote_sheets()
        launch.assert_called_once()
    finally: app.destroy()
