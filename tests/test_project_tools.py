from pathlib import Path
import pytest
from openpyxl import Workbook
from project_tools import *


def p(i,name): return {'sheetId':i,'title':name,'gridProperties':{'rowCount':100,'columnCount':10}}


def test_catalog(tmp_path):
    wb=Workbook(); ws=wb.active
    ws.append(['TIÊU ĐỀ','MÃ TẠM','H_01','SHS_01','SH_02','SHS_02'])
    ws.append(['Khai sinh','TMP1',97,427,98,428]); ws.append(['Khai tử','TMP2',None,428,None,429.1]); path=tmp_path/'dm.xlsx'; wb.save(path)
    cat=read_catalog(path); assert cat['records'][1]['aliases']=={'01':'97-428','02':'98-429.1'}
    assert cat['records'][0]['temp']=='TMP1'


def test_catalog_combined(tmp_path):
    wb=Workbook(); ws=wb.active; ws.append(['TIÊU ĐỀ MÃ TẠM','SH_01','SHS_01']); ws.append(['ABC',1,1]); path=tmp_path/'a.xlsx'; wb.save(path)
    r=read_catalog(path)['records'][0]; assert r['temp']==r['title']=='ABC'


def test_identity_and_conflict(tmp_path):
    s=ProjectState(tmp_path,'id'); s.data['catalog']={'records':[dict(base='1-1',aliases={'01':'1-1','02':'1-2'},temp='',title=''),dict(base='1-2',aliases={'01':'1-2','02':'1-3'},temp='',title='')]}
    s.observe([p(1,'1-2')]); r,m,u=s.compare([p(1,'1-2')],'all'); assert r[0]['status']=='Mơ hồ' and len(u)==2 and not m
    s.bind(1,'1-1'); guid=s.data['bindings']['1']['guid']; s.observe([p(1,'other')]); s=ProjectState(tmp_path,'id'); assert s.data['bindings']['1']['guid']==guid
    r,m,u=s.compare([p(1,'other')],'all'); assert r[0]['record']['base']=='1-1' and m[0]['base']=='1-2'
    assert any(h['before']=='1-2' and h['after']=='other' for h in s.data['history'])
    assert not ProjectState(tmp_path,'other').data['bindings']


def test_rename():
    assert clean_name(' Bản sao của  46 - 167,1  ','Bản sao của ')=='46-167.1'
    with pytest.raises(ValueError): plan_renames([p(1,'a'),p(2,'b')],{1:'b'})
    assert len(plan_renames([p(1,'a'),p(2,'b')],{1:'b',2:'a'}))==4


def test_stats():
    rows=[['header'],[],[],[],[1,'x'],[],[3,'y'],[4]]
    assert count_rows(rows)==4
    r=sequence_request(p(1,'1-1'),rows,'A5')['updateCells']; assert r['start']['rowIndex']==4 and len(r['rows'])==3
    assert r['rows'][-1]['values'][0]['userEnteredValue']['numberValue']==3
    assert [x['title'] for x in range_tabs([p(1,'2-10'),p(2,'2-2'),p(3,'2-3')],'2-2','2-10')]==['2-2','2-3','2-10']
