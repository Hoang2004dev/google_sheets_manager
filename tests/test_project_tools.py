import pytest
from project_tools import ProjectState, clean_name, count_rows, plan_renames, range_tabs, save_json, sequence_request


def p(i,name): return {'sheetId':i,'title':name,'gridProperties':{'rowCount':100,'columnCount':10}}


def test_existing_project_data_survives_preference_changes(tmp_path):
    state = ProjectState(tmp_path, 'id')
    assert state.data == {'counts': {}}
    legacy = {'catalog': {'records': [{'base': '1-1'}]}, 'history': [{'after': '1-1'}],
              'bindings': {'1': {'guid': 'old'}}, 'counts': {'1': 25}}
    save_json(state.path, legacy)
    state = ProjectState(tmp_path, 'id')
    state.data['prefs'] = {'auto_sync': False}
    state.save()
    assert ProjectState(tmp_path, 'id').data == {**legacy, 'prefs': {'auto_sync': False}}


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
