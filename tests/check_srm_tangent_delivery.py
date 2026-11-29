"""Check the historical20261130 SRM delivery, source snapshot and raw logs.
Current source is checked separately by check_open_issue_delivery.py.

Offline package verification only; native regression reports retain the exact
workbook hashes of the build that actually ran each fixture.
"""
from pathlib import Path
import csv, hashlib, io, json, math, re, zipfile
from oletools.olevba import VBA_Parser
from check_embedded_sources import normalize

root=Path(__file__).resolve().parents[1]
evidence=json.loads((root/'docs/verification/srm_tangent_1m_20261130.json').read_text(encoding='utf8'))
archive=root/evidence['archive']
assert hashlib.sha256(archive.read_bytes()).hexdigest()==evidence['archive_sha256']

def code(data):
    p=VBA_Parser('verified.xlsm',data=data)
    result={name:normalize(source) for _,_,name,source in p.extract_macros()}
    p.close()
    return result

with zipfile.ZipFile(archive) as z:
    assert z.testzip() is None
    base=z.namelist()[0].split('/')[0]+'/'
    def read(name): return z.read(base+name)
    def obj(name): return json.loads(read(name))
    def rows(name): return list(csv.DictReader(io.StringIO(read(name).decode('cp932'))))
    for name,digest in obj('ファイル照合.json').items():
        assert hashlib.sha256(read(name)).hexdigest()==digest,name
    run=obj('実行記録.json');v=run['result']
    assert run['status']=='completed' and v['analysis_ok'] and v['result_status']=='PASS'
    assert v==evidence['result']
    assert v['fos_interpretation']=='NUMERICAL_BRACKET' and v['fos_bracket']
    assert abs(v['fos_pass']-1.25)<1e-12 and abs(v['fos_fail']-1.2625)<1e-12
    assert 0<v['fos_width']<=run['settings']['SRM_TOL']==.02
    assert abs(v['FSS']-v['fos_pass'])<1e-12
    assert run['verified_failure_reuse_count']==2 and run['all_expected_reuse_records_consumed']
    assert not run['verified_failure_reuse']['successful_states_reused']
    assert run['checked_material_cohesion_kpa']=={'11':6000,'12':6000}
    assert run['checked_build_and_convergence']==[evidence['build'],1e-5,1e-4,1e-8,50,4]
    assert run['analysis_input_cells_identical_to_source']
    assert run['nodes']==24568 and run['elements']==12117
    assert hashlib.sha256(read('soilfem_band_fast_x64.dll')).hexdigest()==evidence['dll_sha256']
    result_data=read('2DSoilFEM_1m_SRM解析結果.xlsm')
    assert hashlib.sha256(result_data).hexdigest()==evidence['result_workbook_sha256']
    seed_names=[n[len(base):] for n in z.namelist() if n.startswith(base+'再解析用入力/') and n.endswith('.xlsm')]
    assert len(seed_names)==1
    source_data=read(seed_names[0])
    assert hashlib.sha256(source_data).hexdigest()==run['source_sha256']==evidence['source_workbook_sha256']
    embedded=code(result_data)
    assert embedded==code(source_data)
    paths=list((root/'src/vba').glob('*.bas'))+[root/'src/vba/ThisWorkbook.cls']
    catalog=json.loads((root/'src/vba/modules.json').read_text(encoding='utf-8-sig'))
    assert len(paths)==len(catalog)==54
    assert {p.stem for p in paths}=={v['name'] for v in catalog}
    for p in paths:
        assert normalize(read('修正ソース/'+p.name).decode('utf-8-sig'))==embedded[p.name],p.name
    assert not any(name.startswith('QA') for name in embedded)

    # V4 constitutive numerical source is unchanged inV5; only the explicitly
    # declared optional reuse hooks and failure-diagnostic procedure differ.
    old_data=read('修正・検証記録/再利用した未収束試行の原記録/過去V4_入力.xlsm')
    proof=obj('検証済み試行の再利用.json')
    assert hashlib.sha256(old_data).hexdigest()==proof['old_source_sha256']
    old=code(old_data);assert old.keys()==embedded.keys()
    engine=embedded['FEMEngine.bas']
    for before,after in reversed(obj('修正・検証記録/fs13_fix_v5/reuse_patches.json')):
        before,after=normalize(before),normalize(after)
        assert engine.count(after)==1
        engine=engine.replace(after,before)
    pattern=r'(?ms)^private sub p3recordrejectedattempt\b.*?^end sub'
    new_proc=re.search(pattern,engine).group()
    assert 'analysiserrornumber = vbobjecterror + 3202' in new_proc
    engine=engine.replace(new_proc,re.search(pattern,old['FEMEngine.bas']).group())
    assert engine==old['FEMEngine.bas']
    for name,current in embedded.items():
        if name=='FEMEngine.bas':continue
        if name=='FEMCore.bas':current=current.replace(evidence['build'],'20261129_SRM_TANGENT_FIX_04')
        assert current==old[name],name
    for name,count in [('classification_native.json',7),('reuse_native.json',13)]:
        report=json.loads((root/evidence['evidence_directory']/name).read_text(encoding='utf8'))
        assert report['passed'] and len(report['records'])==count
        assert report['source_sha256']==evidence['source_workbook_sha256']
    fixtures=json.loads((root/evidence['evidence_directory']/'existing_native_fixtures.json').read_text(encoding='utf8'))
    assert len(fixtures)==5 and all(v['passed'] for v in fixtures)
    audit=obj('修正・検証記録/fs13_fix_v5/audit.json')
    assert audit['input_cells_identical']==710691 and audit['compile_passed']
    assert audit['all_nonversion_constants_identical']
    assert audit['final_global_convergence_and_symmetry_threshold_unchanged']

    logs='2DSoilFEM_1m_SRM解析結果_out/'
    attempts=rows(logs+'increment_summary.csv')
    assert all(int(r['iterations'])<=50 for r in attempts)
    accepted=[r for r in attempts if r['accepted']=='True']
    assert len(accepted)==82
    for r in accepted:
        residual=float(r['relative_residual'])
        assert residual<=1e-5
        if int(r['iterations'])>0:assert float(r['correction_ratio'])<=1e-4 or residual<=1e-8
    lower=[r for r in accepted if r['srm_stage']=='2' and abs(float(r['fs'])-1.25)<1e-12]
    assert len(lower)==52 and float(lower[-1]['lambda_target'])==1
    upper=[r for r in attempts if abs(float(r['fs'])-1.2625)<1e-12]
    assert len(upper)==9 and sum(int(r['iterations']) for r in upper)==450
    assert not any(r['accepted']=='True' for r in upper)
    assert upper[-1]['outcome']=='FINAL_FAILURE' and int(upper[-1]['retry_count'])==8
    assert float(upper[-1]['relative_residual'])>1e-5
    events=rows(logs+'solver_events.csv')
    assert sum(r['event']=='VERIFIED_SRM_FAILURE_REUSE' for r in events)==2
    assert not any(r['event']=='P2_MATERIAL_REJECT' for r in events)
    nodes=rows(logs+'stg02_SRM/node.csv')
    assert len(nodes)==24568
    norm=max(math.hypot(float(r['ux']),float(r['uy'])) for r in nodes)
    assert abs(norm-15.203824212264458)<1e-10
    final=obj('修正・検証記録/最終検証.json')
    assert final['passed'] and final['saved_result_state_fs']==v['FSS']

print('PASS: archived54 VBA modules and delivery hashes; original input/criteria;82 accepted increments; fresh bracket1.25..1.2625; explicit2 historical failed outcomes;25 native regression records')
