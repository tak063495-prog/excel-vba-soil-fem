"""Read-only integrity, embedded-code and evidence audit of deformation ZIP."""
from pathlib import Path
import argparse,hashlib,json,zipfile
from workbook_audit import modules
from check_embedded_sources import normalize
from deformation_delivery_contract import check_required_payload, check_review_evidence
p=argparse.ArgumentParser();p.add_argument('archive',type=Path);p.add_argument('--out',type=Path,required=True);a=p.parse_args()
with zipfile.ZipFile(a.archive) as z:
    names=z.namelist();assert len(names)==len(set(names))
    check_required_payload(z)
    assert all(not v.startswith(('/', '\\')) and '..' not in Path(v).parts for v in names)
    manifest=json.loads(z.read('checksums.json'));assert set(names)==set(manifest)|{'checksums.json'}
    for name,digest in manifest.items():assert hashlib.sha256(z.read(name)).hexdigest()==digest,name
    catalog=json.loads(z.read('src/vba/modules.json'));expected={v['file']:normalize(z.read('src/vba/'+v['file']).decode('utf-8-sig')) for v in catalog};registered=len(expected);assert registered in {61,64} and len(catalog)==registered
    assert 'FEMDeformation.bas' in expected
    if registered==64:assert {'FEMRestartNumerics.bas','FEMGround.bas','FEMJointHistory.bas'}<=set(expected)
    core=json.loads(z.read('evidence/core.json'));staging=json.loads(z.read('evidence/staging.json'));build=json.loads(z.read('evidence/build.json'));audit=json.loads(z.read('evidence/compatibility.json'));initial=json.loads(z.read('evidence/1m_initialization.json'))
    ui=json.loads(z.read('evidence/ui.json'));assert ui['passed'] and ui['active_node_flags_checked']
    assert all(v['passed'] for v in [core,staging,build,audit,initial])
    core_names={'elastic_reference_resume','elastic_without_reference','elastic_refined','elastic_t6','elastic_concrete','elastic_rcm_off','elastic_native','plastic_cycle','plastic_cycle_control','plastic_steps_1','plastic_steps_20','reject_davis','reject_fixed_fs','reject_srm','reject_reset','legacy_srm_new','legacy_srm_old'}
    stage_names={'k0_q8','k0_t6','k0_japanese','k0_layers','birth_death_q8','birth_death_t6','two_dimensional_width_1','two_dimensional_width_4','reject_k0_sloping','reject_k0_free_side','reject_k0_yield','reject_k0_late','reject_reference_duration','reject_reference_drain','reject_reference_mode','reject_reference_detail','coupled_reference','coupled_control'}
    for data,required in [(core,core_names),(staging,stage_names)]:
        assert len(data['records'])==len(required) and {v['case'] for v in data['records']}==required
        for v in data['records']:assert v['state'][1]==('INPUT_ERROR' if v['case'].startswith('reject_') else 'PASS'),v['case']

    primary='2DSoilFEM_1m_deformation_ready_c6000.xlsm';primary_sha=hashlib.sha256(z.read(primary)).hexdigest()
    assert primary_sha==build['workbook_sha256']==audit['workbook_sha256']==core['source_sha256']==staging['source_sha256']==initial['source_sha256']
    if registered==64:
        for label in ['reference_integrity','stage_options','1m_full']:
            extra=json.loads(z.read('evidence/'+label+'.json'));assert extra['passed'] and extra['source_sha256']==primary_sha,label
    if 'femjointhistoryreadfailure' in expected.get('FEMJointHistory.bas',''):
        for label in ['history_cancel','joint_consistency','rcm_policy','joint_matset']:
            record=json.loads(z.read('evidence/'+label+'.json'))
            check_review_evidence(record,label,primary_sha)
    baseline=modules(z.read(primary));assert len(baseline)=={61:109,64:112}[registered]
    for name in names:
        if not name.endswith('.xlsm'):continue
        embedded=modules(z.read(name));assert 'DeformationQA.bas' not in embedded
        assert all(embedded[k]==v for k,v in baseline.items()),name
        extras=set(embedded)-set(baseline)
        assert all(k.startswith('Sheet') and k.endswith('.cls') and embedded[k].strip() in {'','option explicit'} for k in extras),(name,extras)
        assert all(embedded[k]==v for k,v in expected.items()),name
    for dll,digest in build['dll_sha256'].items():
        assert hashlib.sha256(z.read(dll)).hexdigest()==digest
        assert hashlib.sha256(z.read('examples/'+dll)).hexdigest()==digest
report=dict(passed=True,archive_sha256=hashlib.sha256(a.archive.read_bytes()).hexdigest(),files=len(names),registered_modules=registered,primary_embedded_modules=len(baseline),core_cases=len(core['records']),staging_cases=len(staging['records']),scope='Offline integrity and recorded actual-Excel regressions; not a new 1m full SRM or field calibration.')
a.out.write_text(json.dumps(report,ensure_ascii=False,indent=2),encoding='utf8');print(json.dumps(report),flush=True)
