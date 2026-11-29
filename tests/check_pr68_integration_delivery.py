"""Verify the current PR68 integration and distinguish archived analysis results."""
from pathlib import Path
import hashlib,json,re,zipfile
from check_embedded_sources import normalize
from workbook_audit import modules,input_cells

ROOT=Path(__file__).resolve().parents[1]
def sha(data):return hashlib.sha256(data).hexdigest()
evidence=json.loads((ROOT/'docs/verification/pr68_integration_20261130.json').read_bytes())
archive=ROOT/evidence['archive'];assert sha(archive.read_bytes())==evidence['archive_sha256']
assert archive.stat().st_size==evidence['archive_bytes']
with zipfile.ZipFile(archive) as z:
    assert z.testzip() is None
    base=evidence['archive_root']+'/'
    read=lambda name:z.read(base+name)
    obj=lambda name:json.loads(read(name))
    for name,digest in obj('file_hashes.json').items():assert sha(read(name))==digest,name
    for name,digest in evidence['reports'].items():
        data=read('verification/'+name)
        assert sha(data)==digest and data==(ROOT/'docs/verification/pr68_integration_20261130'/name).read_bytes(),name
    book=read('2DSoilFEM_1m_PR68_integrated_c6000.xlsm')
    assert sha(book)==evidence['workbook_sha256']
    code=modules(book);assert len(code)==108
    catalog=json.loads((ROOT/'src/vba/modules.json').read_bytes());assert len(catalog)==60
    assert {v['file'] for v in catalog}=={p.name for p in (ROOT/'src/vba').glob('*.bas')}|{'ThisWorkbook.cls'}
    for item in catalog:
        file=item['file'];source=(ROOT/'src/vba'/file).read_bytes()
        assert source==read('src/vba/'+file),file
        assert normalize(source.decode('utf-8-sig'))==code[file],file
    assert not any(re.search(r'(?mi)^\s*(public |private )?(sub|function) qa\w*',v) for v in code.values())
    assert not any('EXPECTED_INPUT_INITIALIZATION_BOUNDARY' in v for v in code.values())
    for name,digest in evidence['dll_sha256'].items():assert sha(read(name))==digest,name
    assert evidence['dll_sha256']['soilfem_band_fast_x64.dll']=='5608e5b3c895162fbbb57b5ed4722e17e8c936a28d70679f02526658720d151f'
    audit=obj('verification/build.json');assert audit['passed'] and audit['compile_passed']
    assert audit['workbook_sha256']==sha(book) and audit['registered_modules']==60
    assert audit['existing_nonversion_constants_identical'] and audit['input_cells_identical']==710691
    for file in ['units_summary','features_summary','preserved_summary','protected_ui','input1m','initialize1m']:
        assert obj('verification/'+file+'.json')['passed'],file
    for name,count in [('units_summary',34),('features_summary',20),('preserved_summary',5)]:
        report=obj('verification/'+name+'.json')
        assert len(report['records'])==count and all(r['passed'] for r in report['records']),name
    mesh=obj('verification/mesh_generation.json')
    assert mesh['status']=='PASS' and mesh['large_delaunay'].startswith('PASS|')
    assert int(re.search(r'nodes=(\d+)',mesh['large_delaunay'])[1])>2003
    sparse=obj('verification/native_sparse.json')
    assert sparse['status']=='PASS' and sparse['dense_and_reused_rhs_cases']==96 and sparse['rejected_invalid_inputs']==12
    assert obj('verification/native_recovery.json')['status']=='PASS'
    assert obj('verification/material_native.json')['all_handled_output_bytes_equal']
    assert obj('verification/material_native.json')['cases']==20000
    assert not evidence['full_1m_srm_rerun']
    assert '20261130_PR68_INTEGRATED_03' in code['FEMCore.bas']
    # Independently compare every original input value/formula to the frozen PR79.
    with zipfile.ZipFile(ROOT/'delivery/2DSoilFEM_1m_open_issue_fix_20261130.zip') as prior:
        name=next(n for n in prior.namelist() if n.endswith('/2DSoilFEM_1m_issue_fix_c6000.xlsm'))
        original=prior.read(name)
    assert sha(original)==audit['source_sha256']=='0f33196c4d9812bc77b186028f734b3f413e52fb6f01a4247f56c93d2d9eefdd'
    inputs=input_cells(book);assert inputs==input_cells(original)
    assert sum(map(len,inputs.values()))==710691
    for name,source in modules(original).items():
        for line in source.splitlines():
            if re.match(r'\s*(public |private )?const ',line,re.I) and 'fem_build_stamp' not in line.lower():
                assert line in code[name].splitlines(),(name,line)
print('PASS: current60 sources/108 embedded modules; original710691 input cells and constants;3 DLL identities; completed integration regressions;1m full SRM not claimed')
