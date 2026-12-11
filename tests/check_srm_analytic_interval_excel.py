"""Branch/role tests using deliberately artificial bounds on a strong rectangle.

No physical safety factor of this rectangle is asserted by these tests.
The real EXSSAS upper bound is derived and checked separately.
"""
import argparse,hashlib,json,subprocess,sys
from pathlib import Path
from check_exssas_srm_excel import fixture,ROOT


def main():
    p=argparse.ArgumentParser();p.add_argument('--book',type=Path,required=True);p.add_argument('--out',type=Path,required=True);a=p.parse_args();a.out.mkdir(exist_ok=False)
    records=[]
    source_hash=hashlib.sha256(a.book.read_bytes()).hexdigest()
    for name in ['interval','clamped_trial','narrow_interval','missing_bound']:
        f=fixture();f['name']=name;f['settings'].update(SRM_FIXED_FS=0,SRM_SCAN_STEP=.15,SRM_TOL=.005,SRM_GLOBAL_FS_UPPER=1.155,SRM_ANALYTIC_UPPER_INTERVAL=1)
        if name=='clamped_trial':f['settings']['SRM_SCAN_STEP']=.5
        if name=='narrow_interval':f['settings']['SRM_GLOBAL_FS_UPPER']=1.0002
        if name=='missing_bound':
            f['settings']['SRM_GLOBAL_FS_UPPER']=0;f['expectedAnalysisError']='INPUT_ERROR';f['checkNoFsResult']=True
        path=a.out/(name+'.json');path.write_text(json.dumps(f,ensure_ascii=False,indent=2),encoding='utf8');folder=a.out/(name+'_run')
        with (a.out/(name+'.console.txt')).open('w',encoding='utf8') as log:
            subprocess.run(['pwsh','-NoProfile','-File',str(ROOT/'tests/run_groundwater_fixture.ps1'),'-Book',str(a.book.resolve()),'-Fixture',str(path.resolve()),'-Out',str(folder.resolve())],stdout=log,stderr=subprocess.STDOUT,check=True,cwd=ROOT)
        r=json.loads((folder/('expected_failure.json' if name=='missing_bound' else 'result.json')).read_text(encoding='utf-8-sig'))
        assert r['book_sha256'].lower()==source_hash
        if name!='missing_bound':
            assert r['status'].startswith('PASS|'),r['status'];assert r['fos'][0]=='FEM_ANALYTIC_UPPER_INTERVAL'
            assert r['fos'][2]==f['settings']['SRM_GLOBAL_FS_UPPER'] and 0<r['fos'][4]<=.005+1e-12
            assert abs(r['fos'][3]-(r['fos'][1]+r['fos'][2])/2)<1e-12
            log=(folder/(name+'_out/run.log')).read_text(encoding='cp932',errors='replace')
            assert 'FOS_UPPER_ROLE=ANALYTIC_SURFACE_BOUND' in log and 'FOS_FAIL=NA' in log
            if name=='narrow_interval':
                assert 'FOS_WIDTH=0.000200' in r['fos'][5] and 'FOS_WIDTH=0.000200' in log
                assert 'FOS=1.000100 ± 0.000100' in r['fos'][5]
            records.append(dict(case=name,passed=True,fos=r['fos'][:5]))
        else:
            assert 'INPUT_ERROR' in r['status'];assert abs(r['metrics'][4])<1e-12
            records.append(dict(case=name,passed=True,status=r['status']))
    assert hashlib.sha256(a.book.read_bytes()).hexdigest()==source_hash
    result=dict(passed=True,artificial_bounds=True,source_sha256=source_hash,records=records)
    (a.out/'result.json').write_text(json.dumps(result,indent=2),encoding='utf8');print(json.dumps(result))


if __name__=='__main__':main()
