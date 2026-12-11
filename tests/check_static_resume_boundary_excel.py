"""Reject Fs=1 reuse when checkpoint displacement disagrees with its target."""
from pathlib import Path
import argparse,csv,hashlib,json,shutil,subprocess
import numpy as np

ap=argparse.ArgumentParser(description=__doc__);ap.add_argument('--book',type=Path,required=True);ap.add_argument('--out',type=Path,required=True);ap.add_argument('--expect-legacy-corrupt-reuse',action='store_true');a=ap.parse_args()
root=Path(__file__).resolve().parents[1];a.out=a.out.resolve();a.out.mkdir(parents=True,exist_ok=False);digest=hashlib.sha256(a.book.read_bytes()).hexdigest()
fixture=json.loads((root/'tests/fixtures/face_support/static.json').read_text(encoding='utf8'))
for n in fixture['nodes']:n[3:5]=[1,1]
fixture.pop('faceSupports',None);fixture['materials'][1][5:8]=[0,5,0]
fixture['loads']=[[1,n[0],'X','DISP',.02*n[2],None,None,None,None,''] for n in fixture['nodes']]
fixture['stages']=[[1,'LOAD','1',1,1,'prescribed shear'],[2,'GRAVITY','',1,1,''],[3,'SRM','',1,1,'']]
fixture['settings'].update(DEFORMATION_MODE=0,EXPORT_MODE='STAGE',STATIC_INITIAL_STEPS=1,STATIC_MAX_STEP=1,STATIC_KEEP_ACCEPTED_STEP=1,SRM_FIXED_FS=1,SRM_REUSE_STATIC_FS1=1,SRM_ANALYTIC_UPPER_INTERVAL=0,SRM_GLOBAL_FS_UPPER=0,SRM_GLOBAL_DAVIS0_FS_UPPER=-1)
records=[]
def run(label,checkpoint=None,allow_rejection=False):
    data=json.loads(json.dumps(fixture));data['name']='boundary_resume_'+label;data['settings']['EXPORT_LOAD']=str(checkpoint) if checkpoint else ''
    path=a.out/(label+'.json');path.write_text(json.dumps(data),encoding='utf8');dest=a.out/label
    with (a.out/(label+'.log')).open('w',encoding='utf8') as log:
        rc=subprocess.run(['pwsh','-NoProfile','-File',str(root/'tests/run_groundwater_fixture.ps1'),'-Book',str(a.book.resolve()),'-Fixture',str(path),'-Out',str(dest),'-Flow','INCONSISTENT'],cwd=root,stdout=log,stderr=subprocess.STDOUT).returncode
    if rc:
        assert allow_rejection and not (dest/'result.json').exists(),(label,a.out/(label+'.log'))
        records.append(dict(case=label,rejected=True));return None,dest
    result=json.loads((dest/'result.json').read_text(encoding='utf-8-sig'));assert result['status'].startswith('PASS|'),result['status']
    records.append(dict(case=label,reuse_count=result['srm_fs1_reuse_count'],factor=result['fos'][1]));return result,dest
base,dest=run('fresh');assert base['srm_fs1_reuse_count']==1
checkpoint=next(dest.rglob('stg02_GRAVITY'));restored,_=run('unchanged',checkpoint);assert restored['srm_fs1_reuse_count']==1
np.testing.assert_allclose(restored['disp'],base['disp'],rtol=0,atol=1e-10)
bad=a.out/'inconsistent_checkpoint';shutil.copytree(checkpoint,bad);path=bad/'node.csv';rows=list(csv.reader(path.open(encoding='cp932')));ux=rows[0].index('ux');changed=False
for row in rows[1:]:
    if int(row[0])==4:row[ux]=str(float(row[ux])+.001);changed=True
assert changed
with path.open('w',encoding='cp932',newline='') as stream:csv.writer(stream,lineterminator='\r\n').writerows(rows)
result,dest=run('changed_displacement',bad,allow_rejection=not a.expect_legacy_corrupt_reuse)
if result is not None:
    delta=float(np.max(abs(np.array(result['disp'])-base['disp'])));records[-1]['max_displacement_difference_m']=delta
    if a.expect_legacy_corrupt_reuse:
        assert result['srm_fs1_reuse_count']==1 and delta>=.001-1e-10
    else:
        assert result['srm_fs1_reuse_count']==0
        np.testing.assert_allclose(result['disp'],base['disp'],rtol=0,atol=1e-10)
        final=next(dest.rglob('stg03_SRM/node.csv'));values=list(csv.DictReader(final.open(encoding='cp932')));expected=.02*fixture['nodes'][3][2];assert abs(float(values[3]['ux'])-expected)<1e-10
        records[-1]['restored_node4_ux_m']=float(values[3]['ux'])
assert hashlib.sha256(a.book.read_bytes()).hexdigest()==digest
(a.out/'verification.json').write_text(json.dumps(dict(passed=True,legacy=a.expect_legacy_corrupt_reuse,cases=records),indent=2),encoding='utf8');print(json.dumps(records),flush=True)
