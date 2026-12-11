"""Preserve nonzero cumulative plastic history in ordinary MC checkpoints."""
from pathlib import Path
import argparse,json,subprocess,shutil
import numpy as np
ap=argparse.ArgumentParser();ap.add_argument('--book',type=Path,required=True);ap.add_argument('--out',type=Path,required=True)
ap.add_argument('--expected-complete',type=int,choices=[0,1],default=1);a=ap.parse_args()
root=Path(__file__).resolve().parents[1];a.out=a.out.resolve();a.out.mkdir(parents=True,exist_ok=False)
source=json.loads((root/'tests/fixtures/face_support/static.json').read_text(encoding='utf8'))
# Prescribed shear produces genuine plastic strain while keeping equilibrium
# displacement-controlled. The regression concerns history IO, not stability.
for n in source['nodes']:n[3:5]=[1,1]
source.pop('faceSupports',None)
source['materials'][1][5:8]=[0,5,0]
source['loads']=[[1,n[0],'X','DISP',.02*n[2],None,None,None,None,''] for n in source['nodes']]
source['stages']=[[1,'LOAD','1',1,1,'prescribed shear'],[2,'GRAVITY','',1,1,''],[3,'SRM','',1,1,'']]
source['settings'].update(DEFORMATION_MODE=0,EXPORT_MODE='STAGE',STATIC_INITIAL_STEPS=1,STATIC_MAX_STEP=1,
 STATIC_KEEP_ACCEPTED_STEP=1,SRM_FIXED_FS=1,SRM_REUSE_STATIC_FS1=1,SRM_ANALYTIC_UPPER_INTERVAL=0,
 SRM_GLOBAL_FS_UPPER=0,SRM_GLOBAL_DAVIS0_FS_UPPER=-1)
read=lambda p:json.loads(p.read_text(encoding='utf-8-sig'))
def run(label,checkpoint=None,reject=False):
 f=json.loads(json.dumps(source));f['name']='plastic_resume_'+label;f['settings']['EXPORT_LOAD']=str(checkpoint) if checkpoint else ''
 fixture=a.out/(label+'.json');fixture.write_text(json.dumps(f),encoding='utf8');dest=a.out/label
 with (a.out/(label+'.log')).open('w',encoding='utf8') as log:
  r=subprocess.run(['pwsh','-NoProfile','-File',str(root/'tests/run_groundwater_fixture.ps1'),'-Book',str(a.book.resolve()),'-Fixture',str(fixture),'-Out',str(dest),'-Flow','INCONSISTENT'],stdout=log,stderr=subprocess.STDOUT,cwd=root)
 if reject:
  assert r.returncode!=0 and not (dest/'result.json').exists(),'Corrupt present history must be rejected'
  return None,None,dest
 assert r.returncode==0,(label,a.out/(label+'.log'))
 result=read(dest/'result.json');assert result['status'].startswith('PASS|')
 rows=[v for v in read(dest/'結果塑性.json')[1:] if v[0]==3]
 assert rows and result['srm_fs1_reuse_count']==1
 return result,rows,dest
base,original,d=run('fresh');checkpoint=next(d.rglob('stg02_GRAVITY'))
ep=np.array([v[5:10] for v in original],float);assert np.max(abs(ep))>1e-4,'The fixture must produce actual nonzero plastic history'
assert {v[12] for v in original}=={'FROM_ZERO_STATE'}
r,restored,_=run('restored',checkpoint)
np.testing.assert_allclose(r['disp'],base['disp'],rtol=0,atol=1e-10)
np.testing.assert_allclose(r['stress'],base['stress'],rtol=0,atol=1e-7)
actual=np.array([v[5:10] for v in restored],float);complete={v[12] for v in restored}=={'FROM_ZERO_STATE'}
assert complete==bool(a.expected_complete)
error=float(np.max(abs(actual-ep)))
if complete:assert error<1e-10
else:assert error>1e-4
record=dict(passed=True,nonzero_original_plastic_max=float(np.max(abs(ep))),restored_complete=complete,max_cumulative_history_difference=error)
if a.expected_complete:
 bad=a.out/'truncated_history';shutil.copytree(checkpoint,bad)
 history=bad/'plastic_cumulative.csv';lines=history.read_bytes().splitlines(keepends=True);history.write_bytes(b''.join(lines[:-1]))
 run('corrupt',bad,reject=True);record['corrupt_present_file_rejected']=True
 legacy=a.out/'legacy_without_history';shutil.copytree(checkpoint,legacy);(legacy/'plastic_cumulative.csv').unlink()
 _,rows,_=run('legacy',legacy)
 assert {v[12] for v in rows}=={'PARTIAL_FROM_RESUME'}
 record['legacy_missing_file_truthfully_partial']=True
(a.out/'verification.json').write_text(json.dumps(record,indent=2),encoding='utf8');print(json.dumps(record,indent=2),flush=True)
