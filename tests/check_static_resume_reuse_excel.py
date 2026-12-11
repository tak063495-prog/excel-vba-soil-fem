"""Exercise real Fs=1 reuse after accepted GRAVITY/LOAD checkpoints."""
from pathlib import Path
import argparse,json,subprocess,shutil,csv
import numpy as np

ap=argparse.ArgumentParser()
ap.add_argument('--book',type=Path,required=True)
ap.add_argument('--out',type=Path,required=True)
ap.add_argument('--expected-restored-reuse',type=int,choices=[0,1],default=1)
ap.add_argument('--baseline-only',action='store_true')
a=ap.parse_args();root=Path(__file__).resolve().parents[1];a.out=a.out.resolve();a.out.mkdir(parents=True,exist_ok=False)
source=json.loads((root/'tests/fixtures/face_support/static.json').read_text(encoding='utf8'))
source['stages'].append([3,'SRM','',1,1,''])
source['settings'].update(EXPORT_MODE='STAGE',SRM_FIXED_FS=1,SRM_REUSE_STATIC_FS1=1,SRM_ANALYTIC_UPPER_INTERVAL=0,
 SRM_GLOBAL_FS_UPPER=0,SRM_GLOBAL_DAVIS0_FS_UPPER=-1,STATIC_INITIAL_STEPS=1,STATIC_MAX_STEP=1,
 STATIC_KEEP_ACCEPTED_STEP=1,ACCEL_TRACE=1)
records=[]
def read(path):return json.loads(path.read_text(encoding='utf-8-sig'))
def run(label,checkpoint=None,reuse=1,general=False,allow_rejection=False):
 f=json.loads(json.dumps(source));f['name']='static_resume_'+label
 f['settings']['EXPORT_LOAD']=str(checkpoint) if checkpoint else ''
 f['settings']['SRM_REUSE_STATIC_FS1']=reuse
 if general:f['settings'].update(SRM_FIXED_FS=0,SRM_FMAX=1.15,SRM_SCAN_STEP=.15,SRM_TOL=.005)
 fixture=a.out/(label+'.json');fixture.write_text(json.dumps(f),encoding='utf8');dest=a.out/label
 with (a.out/(label+'.log')).open('w',encoding='utf8') as log:
  result=subprocess.run(['pwsh','-NoProfile','-File',str(root/'tests/run_groundwater_fixture.ps1'),'-Book',str(a.book.resolve()),'-Fixture',str(fixture),'-Out',str(dest),'-Flow','INCONSISTENT'],stdout=log,stderr=subprocess.STDOUT,cwd=root)
 if result.returncode:
  assert allow_rejection,(label,a.out/(label+'.log'))
  assert not (dest/'result.json').exists(),'A rejected checkpoint must not publish a successful result.'
  records.append(dict(case=label,rejected=True));return None,dest
 r=read(dest/'result.json');assert r['status'].startswith('PASS|'),(label,r['status'])
 count=r['srm_fs1_reuse_count']
 expected=0 if reuse==0 or allow_rejection else (a.expected_restored_reuse if checkpoint else 1)
 assert count==expected,(label,count,expected)
 stages=read(dest/'ステージ結果.json');srm=next(v for v in stages[1:] if v[0]==3 and v[1]=='SRM')
 actual_max=float(np.max(np.abs(r['disp'])))
 if count==1 and not general and a.expected_restored_reuse==1:
  assert abs(srm[5]-actual_max)<1e-10,(label,'reused stage displacement diagnostic',srm[5],actual_max)
 else:
  assert srm[5]>=actual_max-1e-10,(label,'maximum over the cold trial must include its final state')
 records.append(dict(case=label,passed=True,reuse_count=count,actual_factor=r['fos'][1]))
 records[-1]['stage_max_displacement_minus_final_abs_max']=srm[5]-actual_max
 return r,dest

base,d=run('fresh')
gravity=next(d.rglob('stg01_GRAVITY'));apply=next(d.rglob('stg02_APPLY'))
for label,checkpoint in [('gravity',gravity),('apply',apply)]:
 r,_=run(label,checkpoint)
 du=float(np.max(abs(np.array(r['disp'])-base['disp'])));ds=float(np.max(abs(np.array(r['stress'])-base['stress'])))
 assert du<1e-8 and ds<1e-5,(label,du,ds)
 records[-1].update(max_displacement_difference=du,max_stress_difference=ds)
if not a.baseline_only:
 r,_=run('disabled',apply,reuse=0)
 np.testing.assert_allclose(r['disp'],base['disp'],rtol=0,atol=1e-8)
 np.testing.assert_allclose(r['stress'],base['stress'],rtol=0,atol=1e-5)
 r,_=run('general',apply,general=True)
 assert abs(r['fos'][1]-1.15)<1e-12
 # Restore an incomplete force equilibrium without changing physical inputs.
 # Either the checkpoint reader rejects the state, or the residual guard must
 # decline reuse and perform an independent cold solve. Never accept it as Fs=1.
 bad=a.out/'unbalanced_checkpoint';shutil.copytree(apply,bad)
 gp=bad/'gauss.csv';rows=list(csv.reader(gp.open(encoding='cp932')))
 # Locate the actual stress column by the native checkpoint header.
 header=rows[0];stress_columns=[i for i,v in enumerate(header) if v.lower() in ['sx','sy','txy','sz']]
 assert stress_columns,header
 for row in rows[1:]:
  for i in stress_columns:row[i]=str(float(row[i])*0.5)
 with gp.open('w',encoding='cp932',newline='') as stream:csv.writer(stream,lineterminator='\r\n').writerows(rows)
 r,_=run('unbalanced',bad,allow_rejection=True)
 if r is not None:
  np.testing.assert_allclose(r['disp'],base['disp'],rtol=0,atol=1e-8)
  np.testing.assert_allclose(r['stress'],base['stress'],rtol=0,atol=1e-5)
(a.out/'verification.json').write_text(json.dumps(dict(passed=True,expected_restored_reuse=a.expected_restored_reuse,cases=records),indent=2),encoding='utf8')
print(json.dumps(records,indent=2),flush=True)
