"""Check actual accepted load factors, physical fields and checkpoint resume."""
from pathlib import Path
import argparse,csv,json,subprocess
import numpy as np

ap=argparse.ArgumentParser();ap.add_argument('--book',type=Path,required=True);ap.add_argument('--out',type=Path,required=True)
a=ap.parse_args();root=Path(__file__).resolve().parents[1];a.out=a.out.resolve();a.out.mkdir(parents=True,exist_ok=False)
source=json.loads((root/'tests/fixtures/face_support/static.json').read_text(encoding='utf8'))
records=[];baseline=None
for label,maximum,expected in [('default',None,5),('full',1.,1),('tenth',.1,10)]:
 data=json.loads(json.dumps(source));data['name']='static_max_'+label
 data.setdefault('settings',{}).update(STATIC_INITIAL_STEPS=1,STATIC_KEEP_ACCEPTED_STEP=1,ACCEL_TRACE=1)
 if maximum is not None:data['settings']['STATIC_MAX_STEP']=maximum
 fixture=a.out/(label+'.json');fixture.write_text(json.dumps(data),encoding='utf8');dest=a.out/label
 with (a.out/(label+'.log')).open('w',encoding='utf8') as log:
  run=subprocess.run(['pwsh','-NoProfile','-File',str(root/'tests/run_groundwater_fixture.ps1'),'-Book',str(a.book.resolve()),'-Fixture',str(fixture),'-Out',str(dest),'-Flow','INCONSISTENT','-Resume'],stdout=log,stderr=subprocess.STDOUT,cwd=root)
 assert run.returncode==0,(label,a.out/(label+'.log'))
 fresh=json.loads((dest/'result.json').read_text(encoding='utf-8-sig'));resume=json.loads((dest/'resume.json').read_text(encoding='utf-8-sig'))
 assert fresh['status'].startswith('PASS|') and resume['status'].startswith('PASS|')
 candidates=[]
 for path in dest.rglob('solver_events.csv'):
  with path.open(encoding='cp932') as f:rows=[r for r in csv.DictReader(f) if r['event']=='INCREMENT_ACCEPT']
  candidates.append((len(rows),path,rows))
 _,path,rows=max(candidates,key=lambda v:v[0]);groups={}
 for row in rows:
  fields=dict(v.split('=',1) for v in row['detail'].split(';') if '=' in v)
  groups.setdefault(row['stage'],[]).append(float(fields['lambda_target']))
 assert set(groups)=={'1','2'},groups
 for values in groups.values():np.testing.assert_allclose(values,np.arange(1,expected+1)/expected,rtol=0,atol=2e-12)
 if baseline is None:baseline=fresh
 du=float(np.max(abs(np.array(fresh['disp'])-baseline['disp'])));ds=float(np.max(abs(np.array(fresh['stress'])-baseline['stress'])))
 assert du<1e-8 and ds<1e-5,(label,du,ds)
 records.append(dict(policy=label,configured_maximum=maximum,accepted_load_factors=groups,forward_pass=True,resume_pass=True,max_displacement_difference=du,max_stress_difference=ds,trace=path.relative_to(a.out).as_posix()))
 (a.out/'verification.json').write_text(json.dumps(dict(passed=True,cases=records),indent=2),encoding='utf8')
 print(label,groups,du,ds,flush=True)
print('PASS: real accepted factors honor the cap; default/one/tenth-step elastic fields agree and resumes pass.')
