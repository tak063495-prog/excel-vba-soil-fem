"""Compare real FEM loading/resume with guarded LU and legacy-DLL fallback."""
from pathlib import Path
import argparse,hashlib,json,shutil,subprocess
import numpy as np
from check_exssas_srm_excel import fixture,ROOT

ap=argparse.ArgumentParser(description=__doc__);ap.add_argument('--book',type=Path,required=True);ap.add_argument('--legacy-sparse-dll',type=Path,required=True);ap.add_argument('--out',type=Path,required=True);a=ap.parse_args();a.out=a.out.resolve();a.out.mkdir(parents=True,exist_ok=False);book=a.book.resolve();sha=hashlib.sha256(book.read_bytes()).hexdigest();records=[];results={}
for label in ['guarded','legacy']:
 source=book
 if label=='legacy':
  d=a.out/'legacy_book';d.mkdir();source=d/book.name;shutil.copy2(book,source);shutil.copy2(book.parent/'soilfem_native_x64.dll',d/'soilfem_native_x64.dll');shutil.copy2(a.legacy_sparse_dll,d/'soilfem_sparse_x64.dll')
 f=fixture();f['name']='lu_budget_'+label;f['settings'].update(NATIVE_SPARSE_LU=1,ACCEL_TRACE=1,EXPORT_MODE='STAGE',SOLVER_TOLERANCE=1e-12);path=a.out/(label+'.json');path.write_text(json.dumps(f),encoding='utf8');dest=a.out/label
 with (a.out/(label+'.log')).open('w',encoding='utf8') as log:
  subprocess.run(['pwsh','-NoProfile','-File',str(ROOT/'tests/run_groundwater_fixture.ps1'),'-Book',str(source),'-Fixture',str(path),'-Out',str(dest),'-Flow','INCONSISTENT','-Resume'],cwd=ROOT,stdout=log,stderr=subprocess.STDOUT,check=True)
 r=json.loads((dest/'result.json').read_text(encoding='utf-8-sig'));resume=json.loads((dest/'resume.json').read_text(encoding='utf-8-sig'));assert r['status'].startswith('PASS|') and resume['status'].startswith('PASS|')
 events='\n'.join(p.read_text(encoding='cp932',errors='replace') for p in dest.rglob('solver_events.csv'))
 assert ('SPARSE_LU_SOLVED' in events)==(label=='guarded'),label
 if label=='legacy':assert 'factor_allocation_guard=UNAVAILABLE' in events
 else:assert 'factor_allocation_guard=ON' in events and 'process_rss_limit=False' in events
 for key in ['disp','stress','metrics']:np.testing.assert_allclose(r[key],resume[key],rtol=1e-8,atol=1e-8)
 results[label]=r;records.append(dict(case=label,passed=True,metrics=r['metrics'],resume_matches=True));print(label,'PASS',flush=True)
differences={}
for key in ['disp','stress','metrics']:
 x=np.array(results['guarded'][key]);y=np.array(results['legacy'][key])
 if key=='stress':
  # Principal directions are equivalent modulo 180 degrees; atan2 can
  # report +90 or -90 for the same vertical axis at roundoff-level shear.
  x=x.reshape(-1,17);y=y.reshape(-1,17);angle=(x[:,6]-y[:,6]+90)%180-90
  assert np.max(abs(angle))<1e-6
  x=np.delete(x,6,axis=1);y=np.delete(y,6,axis=1)
 differences[key]=float(np.max(abs(x-y)));np.testing.assert_allclose(x,y,rtol=1e-8,atol=1e-8)
assert hashlib.sha256(book.read_bytes()).hexdigest()==sha
(a.out/'verification.json').write_text(json.dumps(dict(passed=True,source_unchanged=True,maximum_differences=differences,records=records),indent=2))
