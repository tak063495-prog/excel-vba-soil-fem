"""Compare saved real Excel alias analyses generated with run_groundwater_fixture.ps1."""
from pathlib import Path
import argparse,json,numpy as np
p=argparse.ArgumentParser();p.add_argument('--runs-root',type=Path,required=True);p.add_argument('--out',type=Path,required=True);a=p.parse_args()
records=[];en=json.loads((a.runs_root/'english/result.json').read_text(encoding='utf-8-sig'))
for name in ['english','japanese','legacy_alias','japanese_off']:
 d=json.loads((a.runs_root/name/'result.json').read_text(encoding='utf-8-sig'))
 assert d['status']=='PASS|' and d['build']=='20261130_ISSUES80_82_FIX_01'
 for key in ['disp','stress','metrics']:assert np.isfinite(d[key]).all()
 du=float(np.max(abs(np.array(en['disp'])-d['disp'])));ds=float(np.max(abs(np.array(en['stress'])-d['stress'])))
 assert du==0 and ds==0,(name,du,ds)
 assert d['metrics'][4]==1 and d['metrics'][5]==1 and d['metrics'][3]<=1e-5
 assert abs(d['metrics'][2]-36)<1e-10
 r=json.loads((a.runs_root/name/'resume.json').read_text(encoding='utf-8-sig'));assert r['status']=='PASS|'
 records.append(dict(case=name,passed=True,displacement_difference=du,stress_difference=ds,relative_residual=d['metrics'][3],reaction_y=d['metrics'][2],Fs=d['metrics'][4],source_sha256=d['book_sha256'].lower()))
a.out.write_bytes(json.dumps(dict(passed=True,records=records),indent=2).encode('utf8'))
print('PASS: four real alias runs/resumes; native AUTO/OFF; identical displacement and stress')
