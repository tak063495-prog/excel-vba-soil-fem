"""Compare latest opt-out 1m results against the verified original-physics run."""
from pathlib import Path
import argparse,json
import numpy as np
from check_deformation_1m_run import load

def main():
    p=argparse.ArgumentParser();p.add_argument('--reference',type=Path,required=True);p.add_argument('--candidate',type=Path,required=True);p.add_argument('--out',type=Path,required=True);a=p.parse_args()
    references=[json.loads((x/'verification.json').read_bytes()) for x in [a.reference,a.candidate]]
    assert all(r['passed'] for r in references)
    comparison={}
    for run in ['continuous','restart']:
        differences={}
        for name,columns,tolerance in [('nodes.csv',[4,5],1e-8),('construction.csv',[7,8,9],1e-8)]:
            old=load(a.reference/run/name);new=load(a.candidate/run/name)
            assert old.shape==new.shape and np.array_equal(old[:,:2],new[:,:2])
            error=float(np.max(abs(old[:,columns]-new[:,columns])));assert error<tolerance,(run,name,error)
            differences[name]=error
        prefix=Path(run)/'construction_1m_out/stg03_APPLY'
        old=load(a.reference/prefix/'gauss.csv');new=load(a.candidate/prefix/'gauss.csv')
        assert old.shape==new.shape and np.array_equal(old[:,:2],new[:,:2])
        relative=float(np.max(abs(old[:,2:6]-new[:,2:6])/(1+abs(old[:,2:6]))));assert relative<1e-6,relative
        differences['stress_relative']=relative;differences['stress_max_kPa']=float(np.max(abs(old[:,2:6]-new[:,2:6])))
        comparison[run]=differences
    report=dict(passed=True,reference_source_sha256=references[0]['source_sha256'],candidate_source_sha256=references[1]['source_sha256'],comparison=comparison,scope='New ground and joint history options OFF; unchanged original1m material/mesh/boundary/load/criteria physics.')
    a.out.write_bytes(json.dumps(report,ensure_ascii=False,indent=2).encode());print(json.dumps(report),flush=True)

if __name__=='__main__':main()
