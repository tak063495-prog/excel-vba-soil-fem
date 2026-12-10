"""Reject a native convergence-based Fs which exceeds an eligible surface bound.

This is an additional qualification gate. It cannot turn failed or unfinished
numerical trials into physical collapse and cannot establish a lower bound.
"""
import argparse
import json
from pathlib import Path
from exssas_ground import write_json


def qualify(fixture,result,flow):
    assumption=fixture['provenance']['assumptions']['psi_deg']
    key=None
    if flow=='DAVIS' and assumption==0:key='davis_zero_psi_fs_upper_limit'
    elif flow=='INCONSISTENT':key='static_fs_upper_limit'
    elif assumption=='phi (associated)':key='associated_fs_upper_limit'
    bounds=fixture['provenance'].get('global_free_face_bounds',[])
    values=[b.get(key,b.get('associated_fs_upper_limit') if key=='static_fs_upper_limit' else None) for b in bounds] if key else []
    upper=min((v for v in values if v is not None),default=None)
    status=result.get('status','')
    if not status.startswith('PASS|') or len(result.get('metrics',[]))<8:
        return dict(qualified=False,status='UNRESOLVED_NATIVE_RUN',native_status=status,
                    global_surface_upper_limit=upper)
    lower=result['metrics'][5]
    if upper is not None and lower>upper+1e-7:
        return dict(qualified=False,status='REJECTED_SURFACE_BOUND',numerically_passing_fs=lower,
                    global_surface_upper_limit=upper,
                    reason='A passing Fs exceeds an eligible dry c=0 surface mechanism. Resolve the surface band, initial equilibrium and constitutive response before adopting a safety factor.')
    return dict(qualified=False,status='NUMERICAL_CHECK_ONLY',numerically_passing_fs=lower,
                global_surface_upper_limit=upper,
                reason='Surface bound check alone does not qualify mesh convergence, physical failure or assumed E/nu/psi.')


def main():
    p=argparse.ArgumentParser(description=__doc__)
    p.add_argument('fixture',type=Path);p.add_argument('result',type=Path)
    p.add_argument('--flow',choices=['DAVIS','INCONSISTENT'],required=True)
    p.add_argument('--out',type=Path,required=True);a=p.parse_args()
    report=qualify(json.loads(a.fixture.read_text(encoding='utf-8-sig')),json.loads(a.result.read_text(encoding='utf-8-sig')),a.flow)
    write_json(a.out,report);print(json.dumps(report))


if __name__=='__main__':main()
