"""Material replay must not replace saved joint traction before integrity checks."""
from pathlib import Path
import argparse,hashlib,json
import numpy as np
from check_deformation_priorities_excel import solve
from check_deformation_joint_history_excel import fixture


def check():
    def verify(app,w,run,folder,record):
        checkpoint=folder/'case_out/stg03_REFERENCE_U'
        w.Save();w.Close(False);w=app.Workbooks.Open(str(folder/'case.xlsm'),UpdateLinks=0)
        run('FEMWriteTextSetting','EXPORT_LOAD',str(checkpoint))
        state=list(run('DeformationRun'))
        assert state[0],state
        ws=w.Worksheets('結果節点');rows=ws.Range('A2:J'+str(ws.Cells(1048576,1).End(-4162).Row)).Value2
        actual=np.array([r for r in rows if r[0]==6],dtype=float)
        error=float(np.max(abs(actual-np.array(record['nodes']))));assert error<1e-8,error
        return dict(matset_resume_valid=True,valid_resume_error=error,nonmonotonic_stage_ids=[1,2,7,4,3,6]),w
    return verify


def main():
    p=argparse.ArgumentParser();p.add_argument('--book',type=Path,required=True);p.add_argument('--out',type=Path,required=True);a=p.parse_args()
    out=a.out.resolve();out.mkdir(exist_ok=False);records=[]
    for native in ['OFF','AUTO']:
        d=fixture(native=native);d['name']='joint_matset_'+native
        d['stages']=[[1,'GRAVITY','',1,1,'initial'],[2,'LOAD',2,1,1,'plastic slip'],[7,'MATSET',3,'c=10',1,'material replay'],[4,'LOAD',2,.95,1,'elastic unloading'],[3,'REFERENCE_U','',1,1,'saved elastic state'],[6,'LOAD',2,.94,1,'further unloading']]
        records.append(solve(a.book.resolve(),out/native,d,check()))
    report=dict(passed=True,source_sha256=hashlib.sha256(a.book.read_bytes()).hexdigest(),records=records)
    (out/'report.json').write_bytes(json.dumps(report,ensure_ascii=False,indent=2).encode());print('PASS: MATSET joint history resume OFF/AUTO',flush=True)


if __name__=='__main__':main()
