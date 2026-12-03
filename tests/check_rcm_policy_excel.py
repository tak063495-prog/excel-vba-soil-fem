"""RCM ON must honor its documented forced ordering, including equal bandwidth."""
from pathlib import Path
import argparse,hashlib,json
import numpy as np
from deformation_models import column
from check_deformation_priorities_excel import solve

PROBE='''Public Function RcmPolicyProbe() As Variant
 Dim i As Long,order As String
 For i=0 To NumberOfFreeNode-1:order=order & CStr(P6GetInternalFreeNode(i)) & ",":Next i
 RcmPolicyProbe=Array(NumberOfFreeNode,P6RenumberingApplied,P6RCMOriginalBandwidth,P6RCMCandidateBandwidth,order,P6RCMStatus)
End Function'''


def check(policy,expect_bug):
    def verify(app,w,run,folder,record):
        w.VBProject.VBComponents('DeformationQA').CodeModule.AddFromString(PROBE)
        before=list(run('RcmPolicyProbe'));assert before[0]==8 and before[2]==before[3],before
        expected=policy=='ON' and not expect_bug
        assert before[1]==expected,before
        identity=','.join(map(str,range(8)))+','
        assert (before[4]!=identity)==expected,before
        run('FEMWriteTextSetting','EXPORT_LOAD',str(folder/'case_out/stg02_REFERENCE_U'))
        state=list(run('DeformationRun'));assert state[0],state
        after=list(run('RcmPolicyProbe'));assert after[:5]==before[:5],(before,after)
        ws=w.Worksheets('結果節点');rows=ws.Range('A2:J'+str(ws.Cells(1048576,1).End(-4162).Row)).Value2
        actual=np.array([r for r in rows if r[0]==3],dtype=float)
        error=float(np.max(abs(actual-np.array(record['nodes']))));assert error<1e-8,error
        return dict(policy=policy,before=before,after=after,valid_resume_error=error,bug_reproduced=expect_bug),w
    return verify


def main():
    p=argparse.ArgumentParser();p.add_argument('--book',type=Path,required=True);p.add_argument('--out',type=Path,required=True);p.add_argument('--expect-bug',action='store_true');a=p.parse_args()
    out=a.out.resolve();out.mkdir(exist_ok=False);records=[]
    for policy in (['ON'] if a.expect_bug else ['ON','AUTO','OFF']):
        d=column();d['settings']['RCM_POLICY']=policy;d['name']='rcm_equal_bandwidth_'+policy
        records.append(solve(a.book.resolve(),out/policy,d,check(policy,a.expect_bug)))
    report=dict(passed=True,bug_reproduction=a.expect_bug,source_sha256=hashlib.sha256(a.book.read_bytes()).hexdigest(),records=records)
    (out/'report.json').write_bytes(json.dumps(report,ensure_ascii=False,indent=2).encode());print('PASS: '+('RCM ON ignored for equal bandwidth reproduced' if a.expect_bug else 'forced ON / AUTO / OFF and reference restart'),flush=True)


if __name__=='__main__':main()
