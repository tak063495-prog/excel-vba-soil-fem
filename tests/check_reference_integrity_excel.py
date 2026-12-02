"""Issue88: real checkpoint corruption, own-stage consistency and later resume."""
from pathlib import Path
import argparse,hashlib,json,shutil
import numpy as np
from deformation_models import column
from check_deformation_priorities_excel import solve,read_csv

def checks(expect_bug):
    def check(app,w,run,folder,record):
        checkpoint=folder/'case_out/stg70_REFERENCE_U';later=folder/'case_out/stg20_APPLY'
        node=1;original=(checkpoint/'displacement_reference.csv').read_text(encoding='cp932').splitlines()
        bads={}
        for component,offset in [('uy',.001),('ux',-.001)]:
            bad=folder/('bad_finite_'+component);shutil.copytree(checkpoint,bad)
            lines=original.copy();parts=lines[node].split(',');index=2 if component=='uy' else 1
            parts[index]=format(float(parts[index])+offset,'.17e');lines[node]=','.join(parts)
            (bad/'displacement_reference.csv').write_text('\n'.join(lines)+'\n',encoding='cp932');bads[component]=bad
        w.Save();w.Close(False)
        if expect_bug:
            w=app.Workbooks.Open(str(folder/'case.xlsm'),UpdateLinks=0);run('FEMWriteTextSetting','EXPORT_LOAD',str(bads['uy']))
            result=list(run('DeformationRun'));assert result[0],result
            ws=w.Worksheets('施工変位');rows=ws.Range('A2:K'+str(ws.Cells(1048576,1).End(-4162).Row)).Value2
            final=[r for r in rows if r[0]==20 and r[2]==node][0]
            expected=[r for r in record['construction'] if r[2]==node][0]
            bias=final[8]-expected[8];assert abs(bias+.001)<1e-10,bias
            return dict(bug_reproduced=True,finite_reference_shift_accepted=True,construction_bias_m=bias),w
        rejected=[]
        for component,bad in bads.items():
            w=app.Workbooks.Open(str(folder/'case.xlsm'),UpdateLinks=0);run('FEMWriteTextSetting','EXPORT_LOAD',str(bad))
            state=list(run('DeformationRun'));assert not state[0] and state[1]=='INPUT_ERROR' and '節点ID=1' in state[2] and '一致しません' in state[2],state
            rejected.append(dict(component=component,message=state[2]));w.Close(False)
        # Direct reader probe at the actual reference state verifies atomicity
        # and handles; the diagnostic does not invalidate a live accepted state.
        w=app.Workbooks.Open(str(folder/'case.xlsm'),UpdateLinks=0)
        loaded=list(run('DeformationLoadFrame',str(checkpoint)));assert loaded[0],loaded
        cm=w.VBProject.VBComponents('DeformationQA').CodeModule
        cm.AddFromString('''Public Function ReferenceIntegrityProbe(ByVal folder As String) As Variant
 Dim before As Long,ok As Boolean
 before=FreeFile:ok=FEMReferenceRead(folder,2)
 ReferenceIntegrityProbe=Array(ok,before,FreeFile,FEMReferenceStage(),FEMReferenceReadFailure())
End Function''')
        saved=folder/'before_bad';saved.mkdir();assert run('FEMReferenceWrite',str(saved));payload=(saved/'displacement_reference.csv').read_bytes()
        for component,bad in bads.items():
            result=list(run('ReferenceIntegrityProbe',str(bad)));assert not result[0] and result[1]==result[2] and result[3]==70 and '節点ID=1' in result[4],result
            dest=folder/('after_bad_'+component);dest.mkdir();assert run('FEMReferenceWrite',str(dest));assert (dest/'displacement_reference.csv').read_bytes()==payload
        assert run('ReferenceIntegrityProbe',str(checkpoint))[0]
        w.Close(False);errors={}
        for label,cp in [('reference',checkpoint),('later',later)]:
            w=app.Workbooks.Open(str(folder/'case.xlsm'),UpdateLinks=0);run('FEMWriteTextSetting','EXPORT_LOAD',str(cp));state=list(run('DeformationRun'));assert state[0],state
            ws=w.Worksheets('結果節点');rows=ws.Range('A2:J'+str(ws.Cells(1048576,1).End(-4162).Row)).Value2
            actual=np.array([r for r in rows if r[0]==20]);error=float(np.max(abs(actual-np.array(record['nodes']))));assert error<1e-8,error;errors[label]=error
            w.Close(False)
        w=app.Workbooks.Open(str(folder/'case.xlsm'),UpdateLinks=0)
        return dict(finite_changes_rejected=rejected,reference_unchanged_on_failure=True,no_file_handle_leak=True,valid_resume_node_table_errors=errors,nonmonotonic_stage_ids=[10,70,20]),w
    return check

def main():
    p=argparse.ArgumentParser();p.add_argument('--book',type=Path,required=True);p.add_argument('--out',type=Path,required=True);p.add_argument('--expect-bug',action='store_true');a=p.parse_args();out=a.out.resolve();out.mkdir(exist_ok=False);records=[]
    for rcm in (['ON'] if a.expect_bug else ['ON','OFF']):
        d=column();d['name']='reference_integrity_'+rcm;d['settings']['RCM_POLICY']=rcm
        for row,stage in zip(d['stages'],[10,70,20]):row[0]=stage
        records.append(solve(a.book.resolve(),out/d['name'],d,checks(a.expect_bug)))
    report=dict(passed=True,issue=88,bug_reproduction=a.expect_bug,source_sha256=hashlib.sha256(a.book.read_bytes()).hexdigest(),records=records)
    (out/'report.json').write_bytes(json.dumps(report,ensure_ascii=False,indent=2).encode());print('PASS: issue88 '+('old bug reproduced' if a.expect_bug else 'checkpoint integrity and valid resume'),flush=True)

if __name__=='__main__':main()
