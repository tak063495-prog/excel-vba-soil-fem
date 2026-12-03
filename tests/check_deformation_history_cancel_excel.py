"""Inject error 18 inside real new-history I/O; preserve ordinary-error behavior."""
from pathlib import Path
import argparse, hashlib, json, re, shutil
from deformation_models import column
from check_deformation_priorities_excel import solve

PROBE='''
Public ReviewHistoryHook As String, ReviewHistoryError As Long, ReviewOnlyFinalStage As Boolean
Public Sub ReviewHistoryArm(ByVal hook As String,ByVal number As Long,ByVal finalOnly As Boolean)
 ReviewHistoryHook=hook:ReviewHistoryError=number:ReviewOnlyFinalStage=finalOnly
End Sub
Public Function ReviewHistoryProbe(ByVal folder As String,ByVal hook As String,ByVal number As Long) As Variant
 Dim before As Long,ok As Boolean,n As Long,v As Double
 On Error GoTo Failed
 ReviewHistoryArm hook,number,False
 P3UserCancel=False:P3SearchFatal=False:before=FreeFile
 Select Case hook
 Case "REFERENCE_WRITE":ok=FEMReferenceWrite(folder)
 Case "REFERENCE_READ":ok=FEMReferenceRead(folder,2)
 Case "NUMERICS_WRITE":ok=FEMRestartNumericsWrite(folder,2)
 Case "NUMERICS_READ":ok=FEMRestartNumericsRead(folder,2)
 Case "PARSE":ok=FEMCheckpointParseInvariant("1.25e-4",v)
 End Select
 ReviewHistoryProbe=Array(ok,0,P3UserCancel,P3SearchFatal,before,FreeFile,v):Exit Function
Failed:
 n=Err.Number:ReviewHistoryProbe=Array(False,n,P3UserCancel,P3SearchFatal,before,FreeFile,v)
End Function
'''


def verify(expect_bug):
    def check(app,w,run,folder,record):
        checkpoint=folder/'accepted_reference'; shutil.copytree(folder/'case_out/stg02_REFERENCE_U',checkpoint)
        w.VBProject.VBComponents('DeformationQA').CodeModule.AddFromString(PROBE)
        hooks=[
            ('FEMDeformation','  Print #f, "node,ux_reference,uy_reference,stage"','REFERENCE_WRITE',True),
            ('FEMDeformation','    If UBound(parts) <> 3 Then GoTo Failed','REFERENCE_READ',False),
            ('FEMRestartNumerics','  Put #f, , values','NUMERICS_WRITE',False),
            ('FEMRestartNumerics','  Get #f, , values: Close #f: f = 0','NUMERICS_READ',False),
            ('FEMRestartNumerics','  value = Val(text)','PARSE',False),
        ]
        for module,anchor,label,after in hooks:
            cm=w.VBProject.VBComponents(module).CodeModule
            code=cm.Lines(1,cm.CountOfLines).replace('\r\n','\n')
            matches=list(re.finditer(re.escape(anchor),code,re.IGNORECASE)); assert len(matches)==1,(module,anchor)
            match=matches[0]; actual=match.group()
            injection='  If ReviewHistoryHook="'+label+'" And ReviewHistoryError<>0 Then\n    If Not ReviewOnlyFinalStage Or P3RunLogStageNo=3 Then Err.Raise ReviewHistoryError\n  End If\n'
            replacement=actual+'\n'+injection if after else injection+actual
            code=code[:match.start()]+replacement+code[match.end():];cm.DeleteLines(1,cm.CountOfLines);cm.AddFromString(code)
        # Adding module-level test variables can reset VBA globals. Restore the
        # accepted frame AFTER all instrumentation, while the hooks are unarmed.
        loaded=list(run('DeformationLoadFrame',str(checkpoint))); assert loaded[0] and loaded[1]==2,loaded
        observations=[]
        for label in ['REFERENCE_WRITE','REFERENCE_READ','NUMERICS_WRITE','NUMERICS_READ','PARSE']:
            for number in [0,5,18]:
                dest=checkpoint
                if label.endswith('WRITE'):
                    dest=folder/(label+'_'+str(number));dest.mkdir()
                values=list(run('ReviewHistoryProbe',str(dest),label,number))
                assert values[4]==values[5],(label,number,values)
                if number==0:
                    assert values[0] and values[1:4]==[0,False,False],(label,values)
                    if label=='PARSE':assert values[6]==1.25e-4,values
                elif number==5 or expect_bug:assert not values[0] and values[1:4]==[0,False,False],(label,number,values)
                else:assert not values[0] and values[1:4]==[18,True,True],(label,values)
                observations.append(dict(hook=label,error=number,result=values))
        end_to_end=[]
        for label in ['REFERENCE_WRITE','NUMERICS_WRITE']:
            run('ReviewHistoryArm',label,18,True)
            state=list(run('DeformationRun'))
            if expect_bug:assert state[0] and state[1]=='PASS',state
            else:assert not state[0] and state[1]=='NONCONVERGED' and '中断' in state[2],state
            assert not (folder/'case_out/stg03_APPLY.tmp').exists()
            end_to_end.append(dict(hook=label,state=state,temporary_folder_removed=True))
        return dict(probes=observations,end_to_end=end_to_end,bug_reproduced=expect_bug),w
    return check


def main():
    p=argparse.ArgumentParser();p.add_argument('--book',type=Path,required=True);p.add_argument('--out',type=Path,required=True);p.add_argument('--expect-bug',action='store_true');a=p.parse_args()
    out=a.out.resolve();out.mkdir(exist_ok=False);d=column();d['name']='history_cancel'
    r=solve(a.book.resolve(),out/'case',d,verify(a.expect_bug))
    report=dict(passed=True,bug_reproduction=a.expect_bug,source_sha256=hashlib.sha256(a.book.read_bytes()).hexdigest(),records=[r],scope='Controlled error injection into disposable VBA copies, real error handlers and full P0 export paths; no manual keyboard test or solver criteria changes.')
    (out/'report.json').write_bytes(json.dumps(report,ensure_ascii=False,indent=2).encode())
    print('PASS: '+('masked interruption reproduced' if a.expect_bug else 'history cancellation propagation and ordinary controls'),flush=True)


if __name__=='__main__':main()
