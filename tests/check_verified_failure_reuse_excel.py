"""Check one-shot, failed-outcome reuse and unsupported-scope controls."""
from pathlib import Path
import argparse,hashlib,json,shutil
import win32com.client
ap=argparse.ArgumentParser();ap.add_argument('--book',type=Path,required=True);ap.add_argument('--out',type=Path,required=True);a=ap.parse_args()
source=a.book.resolve();digest=hashlib.sha256(source.read_bytes()).hexdigest();out=a.out.resolve();out.mkdir(parents=True,exist_ok=False);target=out/'reuse_probe.xlsm';shutil.copyfile(source,target)
app=win32com.client.gencache.EnsureDispatch(win32com.client.DispatchEx('Excel.Application'));app.Visible=False;app.DisplayAlerts=False;app.EnableEvents=False;app.AutomationSecurity=1
try:
 w=app.Workbooks.Open(str(target),UpdateLinks=0);w.VBProject.VBComponents('FEMEngine').CodeModule.AddFromString('''
Public Function QAVerifiedFailureReuse(ByVal mode As Long) As Variant
 Dim reused As Boolean,again As Boolean,afterReset As Boolean,errCode As Long
 Dim rel As Double,lin As Double,delta As Double,it As Long,retry As Long
 On Error GoTo Rejected
 Set mVerifiedFailurePending=Nothing:Set mVerifiedFailureActive=Nothing:mVerifiedFailureReuseCount=0
 P3ClearTransientFailure:P3ResetFailureDiagnostics
 P3PolicyCacheReady=True:P3FlowPolicyMode=1:GWActive=False:FSActive=False:P6MixedUP=False:P3HasJointElements=False:V3CostSearchEnabled=False:P3UserCancel=False:P3SearchFatal=False
 P3SrmReplayStart=0:P3SrmReplayLimit=1:P3StageN=1:ReDim P3StageOn(1 To 1):ReDim P3StageKind(1 To 1)
 P3StageOn(1)=True:P3StageKind(1)="GRAVITY"
 lastDof=0:ReDim TDisp(0):TDisp(0)=42#:NumberOfElement=1:ReDim Elem(0):Elem(0).Stmat(0,0)=7#:Elem(0).mStmat(0,0)=9#
 rel=0.00009382158546960674:lin=0#:delta=0.000001152779361625:it=50:retry=2
 If mode=1 Then delta=0.001:retry=0
 If mode=2 Then rel=0.0000001
 If mode=3 Then it=49
 If mode=4 Then lin=0.000001
 If mode<>10 Then P3RegisterVerifiedIterationFailure 1.275,rel,lin,861,0.002146322153,183200#,0.0000000006503,delta,retry,it,185,"native-fixture-proof"
 If mode=5 Then GWActive=True
 If mode=6 Then V3CostSearchEnabled=True
 If mode=7 Then P3StageKind(1)="APPLY"
 If mode=8 Then P3FlowPolicyMode=0
 If mode=9 Then P3SrmReplayStart=1
 If mode=12 Then P3SrmReplayLimit=0
 P3BeginVerifiedFailureReuse
 If mode=11 Then
  reused=P3TryReuseVerifiedIterationFailure(1.3)
 Else
  reused=P3TryReuseVerifiedIterationFailure(1.275)
 End If
 again=P3TryReuseVerifiedIterationFailure(1.275)
 If mode=0 Then
  If Not reused Or again Or P3VerifiedFailureReuseCount()<>1 Or P3SrmFailureClass()<>"NONCONVERGENCE_BOUNDARY" Then Err.Raise 5,,"reuse contract"
 End If
 P3BeginVerifiedFailureReuse
 afterReset=P3TryReuseVerifiedIterationFailure(1.275)
 GoTo Done
Rejected:
 errCode=Err.Number:Err.Clear
Done:
 QAVerifiedFailureReuse=Array(errCode,reused,again,afterReset,TDisp(0),Elem(0).Stmat(0,0),Elem(0).mStmat(0,0))
End Function
''')
 ctl=app.VBE.CommandBars.FindControl(1,578)
 if ctl.Enabled:ctl.Execute()
 assert not app.VBE.CommandBars.FindControl(1,578).Enabled
 records=[]
 for mode in range(13):
  z=list(app.Run("'"+w.Name+"'!QAVerifiedFailureReuse",mode));assert z[4:]==[42,7,9],(mode,z)
  if 1<=mode<=9 or mode==12:assert z[0]==-2147221504+3298,(mode,z)
  else:assert z[0]==0,(mode,z)
  if mode==0:assert z[1] and not z[2] and not z[3],z
  if mode==10:assert not any(z[1:4]),z
  if mode==11:assert not z[1] and z[2] and not z[3],z
  records.append(dict(mode=mode,result=z))
 (out/'report.json').write_text(json.dumps(dict(passed=True,source_sha256=digest,records=records),indent=2),encoding='utf8');print('VERIFIED_FAILURE_REUSE_PASS',len(records),'cases; state unchanged, one-shot and unsupported scopes checked',flush=True)
finally:
 for w in list(app.Workbooks):w.Close(False)
 app.Quit()
assert hashlib.sha256(source.read_bytes()).hexdigest()==digest
