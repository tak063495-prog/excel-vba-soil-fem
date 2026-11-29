"""Replay the actual shared-budget/BAND trigger mismatch in native VBA."""
from pathlib import Path
import argparse,hashlib,json,shutil
import win32com.client
ap=argparse.ArgumentParser();ap.add_argument('--book',type=Path,required=True);ap.add_argument('--engine',type=Path);ap.add_argument('--out',type=Path,required=True);ap.add_argument('--expect-bug',action='store_true');a=ap.parse_args()
source=a.book.resolve();digest=hashlib.sha256(source.read_bytes()).hexdigest();out=a.out.resolve();out.mkdir(parents=True,exist_ok=False);target=out/'budget_probe.xlsm';shutil.copyfile(source,target)
app=win32com.client.gencache.EnsureDispatch(win32com.client.DispatchEx('Excel.Application'));app.Visible=False;app.DisplayAlerts=False;app.EnableEvents=False;app.AutomationSecurity=1
try:
 w=app.Workbooks.Open(str(target),UpdateLinks=0);cm=w.VBProject.VBComponents('FEMEngine').CodeModule
 if a.engine:
  cm.DeleteLines(1,cm.CountOfLines);cm.AddFromString(a.engine.read_text(encoding='utf-8-sig'))
 cm.AddFromString('''
Public Function QABudgetClassification(ByVal mode As Long) As Variant
 lastDof=-1:RelativeResidualFree=0.00009382158546960674:P6IterativeLastResidual=0#:P3ActivePlasticPointCount=861
 P3UserCancel=False:P3SearchFatal=False:mAccelAttemptFailure="BAND_SOLVE_FAILURE":mLineSearchFailure=""
 If mode=0 Or mode=4 Then
   P3SetGlobalBudgetFailure
 ElseIf mode=1 Then
   SetAnalysisFailure RESULT_GLOBAL_SINGULAR,"actual singular solver",vbObjectError+3305,-1,-1,185,49
 ElseIf mode=2 Then
   SetAnalysisFailure RESULT_NONCONVERGED,"other error",vbObjectError+3305,-1,-1,185,49
 ElseIf mode=3 Then
   mAccelAttemptFailure="TRIAL_STATE_FAILURE"
   SetAnalysisFailure RESULT_MATERIAL_ERROR,"material error",vbObjectError+4103,-1,-1,185,49
 ElseIf mode=5 Then
   mAccelAttemptFailure="LINESEARCH_NO_REDUCTION"
   SetAnalysisFailure RESULT_NONCONVERGED,"no residual reduction",vbObjectError+3204,-1,-1,185,49
 ElseIf mode=6 Then
   SetAnalysisFailure RESULT_NONCONVERGED,"cancelled",18,-1,-1,185,49
 End If
 If mode=4 Then P3ActivePlasticPointCount=0
 P3RecordRejectedAttempt 0.002146322153,0.0000000006503
 QABudgetClassification=Array(P3FailureKind,P3SrmFailureClass(),AnalysisErrorNumber,P3FailureResidual,P3FailureLinearResidual,P3FailurePlasticPoints,P3FailureLambda,P3FailureCorrection,P3AccelFailureReason())
End Function
''')
 ctl=app.VBE.CommandBars.FindControl(1,578)
 if ctl.Enabled:ctl.Execute()
 assert not app.VBE.CommandBars.FindControl(1,578).Enabled
 expected=[('LINEAR_SOLVER' if a.expect_bug else 'GLOBAL_ITERATION_LIMIT','NUMERICAL_FAILURE' if a.expect_bug else 'NONCONVERGENCE_BOUNDARY'),('LINEAR_SOLVER','NUMERICAL_FAILURE'),('LINEAR_SOLVER','NUMERICAL_FAILURE'),('CONSTITUTIVE_UPDATE','NUMERICAL_FAILURE'),('LINEAR_SOLVER' if a.expect_bug else 'GLOBAL_ITERATION_LIMIT','NUMERICAL_FAILURE'),('LINE_SEARCH','NONCONVERGENCE_BOUNDARY'),('LINEAR_SOLVER','NUMERICAL_FAILURE')]
 records=[]
 for mode in range(7):
  z=list(app.Run("'"+w.Name+"'!QABudgetClassification",mode));assert tuple(z[:2])==expected[mode],(mode,z)
  assert z[3]==0.00009382158546960674 and z[4]==0 and z[6]==0.002146322153 and z[7]==0.0000000006503,z
  records.append(dict(mode=mode,result=z))
 (out/'report.json').write_text(json.dumps(dict(passed=True,expected_old_bug=a.expect_bug,source_sha256=digest,records=records),indent=2),encoding='utf8');print('SHARED_BUDGET_CLASSIFICATION_PASS',len(records),'cases; expected_old_bug=',a.expect_bug,flush=True)
finally:
 for w in list(app.Workbooks):w.Close(False)
 app.Quit()
assert hashlib.sha256(source.read_bytes()).hexdigest()==digest
