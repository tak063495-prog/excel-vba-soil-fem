"""Replay the actual shared-budget/BAND trigger mismatch in native VBA."""
from pathlib import Path
import argparse,hashlib,json,shutil
import win32com.client
ap=argparse.ArgumentParser();ap.add_argument('--book',type=Path,required=True);ap.add_argument('--engine',type=Path);ap.add_argument('--out',type=Path,required=True);ap.add_argument('--expect-bug',action='store_true');ap.add_argument('--expect-stagnation-bug',action='store_true');a=ap.parse_args()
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
 ElseIf mode=7 Or mode=8 Then
   mAccelAttemptFailure=IIf(mode=7,"GLOBAL_STAGNATION","ELASTIC_STAGNATION")
   SetAnalysisFailure RESULT_NONCONVERGED,"early stagnation",vbObjectError+3202,-1,-1,185,17
 ElseIf mode=9 Then
   SetAnalysisFailure RESULT_NONCONVERGED,"generic legacy code without exhausted budget",vbObjectError+3202,-1,-1,185,17
 End If
 If mode=4 Then P3ActivePlasticPointCount=0
 P3RecordRejectedAttempt 0.002146322153,0.0000000006503
 QABudgetClassification=Array(P3FailureKind,P3SrmFailureClass(),AnalysisErrorNumber,P3FailureResidual,P3FailureLinearResidual,P3FailurePlasticPoints,P3FailureLambda,P3FailureCorrection,P3AccelFailureReason())
End Function
Public Function QAStagnationAbort(ByVal mode As Long) As Variant
 Dim classified As Variant,stopSearch As Boolean
 classified=QABudgetClassification(mode)
 P3SrmTrialClassification=P3SrmFailureClass()
 P3SrmLower=1.1:P3SrmUpper=1.5:P3FosFail=1.5:P3FosBracket=True:FSS=1.1
 P3FosInterpretation="NUMERICAL_BRACKET"
 stopSearch=P3SrmAbortIfFatal()
 QAStagnationAbort=Array(stopSearch,P3SrmTrialClassification,P3FosInterpretation,P3FosBracket,P3FosFail,P3SrmUpper,FSS,P3FosPass)
End Function
''')
 ctl=app.VBE.CommandBars.FindControl(1,578)
 if ctl.Enabled:ctl.Execute()
 assert not app.VBE.CommandBars.FindControl(1,578).Enabled
 expected=[('LINEAR_SOLVER' if a.expect_bug else 'GLOBAL_ITERATION_LIMIT','NUMERICAL_FAILURE' if a.expect_bug else 'NONCONVERGENCE_BOUNDARY'),('LINEAR_SOLVER','NUMERICAL_FAILURE'),('LINEAR_SOLVER','NUMERICAL_FAILURE'),('CONSTITUTIVE_UPDATE','NUMERICAL_FAILURE'),('LINEAR_SOLVER' if a.expect_bug else 'GLOBAL_ITERATION_LIMIT','NUMERICAL_FAILURE'),('LINE_SEARCH','NONCONVERGENCE_BOUNDARY'),('LINEAR_SOLVER','NUMERICAL_FAILURE')]
 expected += [('GLOBAL_ITERATION_LIMIT','NONCONVERGENCE_BOUNDARY') if a.expect_stagnation_bug else ('GLOBAL_STAGNATION','NUMERICAL_FAILURE')]*2
 expected += [('GLOBAL_ITERATION_LIMIT','NONCONVERGENCE_BOUNDARY') if a.expect_stagnation_bug else ('LINEAR_SOLVER','NUMERICAL_FAILURE')]
 records=[]
 for mode in range(10):
  z=list(app.Run("'"+w.Name+"'!QABudgetClassification",mode));assert tuple(z[:2])==expected[mode],(mode,z)
  assert z[3]==0.00009382158546960674 and z[4]==0 and z[6]==0.002146322153 and z[7]==0.0000000006503,z
  records.append(dict(mode=mode,result=z))
 abort_controls=[]
 for mode in [7,8]:
  z=list(app.Run("'"+w.Name+"'!QAStagnationAbort",mode))
  if a.expect_stagnation_bug:
   assert z[0:4]==[False,'NONCONVERGENCE_BOUNDARY','NUMERICAL_BRACKET',True],z
  else:
   assert z==[True,'NUMERICAL_FAILURE','UNDETERMINED',False,0,0,0,1.1],z
  abort_controls.append(dict(mode=mode,result=z))
 (out/'report.json').write_text(json.dumps(dict(passed=True,expected_old_bug=a.expect_bug,expected_stagnation_bug=a.expect_stagnation_bug,source_sha256=digest,scope='Actual VBA failure classification and SRM abort with controlled diagnostic inputs, not a physical nonassociated model',records=records,abort_controls=abort_controls),indent=2),encoding='utf8');print('SHARED_BUDGET_CLASSIFICATION_PASS',len(records),'classification and',len(abort_controls),'abort controls; expected_old_bug=',a.expect_bug,flush=True)
finally:
 for w in list(app.Workbooks):w.Close(False)
 app.Quit()
assert hashlib.sha256(source.read_bytes()).hexdigest()==digest
