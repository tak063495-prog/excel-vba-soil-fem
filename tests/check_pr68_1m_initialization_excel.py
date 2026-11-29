"""Reach original1m node/material/element initialization, then stop before stiffness.

The injected early stop exists only in a disposable workbook copy. This is not
a gravity/SRM convergence test and does not produce a physical analysis result.
"""
from pathlib import Path
import argparse,hashlib,json,shutil
import win32com.client
p=argparse.ArgumentParser();p.add_argument('--book',type=Path,required=True);p.add_argument('--out',type=Path,required=True);a=p.parse_args()
source=a.book.resolve();out=a.out.resolve();out.mkdir(parents=True,exist_ok=False);target=out/'input_initialize_only.xlsm';shutil.copyfile(source,target)
app=win32com.client.gencache.EnsureDispatch(win32com.client.DispatchEx('Excel.Application'));app.Visible=False;app.DisplayAlerts=False;app.EnableEvents=False;app.AutomationSecurity=1
try:
 w=app.Workbooks.Open(str(target),UpdateLinks=0);cm=w.VBProject.VBComponents('FEM').CodeModule;code=cm.Lines(1,cm.CountOfLines)
 code=code.replace('Option Explicit','Option Explicit\nPublic QA1mReached As Boolean',1)
 needle='Function SetElmMat() As Boolean';assert code.count(needle)==1
 code=code.replace(needle,needle+'''
  QA1mReached=True
  SetAnalysisFailure RESULT_INPUT_ERROR,"EXPECTED_INPUT_INITIALIZATION_BOUNDARY",vbObjectError+3990,-1,-1,0,0
  SetElmMat=False
  Exit Function
''')
 code+='''
Public Function QA1mInitializeOnly() As Variant
 On Error GoTo Failed
 SuppressUserMessages=True:QA1mReached=False
 Call P0_RunAnalysis
 QA1mInitializeOnly=Array(QA1mReached,ResultStatus,AnalysisErrorNumber,NumberOfFreeNode,NumberOfElement,lastDof+1, _
 Material(10).cohesion,Material(11).cohesion,P3SuccessfulIncrementCount,AnalysisMessage)
 Exit Function
Failed:QA1mInitializeOnly=Array(False,"ERROR",Err.Number,Err.Description)
End Function
'''
 cm.DeleteLines(1,cm.CountOfLines);cm.AddFromString(code)
 result=list(app.Run("'"+w.Name+"'!QA1mInitializeOnly"))
 assert result[:9]==[True,'INPUT_ERROR',-2147217514,24568,12117,49136,6000,6000,0],result
 assert 'EXPECTED_INPUT_INITIALIZATION_BOUNDARY' in result[9]
 report=dict(passed=True,source_sha256=hashlib.sha256(source.read_bytes()).hexdigest(),result=result,scope='Actual original1m P0 settings/input initialization through nodes/materials/elements; intentional test-only stop before element stiffness; no physical solve or convergence claimed')
 (out/'report.json').write_bytes(json.dumps(report,indent=2).encode('utf8'));print('PASS:1m P0 input initialization reached, no stiffness/solve,24568nodes/12117elements/49136DOF,c6000',flush=True)
finally:
 for wb in list(app.Workbooks):wb.Close(False)
 app.Quit()
