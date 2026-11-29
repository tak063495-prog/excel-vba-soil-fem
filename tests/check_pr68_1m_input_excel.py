"""Validate the original prepared 1m input and effective limits without solving."""
from pathlib import Path
import argparse,hashlib,json,shutil
import win32com.client
p=argparse.ArgumentParser();p.add_argument('--book',type=Path,required=True);p.add_argument('--out',type=Path,required=True);a=p.parse_args()
source=a.book.resolve();out=a.out.resolve();out.mkdir(parents=True,exist_ok=False);target=out/'input_preflight.xlsm';shutil.copyfile(source,target)
app=win32com.client.gencache.EnsureDispatch(win32com.client.DispatchEx('Excel.Application'));app.Visible=False;app.DisplayAlerts=False;app.EnableEvents=False;app.AutomationSecurity=1
try:
 w=app.Workbooks.Open(str(target),UpdateLinks=0);m=w.VBProject.VBComponents.Add(1);m.Name='InputPreflightQA'
 m.CodeModule.AddFromString('''Option Explicit
Public Function QA1mInput() As Variant
 On Error GoTo Failed
 SuppressUserMessages=True
 Call GWEnsureProfileSetting
 Call NewtonProgressEnsureSettings
 Call FEMPreparedAssertGeometry
 Call FEMPreparedValidateMesh
 QA1mInput=Array("PASS",ThisWorkbook.Worksheets("節点データ").Cells(Rows.Count,1).End(xlUp).Row-1, _
 ThisWorkbook.Worksheets("要素データ").Cells(Rows.Count,1).End(xlUp).Row-1, _
 P3_MAX_GLOBAL_ITERATIONS,P3_LINESEARCH_MAX,FEMReadSetting("NEWTON_PROGRESS_CONTINUE",0#), _
 FEMReadSetting("ASSOCIATED_ENERGY_RECOVERY",0#),ThisWorkbook.Worksheets("材料データ").Range("G12").Value2, _
 ThisWorkbook.Worksheets("材料データ").Range("G13").Value2,FEMReadSetting("MESH_GEN_COMPARE",0#))
 Exit Function
Failed:QA1mInput=Array("ERROR",Err.Description)
End Function
''')
 result=list(app.Run("'"+w.Name+"'!QA1mInput"))
 assert result==['PASS',24568,12117,50,4,0,0,6000,6000,3],result
 report=dict(passed=True,source_sha256=hashlib.sha256(source.read_bytes()).hexdigest(),result=result,scope='Actual Excel prepared geometry/mesh and effective settings validation only; no1m gravity or SRM solve')
 (out/'report.json').write_bytes(json.dumps(report,indent=2).encode('utf8'));print('PASS: original prepared1m mesh, c6000,50 shared iterations,4 line-search attempts, opt-in controls OFF',flush=True)
finally:
 for wb in list(app.Workbooks):wb.Close(False)
 app.Quit()
