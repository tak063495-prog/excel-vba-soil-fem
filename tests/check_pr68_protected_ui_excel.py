"""Exercise the actual validation migration on protected/reopened Excel sheets."""
from pathlib import Path
import argparse,hashlib,json,shutil
import win32com.client
p=argparse.ArgumentParser();p.add_argument('--book',type=Path,required=True);p.add_argument('--out',type=Path,required=True);a=p.parse_args()
source=a.book.resolve();out=a.out.resolve();out.mkdir(parents=True,exist_ok=False);target=out/'protected_ui.xlsm';shutil.copyfile(source,target)
app=win32com.client.gencache.EnsureDispatch(win32com.client.DispatchEx('Excel.Application'));app.DisplayAlerts=False;app.EnableEvents=False;app.AutomationSecurity=1
try:
 w=app.Workbooks.Open(str(target),UpdateLinks=0);component=w.VBProject.VBComponents.Add(1);component.Name='ProtectedUiQA'
 component.CodeModule.AddFromString('''Option Explicit
Public Function QAProtectedMigration() As String
 On Error GoTo Failed
 SuppressUserMessages=True
 Call GWEnsureProfileSetting
 Call NewtonProgressEnsureSettings
 QAProtectedMigration="PASS":Exit Function
Failed:QAProtectedMigration="ERROR|" & CStr(Err.Number) & "|" & Err.Description
End Function
Public Function QAProtectedValidationFailure() As Variant
 On Error GoTo Failed
 FEMUiReplaceValidation ThisWorkbook.Worksheets("解析設定").Range("Z200"),"="
 QAProtectedValidationFailure=Array("UNEXPECTED_SUCCESS",False):Exit Function
Failed:QAProtectedValidationFailure=Array("ERROR",ThisWorkbook.Worksheets("解析設定").ProtectContents)
End Function
''')
 def run(name):return app.Run("'"+w.Name+"'!"+name)
 for name in ['設定','解析設定']:
  ws=w.Worksheets(name);ws.Unprotect();ws.Protect(Password='',DrawingObjects=True,Contents=True,Scenarios=True)
 original=w.Worksheets('解析設定').Range('C10').Formula
 before=w.Worksheets('解析設定').Cells(w.Worksheets('解析設定').Rows.Count,6).End(-4162).Row
 first=run('QAProtectedMigration');assert first=='PASS',first
 rows=w.Worksheets('解析設定').Cells(w.Worksheets('解析設定').Rows.Count,6).End(-4162).Row
 assert rows>before
 for name in ['設定','解析設定']:assert w.Worksheets(name).ProtectContents
 assert w.Worksheets('解析設定').Range('C10').Formula==original
 second=run('QAProtectedMigration');assert second=='PASS'
 assert w.Worksheets('解析設定').Cells(w.Worksheets('解析設定').Rows.Count,6).End(-4162).Row==rows
 failure=list(run('QAProtectedValidationFailure'));assert failure==['ERROR',True],failure
 w.Save();w.Close(False);w=app.Workbooks.Open(str(target),UpdateLinks=0)
 reopened=run('QAProtectedMigration');assert reopened=='PASS',reopened
 for name in ['設定','解析設定']:assert w.Worksheets(name).ProtectContents
 report=dict(passed=True,source_sha256=hashlib.sha256(source.read_bytes()).hexdigest(),first=first,idempotent=second,reopened=reopened,failed_validation_restored_protection=failure,existing_formula_unchanged=True,original_last_row=before,updated_last_row=rows)
 (out/'report.json').write_bytes(json.dumps(report,indent=2).encode('utf8'));print('PASS: protected migration, idempotence, exception restoration and reopen',flush=True)
finally:
 for wb in list(app.Workbooks):wb.Close(False)
 app.Quit()
