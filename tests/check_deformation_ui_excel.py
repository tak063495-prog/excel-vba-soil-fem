"""Reopen an example, rebuild front UI, read construction table, draw saved gauge."""
from pathlib import Path
import argparse,hashlib,json,shutil
import win32com.client
p=argparse.ArgumentParser();p.add_argument('--book',type=Path,required=True);p.add_argument('--out',type=Path,required=True);a=p.parse_args()
source=a.book.resolve();digest=hashlib.sha256(source.read_bytes()).hexdigest();out=a.out.resolve();out.mkdir(exist_ok=False);target=out/'ui_check.xlsm';shutil.copy2(source,target)
for dll in source.parent.glob('*.dll'):shutil.copy2(dll,out/dll.name)
app=win32com.client.gencache.EnsureDispatch(win32com.client.DispatchEx('Excel.Application'));app.Visible=False;app.DisplayAlerts=False;app.EnableEvents=False;app.AutomationSecurity=1
try:
    w=app.Workbooks.Open(str(target),UpdateLinks=0);component=w.VBProject.VBComponents.Add(1);component.Name='DeformationUiQA'
    component.CodeModule.AddFromString('''Option Explicit
Public Function DeformationUiCheck() As Variant
 On Error GoTo Failed
 Dim ws As Worksheet, original As Worksheet, r As Long, finalStage As Long, expected As Long
 SuppressUserMessages=True
 FEM24Install
 Set ws=ThisWorkbook.Worksheets("結果"):ws.Unprotect
 ws.Range("C4").Value2="施工変位"
 FEM24Refresh ws
 If Len(FEM24Error)>0 Then Err.Raise vbObjectError+8256,,FEM24Error
 Set original=ThisWorkbook.Worksheets("施工変位")
 finalStage=CLng(original.Cells(original.Rows.Count,1).End(xlUp).Value2)
 For r=2 To original.Cells(original.Rows.Count,1).End(xlUp).Row
  If CLng(original.Cells(r,1).Value2)=finalStage Then
   expected=IIf(CDbl(original.Cells(r,5).Value2)>2.000000001,0,1)
   If original.Cells(r,11).Value2<>expected Then Err.Raise vbObjectError+8256,,"active-node flag after fill removal"
  End If
 Next r
 If ws.Cells(7,2).Value2<>original.Cells(1,2).Value2 Or ws.Cells(7,11).Value2<>original.Cells(1,11).Value2 Then Err.Raise vbObjectError+8256,,"construction headers"
 If ws.Cells(8,3).Value2<>original.Cells(2,3).Value2 Then Err.Raise vbObjectError+8256,,"construction node data"
 FEMWriteNumericSetting "VIEW_DEFORMATION_REFERENCE",1
 FEMViewResult
 If Len(FEMViewerLastError)>0 Then Err.Raise vbObjectError+8256,,FEMViewerLastError
 DeformationUiCheck=Array(True,ws.Cells(7,2).Value2,ws.Cells(7,11).Value2,FEMViewerElementCount,Len(FEMViewerLastSvg)):Exit Function
Failed:DeformationUiCheck=Array(False,Err.Description)
End Function
''')
    result=list(app.Run("'"+w.Name+"'!DeformationUiCheck"));assert result[0] and result[3]>0 and result[4]>0,result
    w.Close(False)
finally:
    for w in list(app.Workbooks):w.Close(False)
    app.Quit()
assert hashlib.sha256(source.read_bytes()).hexdigest()==digest
(out/'report.json').write_text(json.dumps(dict(passed=True,source_sha256=digest,result=result,active_node_flags_checked=True,scope='Fresh Excel reopen of hypothetical 2m ground + removed 2m fill; front UI construction table and saved reference drawing, no solve'),ensure_ascii=False,indent=2),encoding='utf8')
print('PASS: reopened construction UI and saved-reference result drawing',flush=True)
