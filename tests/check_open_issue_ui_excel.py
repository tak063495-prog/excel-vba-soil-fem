"""Current-build Excel checks for the already repaired1/27/38/69 paths."""
from pathlib import Path
import argparse,hashlib,json,shutil
import win32com.client
ap=argparse.ArgumentParser();ap.add_argument('--book',type=Path,required=True);ap.add_argument('--out',type=Path,required=True);a=ap.parse_args()
out=a.out.resolve();out.mkdir(parents=True,exist_ok=False);source=a.book.resolve();target=out/'ui_controls.xlsm';shutil.copyfile(source,target)
app=win32com.client.gencache.EnsureDispatch(win32com.client.DispatchEx('Excel.Application'))
app.Visible=False;app.DisplayAlerts=False;app.EnableEvents=False;app.AutomationSecurity=1
records=[]
try:
 w=app.Workbooks.Open(str(target),UpdateLinks=0)
 for ws in w.Worksheets:ws.Unprotect()
 driver=w.VBProject.VBComponents.Add(1);driver.Name='OpenIssueUiQA'
 driver.CodeModule.AddFromString('''Option Explicit
Public Function QAScope() As String
 On Error GoTo Failed
 Call FEMInvalidateSettingCache
 Call FEMValidateAnalysisScope
 QAScope="PASS":Exit Function
Failed:QAScope="ERROR|" & Err.Description
End Function
Public Function QALayoutGuard() As String
 On Error GoTo Failed
 FEMUiPreflightRuntimeLayout ThisWorkbook.Worksheets("高速化設定")
 QALayoutGuard="PASS":Exit Function
Failed:QALayoutGuard="ERROR|" & Err.Description
End Function
''')
 def run(n,*args):return app.Run("'"+w.Name+"'!"+n,*args)
 for solver in ['BAND_LU','BAND_LDLT_EXPERIMENTAL']:
  run('FEMWriteTextSetting','SOLVER',solver);run('FEMWriteNumericSetting','CONSOL_ENABLE',0)
  assert run('QAScope')=='PASS'
  run('FEMWriteNumericSetting','CONSOL_ENABLE',1);result=run('QAScope')
  assert result.startswith('ERROR|') and '未対応' in result and 'FIXED_STRESS' in result,result
  records.append(dict(issue=1,case='unsupported_legacy_consolidation',solver=solver,passed=True,result=result))
 run('FEMWriteNumericSetting','CONSOL_ENABLE',0)
 for sheet in ['結果塑性','結果増分']:
  ws=w.Worksheets(sheet);ws.Range('A1').Value2='previous-run';ws.Range('D3000').Value2=123456
 run('FEMIncrementReset')
 for sheet in ['結果塑性','結果増分']:
  ws=w.Worksheets(sheet);assert ws.Range('A1').Value2 is None and ws.Range('D3000').Value2 is None
 records.append(dict(issue=38,case='clear_previous_run_in_all_mode',passed=True))
 for unused in [0,1,2]:
  ws=w.Worksheets('形状入力');ws.Range('B8:D2000').ClearContents();ws.Range('G8:J2000').ClearContents()
  points=[(10,0,0),(20,2,0),(30,2,2),(40,0,2)]+[(99+i,3+i,3) for i in range(unused)]
  ws.Range('B8').GetResize(len(points),3).Value=tuple(points)
  ws.Range('H8:J8').Value=(('外側','10,20,30,40',1),)
  run('FEMUiBuildGeometry');legacy=w.Worksheets('図形定義');start=26
  assert legacy.Cells(start+6,1).Value2=='未使用の点番号'
  ids=[int(legacy.Cells(start+7+i,1).Value2) for i in range(unused)]
  assert ids==[99+i for i in range(unused)] and legacy.Range('L1').Value2==4
  records.append(dict(issue=69,unused_points=unused,header_preserved=True,unused_ids=ids,used_coordinates=4,passed=True))
 ws=w.Worksheets('高速化設定');ws.Range('C12').Formula='=C11'
 assert run('QALayoutGuard')=='PASS'
 ws.Range('A9').EntireRow.Insert();before=ws.UsedRange.Formula
 result=run('QALayoutGuard');assert result.startswith('ERROR|') and '数式' in result,result
 assert ws.UsedRange.Formula==before
 w.Save();w.Close(False);w=app.Workbooks.Open(str(target),UpdateLinks=0)
 assert w.Worksheets('高速化設定').UsedRange.Formula==before
 records.append(dict(issue=27,case='formula_relocation_rejected_before_write',passed=True,result=result,settings_formulas_unchanged=True,reopened=True))
 report=dict(passed=True,source_sha256=hashlib.sha256(source.read_bytes()).hexdigest(),records=records)
 (out/'report.json').write_bytes(json.dumps(report,ensure_ascii=False,indent=2).encode('utf8'))
 print('PASS: current native UI/scope controls',len(records),flush=True)
finally:
 for wb in list(app.Workbooks):wb.Close(False)
 app.Quit()
