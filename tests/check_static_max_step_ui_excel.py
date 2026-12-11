"""Migrate an existing UI, edit its real C cells, and verify actual load steps."""
from pathlib import Path
import argparse,csv,hashlib,json,subprocess
import psutil,win32com.client,win32process

ap=argparse.ArgumentParser(description=__doc__);ap.add_argument('--book',type=Path,required=True);ap.add_argument('--out',type=Path,required=True);a=ap.parse_args();a.out=a.out.resolve();a.out.mkdir(parents=True,exist_ok=False);root=Path(__file__).resolve().parents[1];digest=hashlib.sha256(a.book.read_bytes()).hexdigest()
data=json.loads((root/'tests/fixtures/face_support/static.json').read_text(encoding='utf8'));data['name']='static_max_ui';data['settings'].update(STATIC_INITIAL_STEPS=1,STATIC_MAX_STEP=.2,STATIC_KEEP_ACCEPTED_STEP=1,ACCEL_TRACE=1,EXPORT_MODE='STAGE')
fixture=a.out/'input.json';fixture.write_text(json.dumps(data),encoding='utf8');prepared=a.out/'prepared'
with (a.out/'prepare.log').open('w',encoding='utf8') as log:
    rc=subprocess.run(['pwsh','-NoProfile','-File',str(root/'tests/run_groundwater_fixture.ps1'),'-Book',str(a.book.resolve()),'-Fixture',str(fixture),'-Out',str(prepared),'-Flow','INCONSISTENT','-PrepareOnly'],cwd=root,stdout=log,stderr=subprocess.STDOUT).returncode
assert rc==0,a.out/'prepare.log'
book=prepared/'static_max_ui.xlsm';before={p.pid for p in psutil.process_iter(['name']) if (p.info['name'] or '').lower()=='excel.exe'};win32com.client.gencache.GetClassForCLSID=lambda _:None;app=win32com.client.DispatchEx('Excel.Application');_,pid=win32process.GetWindowThreadProcessId(app.Hwnd);assert pid not in before
(a.out/'excel_owner.json').write_text(json.dumps(dict(pid=pid,start=psutil.Process(pid).create_time(),preexisting_pids=list(before))));app.Visible=False;app.DisplayAlerts=False;app.EnableEvents=False;app.AutomationSecurity=1;w=None
try:
    w=app.Workbooks.Open(str(book),UpdateLinks=0);macro="'"+w.Name+"'!"
    pages=['メッシュ設定','解析設定','高速化設定','出力・表示','詳細設定']
    for page in pages:w.Worksheets(page).Unprotect()
    # The fixture loader uses key names as labels. Run the real registry
    # upgrade first so the migration reads production labels and defaults.
    app.Run(macro+'FEMWriteBuildStamp',False)
    for page in pages:w.Worksheets(page).Unprotect()
    def keyrows(sheet,column,key):
        last=sheet.Cells(sheet.Rows.Count,column).End(-4162).Row
        return [r for r in range(1,last+1) if str(sheet.Cells(r,column).Value2 or '').strip().upper()==key]
    analysis=w.Worksheets('解析設定');legacy=w.Worksheets('設定')
    for page in pages:
        ws=w.Worksheets(page)
        for row in keyrows(ws,6,'STATIC_MAX_STEP'):ws.Range(ws.Cells(row,2),ws.Cells(row,7)).ClearContents()
    internal=keyrows(legacy,5,'STATIC_MAX_STEP');assert len(internal)==1;legacy.Cells(internal[0],3).Value2=.2
    initial=keyrows(analysis,6,'STATIC_INITIAL_STEPS');assert len(initial)==1;analysis.Cells(initial[0],3).Formula='=1+0'
    last=analysis.Cells(analysis.Rows.Count,6).End(-4162).Row
    original={str(analysis.Cells(r,6).Value2):(r,analysis.Cells(r,3).Formula) for r in range(8,last+1) if analysis.Cells(r,6).Value2}
    app.Run(macro+'FEMUiAfterLayout');analysis.Visible=-1
    rows=keyrows(analysis,6,'STATIC_MAX_STEP');assert len(rows)==1;row=rows[0];cell=analysis.Cells(row,3)
    visible=dict(row=row,value=cell.Value2,label=str(analysis.Cells(row,2).Value2),legacy_label=str(legacy.Cells(internal[0],2).Value2))
    (a.out/'visible.json').write_text(json.dumps(visible,ensure_ascii=False,indent=2),encoding='utf8')
    assert float(cell.Value2)==.2 and '静的増分上限' in visible['label'],visible
    assert not cell.Locked
    for key,(r,formula) in original.items():assert analysis.Cells(r,6).Value2==key and analysis.Cells(r,3).Formula==formula,key
    cases=[]
    for value,expected in [(.2,True),(1e-6,True),(1.,True),(0.,False),(1.000001,False)]:
        cell.Value2=value;analysis.Calculate();valid=bool(cell.Validation.Value);assert valid==expected,(value,valid);cases.append(dict(value=value,accepted=valid))
    cell.Value2=1.;app.Run(macro+'FEMUiAfterLayout');assert keyrows(analysis,6,'STATIC_MAX_STEP')==[row] and float(cell.Value2)==1.
    assert analysis.Cells(initial[0],3).Formula=='=1+0'
    w.Save();w.Close(False);w=None;w=app.Workbooks.Open(str(book),UpdateLinks=0);macro="'"+w.Name+"'!";app.Run(macro+'FEMUiUpdateLayout');analysis=w.Worksheets('解析設定');assert keyrows(analysis,6,'STATIC_MAX_STEP')==[row] and float(analysis.Cells(row,3).Value2)==1.
    w.VBProject.VBComponents('FEMEngine').CodeModule.AddFromString('''
Public Function SMUIRun() As Variant
 SuppressUserMessages=True
 P0_RunAnalysis
 SMUIRun=Array(ResultStatus,AnalysisMessage,P6ReadSetting("STATIC_MAX_STEP",-1#),P6ReadSetting("STATIC_INITIAL_STEPS",-1#))
End Function
''')
    compile=app.VBE.CommandBars.FindControl(1,578)
    if compile.Enabled:compile.Execute()
    assert not app.VBE.CommandBars.FindControl(1,578).Enabled
    result=list(app.Run(macro+'SMUIRun'));assert result[0]=='PASS' and result[2:]==[1.,1.],result
finally:
    if w is not None:w.Close(False)
    app.Quit()
groups={}
for path in prepared.rglob('solver_events.csv'):
    values={}
    for event in csv.DictReader(path.open(encoding='cp932')):
        if event['event']=='INCREMENT_ACCEPT':
            fields=dict(v.split('=',1) for v in event['detail'].split(';') if '=' in v);values.setdefault(event['stage'],[]).append(float(fields['lambda_target']))
    if len(values)>len(groups):groups=values
assert groups=={'1':[1.],'2':[1.]},groups
assert hashlib.sha256(a.book.read_bytes()).hexdigest()==digest
(a.out/'verification.json').write_text(json.dumps(dict(passed=True,default=.2,visible_c_row=row,validation=cases,existing_analysis_values_and_formulas_preserved=True,idempotent_and_reopened=True,accepted_load_factors=groups),indent=2),encoding='utf8');print(json.dumps(groups),flush=True)
