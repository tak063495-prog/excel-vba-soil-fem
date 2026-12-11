"""Compile current registered VBA into an owned copy of a supplied workbook."""
from pathlib import Path
import argparse,hashlib,json,shutil
import win32com.client,win32process,win32gui
from workbook_audit import modules
from check_embedded_sources import normalize

p=argparse.ArgumentParser();p.add_argument('--source',type=Path,required=True);p.add_argument('--out',type=Path,required=True);a=p.parse_args()
root=Path(__file__).resolve().parents[1];source=a.source.resolve();out=a.out.resolve();out.mkdir(exist_ok=False)
digest=hashlib.sha256(source.read_bytes()).hexdigest();target=out/'candidate.xlsm';shutil.copy2(source,target)
dlls={}
for dll in source.parent.glob('*.dll'):
    shutil.copy2(dll,out/dll.name);dlls[dll.name]=hashlib.sha256(dll.read_bytes()).hexdigest()
existing=set()
def record_excel(hwnd,unused):
    if win32gui.GetClassName(hwnd)=='XLMAIN':existing.add(win32process.GetWindowThreadProcessId(hwnd)[1])
    return True
win32gui.EnumWindows(record_excel,None)
app=win32com.client.gencache.EnsureDispatch(win32com.client.DispatchEx('Excel.Application'))
owner_pid=win32process.GetWindowThreadProcessId(app.Hwnd)[1]
if not owner_pid or owner_pid in existing:raise RuntimeError('Build did not create a separate Excel process; existing sessions were not changed.')
(out/'excel_owner.json').write_text(json.dumps(dict(pid=owner_pid,preexisting_pids=sorted(existing),owned_separate_instance=True)),encoding='utf8')
app.Visible=False;app.DisplayAlerts=False;app.EnableEvents=False;app.AutomationSecurity=1
try:
    w=app.Workbooks.Open(str(target),UpdateLinks=0)
    for ws in w.Worksheets:ws.Unprotect()
    catalog=json.loads((root/'src/vba/modules.json').read_bytes())
    for item in catalog:
        try:component=w.VBProject.VBComponents(item['name'])
        except Exception:component=w.VBProject.VBComponents.Add(1);component.Name=item['name']
        cm=component.CodeModule;code=(root/'src/vba'/item['file']).read_text(encoding='utf-8-sig')
        code='\n'.join(line for line in code.splitlines() if not line.startswith('Attribute VB_'))
        cm.DeleteLines(1,cm.CountOfLines);cm.AddFromString(code)
    print('IMPORTED; COMPILING',len(catalog),flush=True)
    ctl=app.VBE.CommandBars.FindControl(1,578)
    if ctl.Enabled:ctl.Execute()
    if app.VBE.CommandBars.FindControl(1,578).Enabled:
        detail=dict(compile_passed=False,excel_pid=win32process.GetWindowThreadProcessId(app.Hwnd)[1])
        try:
            pane=app.VBE.ActiveCodePane;cm=pane.CodeModule
            try:selection=pane.GetSelection()
            except Exception:selection=pane.GetSelection(0,0,0,0)
            detail.update(component=cm.Parent.Name,selection=list(selection),code=cm.Lines(max(1,int(selection[0])-2),5))
        except Exception as error:detail['diagnostic_error']=str(error)
        (out/'compile_failure.json').write_bytes(json.dumps(detail,ensure_ascii=False,indent=2).encode())
        print(json.dumps(detail,ensure_ascii=True),flush=True)
        raise RuntimeError('VBA compile did not complete; see compile_failure.json')
    for name in ['FEMEnsureStageSheets','FEMUiPrepareInputs','FEMUiBindSettings','FEMUiValidateSettings']:
        for ws in w.Worksheets:ws.Unprotect()
        app.Run("'"+w.Name+"'!"+name)
    app.Run("'"+w.Name+"'!FEMWriteBuildStamp",False)
    assert app.Run("'"+w.Name+"'!FEMReadSetting",'DEFORMATION_MODE',-999)==0
    assert app.Run("'"+w.Name+"'!FEMReadSetting",'VIEW_DEFORMATION_REFERENCE',-999)==0
    w.Save();w.Close(False)
finally:
    for w in list(app.Workbooks):w.Close(False)
    app.Quit()
embedded=modules(target.read_bytes())
for item in catalog:assert normalize((root/'src/vba'/item['file']).read_text(encoding='utf-8-sig'))==embedded[item['file']],item
assert hashlib.sha256(source.read_bytes()).hexdigest()==digest
report=dict(passed=True,compile_passed=True,source_sha256=digest,workbook_sha256=hashlib.sha256(target.read_bytes()).hexdigest(),registered_modules=len(catalog),embedded_modules=len(embedded),dll_sha256=dlls)
(out/'build.json').write_bytes(json.dumps(report,indent=2).encode())
print('PASS: compiled, settings migrated, embedded source audited',flush=True)
