"""Run actual Excel deformation fixtures; compare independent column solutions."""
from pathlib import Path
import argparse,csv,hashlib,json,math,shutil,time
import win32com.client,win32process
from deformation_models import column,without_reference

DRIVER='''Option Explicit
Public Function DeformationRun() As Variant
 On Error GoTo Failed
 SuppressUserMessages=True
 P0_RunAnalysis
 If Not AnalysisOK Then DeformationRun=Array(False,ResultStatus,AnalysisMessage,FSS,FEMReferenceStage(),RelativeResidualFree,0,0,0):Exit Function
 DeformationRun=Array(AnalysisOK,ResultStatus,AnalysisMessage,FSS,FEMReferenceStage(),RelativeResidualFree,Material(0).fai,Material(0).psai,Material(0).cohesion)
 Exit Function
Failed:DeformationRun=Array(False,"ERROR",Err.Description,0,0,0,0,0,0)
End Function
Public Function DeformationLoadFrame(ByVal folder As String) As Variant
 On Error GoTo Failed
 SuppressUserMessages=True:P3LoadTimeFrame folder
 DeformationLoadFrame=Array(True,FEMReferenceStage(),FSTime,FSAccepted):Exit Function
Failed:DeformationLoadFrame=Array(False,Err.Description)
End Function
Public Function DeformationReadReference(ByVal folder As String,ByVal prefix As Long) As Variant
 Dim before As Long,ok As Boolean
 before=FreeFile:ok=FEMReferenceRead(folder,prefix)
 DeformationReadReference=Array(ok,before,FreeFile,FEMReferenceStage())
End Function
Public Function DeformationPlot() As String
 On Error GoTo Failed
 SuppressUserMessages=True:FEMViewResult
 If Len(FEMViewerLastError)>0 Then Err.Raise vbObjectError+8254,,FEMViewerLastError
 DeformationPlot=FEMViewerLastSvg:Exit Function
Failed:DeformationPlot="ERROR|" & Err.Description
End Function
'''


def configure(app,w,d):
    book_name=w.Name
    run=lambda n,*args:app.Run("'"+book_name+"'!"+n,*args)
    for ws in w.Worksheets: ws.Unprotect()
    run('FEMEnsureStageSheets')
    def rows(sheet,r,c,data):
        if data:
            n=max(map(len,data));w.Worksheets(sheet).Cells(r,c).GetResize(len(data),n).Value2=tuple(tuple(row+[None]*(n-len(row))) for row in data)
    for sheet,key in [('節点データ','nodes'),('要素データ','elements'),('材料データ','materials'),('ステージ','stages'),('載荷','loads'),('接合','jointPairs')]:
        w.Worksheets(sheet).Range('A2:N60001').ClearContents();rows(sheet,2,1,d.get(key))
    assert w.Worksheets('節点データ').Range('A2').Value2==1
    run('FEMWaterInstallUi');water=d['water'];ws=w.Worksheets('水条件')
    for address in ['A12:D211','F12:J211','L12:T211','V12:AB211','AC12:AL211','A216:F415','V216:AB415','V420:X2000']: ws.Range(address).ClearContents()
    for address,value in [('B3',water['mode']),('B4',water['gamma']),('B5',water['defaultProfile']),('B6',water['auto']),('B7','')]:ws.Range(address).Value2=value
    for key,r,c in [('profiles',12,1),('materials',12,6),('boundaries',216,1),('stagePlans',12,12),('coupledMaterials',12,22),('timeOptions',12,29),('drainSets',216,22),('timeCurves',420,22)]:rows('水条件',r,c,water.get(key))
    settings=dict(DEFORMATION_MODE=0,VIEW_DEFORMATION_REFERENCE=0,SRM_FIXED_FS=0,MESH_GEN_COMPARE=1,EXPORT_MODE='STAGE',EXPORT_LOAD='',FLOW_POLICY='INCONSISTENT',NATIVE_DLL='OFF',OUTPUT_STAGE_MODE='ALL')
    settings.update(d.get('settings',{}))
    for key,value in settings.items(): run('FEMWriteTextSetting' if isinstance(value,str) else 'FEMWriteNumericSetting',key,value)
    if d.get('ground'):
        run('FEMGroundInstall');ws_ground=w.Worksheets('地盤剛性')
        ws_ground.Range('B1').Value2=d['ground']['model'];rows('地盤剛性',4,1,d['ground']['materials'])
    if water['mode']!='NONE':ws.Range('B7').Value2=run('GWInputSignature')
    driver=w.VBProject.VBComponents.Add(1);driver.Name='DeformationQA';driver.CodeModule.AddFromString(DRIVER if any(c.Name=='FEMDeformation' for c in w.VBProject.VBComponents) else DRIVER.split('Public Function DeformationLoadFrame')[0].replace('FEMReferenceStage()','0'))
    return run


def read_csv(p):
    with p.open(encoding='cp932') as f:return list(csv.DictReader(f))


def solve(source,folder,d,verify_in_app=None):
    folder.mkdir(exist_ok=False);target=folder/'case.xlsm';shutil.copy2(source,target)
    for dll in source.parent.glob('*.dll'):shutil.copy2(dll,folder/dll.name)
    app=win32com.client.gencache.EnsureDispatch(win32com.client.DispatchEx('Excel.Application'))
    app.Visible=False;app.DisplayAlerts=False;app.EnableEvents=False;app.AutomationSecurity=1
    try:
        w=app.Workbooks.Open(str(target),UpdateLinks=0);run=configure(app,w,d)
        t=time.monotonic();state=list(run('DeformationRun'));elapsed=time.monotonic()-t
        print(d['name'],state[:5],flush=True)
        record=dict(case=d['name'],state=state,seconds=elapsed,excel_pid=win32process.GetWindowThreadProcessId(app.Hwnd)[1])
        if d.get('expected_error'):
            assert not state[0] and state[1]=='INPUT_ERROR' and d['expected_error'] in state[2],state
        else:
            assert state[0] and state[1]=='PASS',state
            data=w.Worksheets('結果節点').Range('A2:J'+str(w.Worksheets('結果節点').Cells(w.Worksheets('結果節点').Rows.Count,1).End(-4162).Row)).Value2
            latest=data[-1][0];record['nodes']=[list(row) for row in data if row[0]==latest]
            if state[4]:
                ws=w.Worksheets('施工変位');data=ws.Range('A2:J'+str(ws.Cells(ws.Rows.Count,1).End(-4162).Row)).Value2
                record['construction']=[list(row) for row in data if row[0]==latest]
                flags=ws.Range('A2:K'+str(ws.Cells(ws.Rows.Count,1).End(-4162).Row)).Value2
                record['active_connection']=[[int(row[2]),int(row[10])] for row in flags if row[0]==latest]
        if verify_in_app and state[0]:
            checked=verify_in_app(app,w,run,folder,record)
            if isinstance(checked,tuple):record['in_app'],w=checked
            else:record['in_app']=checked
        w.Save();w.Close(False)
    finally:
        for wb in list(app.Workbooks):wb.Close(False)
        app.Quit()
    (folder/'fixture.json').write_bytes(json.dumps(d,ensure_ascii=False,indent=2).encode())
    (folder/'record.json').write_bytes(json.dumps(record,ensure_ascii=False,indent=2).encode())
    return record


def main():
    p=argparse.ArgumentParser();p.add_argument('--book',type=Path,required=True);p.add_argument('--out',type=Path,required=True);a=p.parse_args()
    source=a.book.resolve();digest=hashlib.sha256(source.read_bytes()).hexdigest();out=a.out.resolve();out.mkdir(exist_ok=False)
    d=column();record=solve(source,out/'column',d)
    o=d['oracle'];modulus=o['young']*(1-o['poisson'])/((1+o['poisson'])*(1-2*o['poisson']))
    expected_total=-(o['gamma']*o['height']**2/2+o['q']*o['height'])/modulus
    expected_increment=-o['q']*o['height']/modulus
    top=[r for r in record['nodes'] if abs(r[3]-o['height'])<1e-10]
    construction=[r for r in record['construction'] if abs(r[4]-o['height'])<1e-10]
    assert max(abs(r[5]-expected_total) for r in top)<1e-9,(top,expected_total)
    assert max(abs(r[8]-expected_increment) for r in construction)<1e-9,(construction,expected_increment)
    assert record['state'][6:]==[30,0,1000],record['state']
    assert hashlib.sha256(source.read_bytes()).hexdigest()==digest
    (out/'report.json').write_bytes(json.dumps(dict(passed=True,records=[record],expected_total=expected_total,expected_increment=expected_increment,source_sha256=digest),ensure_ascii=False,indent=2).encode())
    print('PASS: reference preserves equilibrium and matches independent plane-strain column',flush=True)


if __name__=='__main__':main()
