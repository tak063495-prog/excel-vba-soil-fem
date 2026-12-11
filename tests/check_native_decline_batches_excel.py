"""Count actual DLL element attempts and compare full native/VBA trial fields."""
from pathlib import Path
import argparse,hashlib,json,subprocess
import numpy as np
import psutil,win32com.client,win32process

PROBE='''
Public MDBLegacy As Boolean
Public Function MDBInitialize() As String
 SuppressUserMessages=True
 P0_RunAnalysis
 MDBInitialize=ResultStatus & "|" & AnalysisMessage
End Function
Public Function MDBTrial(ByVal mode As String,ByVal hybrid As Long,ByVal legacy As Boolean) As Variant
 On Error GoTo Failed
 Dim i As Long,k As Long,g As Long,j As Long,n As Long,t As Double,x As Double
 Dim b() As Double,f() As Double,v() As Double
 Call P3ZeroTrialKinematics
 P3TrialStateInitialized=True:P3IncoElasticCorrection=False
 MDBLegacy=legacy
 FEMWriteNumericSetting "NATIVE_MC_APEX_FALLBACK",hybrid
 FEMMatResetCounts
 ReDim b(lastDof):ReDim f(lastDof)
 For i=0 To lastDof Step 2
  x=XXX(i)
  Select Case mode
  Case "accept":TDisp(i)=-0.001*x
  Case "decline":TDisp(i)=0.001*x
  Case "alternating"
   x=x-2#*Int(x/2#)
   If x>1# Then x=2#-x
   TDisp(i)=0.001*x
  End Select
 Next i
 t=Timer
 If Not P3EvaluateTrialState(b,f) Then Err.Raise 1911,,AnalysisMessage
 t=Timer-t:If t<0# Then t=t+86400#
 ReDim v(NumberOfElement*4*79-1)
 For k=0 To NumberOfElement-1:For g=0 To 3
  For i=0 To 16:v(n)=Elem(k).Stmat(i,g):n=n+1:Next i
  For i=0 To 2:For j=0 To 15:v(n)=Elem(k).Spmat(i,j,g):n=n+1:Next j:Next i
  For i=0 To 2:For j=0 To 2:v(n)=Elem(k).Dpmat(i,j,g):n=n+1:Next j:Next i
  For i=0 To 3:v(n)=Elem(k).P2PlasticStrain(i,g):n=n+1:Next i
  v(n)=Elem(k).P2PlasticMultiplier(g):n=n+1
 Next g:Next k
 MDBTrial=Array(t,FEMMatStatusText(),FEMMatEvalAttemptedElements,FEMMatEvalElements,FEMMatDeclines,FEMMatSerialAfterDeclineCalls,f,v)
 Exit Function
Failed:
 MDBTrial=Array("ERROR",Err.Number,Err.Description)
End Function
'''

def fixture(count):
    points=[(0,0),(1,0),(1,1),(0,1),(.5,0),(1,.5),(.5,1),(0,.5)]
    nodes=[];elements=[];lookup={}
    for cell in range(count):
        ids=[]
        for x,y in points:
            key=(cell+x,y)
            if key not in lookup:
                lookup[key]=len(nodes)+1;nodes.append([lookup[key],*key,1,1,0,0,0,0])
            ids.append(lookup[key])
        elements.append([cell+1,*ids,1,'Q8'])
    return dict(name='decline_batches',nodes=nodes,elements=elements,
                materials=[[1,10000,.3,1,20,30,0,0,1,1,'SOIL',0,0,20]],
                stages=[[1,'LOAD','',1,1,'synthetic prescribed fields']],
                loads=[[1,n[0],'X','DISP',0,None,None,None,None,''] for n in nodes],
                water=dict(mode='HYDROSTATIC',gamma=10,defaultProfile='DRY',auto='OFF',
                           profiles=[['DRY',0,-1,''],['DRY',count,-1,'']],
                           materials=[[1,'EFFECTIVE',0,'DRY','']],boundaries=[]),
                settings=dict(MC_ZERO_PSI_C0_TENSION_APEX=1,NATIVE_MC_APEX_FALLBACK=1,
                              NATIVE_DRY_WATER=1,GW_PROFILE_OUTSIDE='DRY',
                              MC_APEX_CORRECTION=1,STATIC_INITIAL_STEPS=1,STATIC_MAX_STEP=1))

ap=argparse.ArgumentParser(description=__doc__);ap.add_argument('--book',type=Path,required=True);ap.add_argument('--out',type=Path,required=True);ap.add_argument('--sizes',type=int,nargs='+',default=[128,256,1024]);a=ap.parse_args();a.out=a.out.resolve();a.out.mkdir(parents=True,exist_ok=False);root=Path(__file__).resolve().parents[1];source_hash=hashlib.sha256(a.book.read_bytes()).hexdigest();reports=[]
win32com.client.gencache.GetClassForCLSID=lambda _:None
for size in a.sizes:
    path=a.out/f'{size}.json';path.write_text(json.dumps(fixture(size)),encoding='utf8');dest=a.out/str(size)
    with (a.out/f'{size}.log').open('w',encoding='utf8') as log:
        subprocess.run(['pwsh','-NoProfile','-File',str(root/'tests/run_groundwater_fixture.ps1'),'-Book',str(a.book.resolve()),'-Fixture',str(path),'-Out',str(dest),'-Flow','INCONSISTENT','-PrepareOnly'],cwd=root,stdout=log,stderr=subprocess.STDOUT,check=True)
    before={p.pid for p in psutil.process_iter(['name']) if (p.info['name'] or '').lower()=='excel.exe'};app=win32com.client.DispatchEx('Excel.Application');_,pid=win32process.GetWindowThreadProcessId(app.Hwnd);assert pid not in before
    (dest/'probe_owner.json').write_text(json.dumps(dict(pid=pid,start=psutil.Process(pid).create_time(),preexisting_pids=list(before))))
    app.Visible=False;app.DisplayAlerts=False;app.EnableEvents=False;app.AutomationSecurity=1;w=None
    try:
        w=app.Workbooks.Open(str(dest/'decline_batches.xlsm'),UpdateLinks=0);macro="'"+w.Name+"'!"
        # The sole legacy switch is in this isolated test copy. Both paths
        # use the same production material, force assembly, and DLL binary.
        cm=w.VBProject.VBComponents('FEMNativeMat').CodeModule;code=cm.Lines(1,cm.CountOfLines);needle='If mEvalDeclineCount >= 2 Then mEvalSerialAfterDecline = True';assert code.count(needle)==1;code=code.replace(needle,'If Not MDBLegacy And mEvalDeclineCount >= 2 Then mEvalSerialAfterDecline = True');cm.DeleteLines(1,cm.CountOfLines);cm.AddFromString(code)
        w.VBProject.VBComponents('FEMEngine').CodeModule.AddFromString(PROBE)
        control=app.VBE.CommandBars.FindControl(1,578)
        if control.Enabled:control.Execute()
        assert not app.VBE.CommandBars.FindControl(1,578).Enabled
        status=app.Run(macro+'MDBInitialize');assert status.startswith('PASS|'),status
        for sequence,kind in enumerate(['accept','alternating','decline','accept']):
            baseline=app.Run(macro+'MDBTrial',kind,0,False);cases={}
            for label,legacy in [('legacy',True),('bounded',False)]:
                v=app.Run(macro+'MDBTrial',kind,1,legacy)
                assert len(v)==8,v
                force_error=float(np.max(abs(np.asarray(v[6])-baseline[6])));field_error=float(np.max(abs(np.asarray(v[7])-baseline[7])))
                assert force_error<1e-8 and field_error<1e-8,(size,kind,label,force_error,field_error)
                cases[label]=dict(seconds=v[0],status=v[1],attempted=v[2],adopted=v[3],declines=v[4],serial_after_decline=v[5],maximum_force_error=force_error,maximum_full_field_error=field_error)
            assert cases['bounded']['attempted']<=size+510
            if kind=='accept':assert cases['bounded']['attempted']==size and cases['bounded']['serial_after_decline']==0
            else:
                assert cases['bounded']['serial_after_decline']>0
                assert cases['bounded']['attempted']<=cases['legacy']['attempted']
                if size>128:assert cases['bounded']['attempted']<cases['legacy']['attempted']
            case=kind if sequence<3 else 'accept_after_decline'
            reports.append(dict(elements=size,kind=case,baseline_seconds=baseline[0],cases=cases));(a.out/'progress.json').write_text(json.dumps(reports,indent=2));print(size,case,cases['legacy']['attempted'],cases['bounded']['attempted'],flush=True)
    finally:
        if w is not None:w.Close(False)
        app.Quit()
assert hashlib.sha256(a.book.read_bytes()).hexdigest()==source_hash
(a.out/'verification.json').write_text(json.dumps(dict(passed=True,source_unchanged=True,records=reports),indent=2))
