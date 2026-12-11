"""Compare VBA/native trial forces, tangents and histories at one saved frame.

The workbook and checkpoint must belong to the same input model. Trial
perturbations are never committed, including perturbations on fixed DOFs.
"""
from pathlib import Path
import argparse,json,shutil,hashlib
import win32com.client,win32process,psutil
parser=argparse.ArgumentParser(description=__doc__)
parser.add_argument('--book',type=Path,required=True);parser.add_argument('--checkpoint',type=Path,required=True);parser.add_argument('--out',type=Path,required=True)
args=parser.parse_args();book=args.book.resolve();checkpoint=args.checkpoint.resolve();out=args.out.resolve();out.mkdir(parents=True,exist_ok=False);target=out/'same_state.xlsm';original=hashlib.sha256(book.read_bytes()).hexdigest();shutil.copy2(book,target)
for dll in ['soilfem_native_x64.dll','soilfem_sparse_x64.dll']:shutil.copy2(book.parent/dll,out/dll)
DRIVER='''
Public Function HybridCapStateAudit(ByVal folder As String, ByVal magnitude As Double) As Variant
 On Error GoTo Failed
 Dim base() As Double,fa() As Double,fb() As Double,st() As Double,tan() As Double,pl() As Double,comm As Variant
 Dim e As Long,g As Long,i As Long,j As Long,ix As Long,iy As Long,iz As Long,n0 As Long
 Dim ferr As Double,serr As Double,terr As Double,perr As Double,cerr As Double,t0 As Double,ta As Double,tb As Double
 SuppressUserMessages=True:P3LoadTimeFrame folder
 FEMWriteNumericSetting "NATIVE_MC_APEX_FALLBACK",1#
 base=P3CommittedDisp:comm=P3CommittedPlasticStrain:n0=P3SuccessfulIncrementCount
 ReDim fa(lastDof):ReDim fb(lastDof):ReDim st(NumberOfElement*68-1):ReDim tan(NumberOfElement*228-1):ReDim pl(NumberOfElement*20-1)
 For i=0 To lastDof:TDisp(i)=base(i)+magnitude*Sin(CDbl(i)+1#):UDisp(i)=TDisp(i):Next i
 FEMWriteNumericSetting "NATIVE_DRY_WATER",0#:P3RestoreCommittedMaterialState False
 t0=Timer:If Not P3EvaluateTrialState(base,fa) Then Err.Raise 1001,,"VBA trial failed"
 ta=Timer-t0:ix=0:iy=0:iz=0
 For e=0 To NumberOfElement-1:For g=0 To 3
  For i=0 To 16:st(ix)=Elem(e).Stmat(i,g):ix=ix+1:Next i
  For j=0 To 2:For i=0 To 2:tan(iy)=Elem(e).Dpmat(i,j,g):iy=iy+1:Next i:Next j
  For j=0 To 15:For i=0 To 2:tan(iy)=Elem(e).Spmat(i,j,g):iy=iy+1:Next i:Next j
  For i=0 To 3:pl(iz)=Elem(e).P2PlasticStrain(i,g):iz=iz+1:Next i
  pl(iz)=Elem(e).P2PlasticMultiplier(g):iz=iz+1
 Next g:Next e
 FEMWriteNumericSetting "NATIVE_DRY_WATER",1#:P3RestoreCommittedMaterialState False:FEMMatResetCounts
 t0=Timer:If Not P3EvaluateTrialState(base,fb) Then Err.Raise 1002,,"Hybrid trial failed"
 tb=Timer-t0:ix=0:iy=0:iz=0
 For e=0 To NumberOfElement-1:For g=0 To 3
  For i=0 To 16
   If i<>6 And i<>9 Then If Abs(st(ix)-Elem(e).Stmat(i,g))>serr Then serr=Abs(st(ix)-Elem(e).Stmat(i,g))
   ix=ix+1
  Next i
  For j=0 To 2:For i=0 To 2
   If Abs(tan(iy)-Elem(e).Dpmat(i,j,g))>terr Then terr=Abs(tan(iy)-Elem(e).Dpmat(i,j,g))
   iy=iy+1
  Next i:Next j
  For j=0 To 15:For i=0 To 2
   If Abs(tan(iy)-Elem(e).Spmat(i,j,g))>terr Then terr=Abs(tan(iy)-Elem(e).Spmat(i,j,g))
   iy=iy+1
  Next i:Next j
  For i=0 To 3
   If Abs(pl(iz)-Elem(e).P2PlasticStrain(i,g))>perr Then perr=Abs(pl(iz)-Elem(e).P2PlasticStrain(i,g))
   If Abs(comm(i,g,e)-P3CommittedPlasticStrain(i,g,e))>cerr Then cerr=Abs(comm(i,g,e)-P3CommittedPlasticStrain(i,g,e))
   iz=iz+1
  Next i
  If Abs(pl(iz)-Elem(e).P2PlasticMultiplier(g))>perr Then perr=Abs(pl(iz)-Elem(e).P2PlasticMultiplier(g))
  iz=iz+1
 Next g:Next e
 For i=0 To lastDof
  If Abs(fa(i)-fb(i))>ferr Then ferr=Abs(fa(i)-fb(i))
  If Abs(base(i)-P3CommittedDisp(i))>cerr Then cerr=Abs(base(i)-P3CommittedDisp(i))
 Next i
 If n0<>P3SuccessfulIncrementCount Then Err.Raise 1003,,"Trial committed an increment"
 HybridCapStateAudit=Array("PASS",ferr,serr,terr,perr,cerr,FEMMatDryWaterElements,FEMMatDeclineReason(5),ta,tb):Exit Function
Failed:
 HybridCapStateAudit=Array("ERROR|" & Err.Description):Err.Clear
End Function
'''
win32com.client.gencache.GetClassForCLSID=lambda _:None;before={x.pid for x in psutil.process_iter(['name']) if (x.info['name'] or '').lower()=='excel.exe'};app=win32com.client.DispatchEx('Excel.Application');_,pid=win32process.GetWindowThreadProcessId(app.Hwnd);assert pid not in before;app.Visible=False;app.DisplayAlerts=False;app.EnableEvents=False;app.AutomationSecurity=1;w=None
(out/'excel_owner.json').write_text(json.dumps(dict(pid=pid,owned=True,preexisting_pids=sorted(before))),encoding='utf8')
try:
    w=app.Workbooks.Open(str(target),UpdateLinks=0);w.VBProject.VBComponents('FEMEngine').CodeModule.AddFromString(DRIVER)
    compiler=app.VBE.CommandBars.FindControl(1,578)
    if compiler.Enabled:compiler.Execute()
    assert not app.VBE.CommandBars.FindControl(1,578).Enabled
    records=[]
    for amplitude in [0.,1e-12,1e-10,1e-7]:
        value=list(app.Run("'"+w.Name+"'!HybridCapStateAudit",str(checkpoint),amplitude));assert value[0]=='PASS' and len(value)==10,value
        record=dict(zip(['status','max_force_difference','max_stress_difference','max_tangent_difference','max_trial_plastic_difference','committed_state_change','native_dry_elements','vertex_declines','vba_seconds','hybrid_seconds'],value));record['amplitude']=amplitude;records.append(record);print(json.dumps(record),flush=True)
        assert value[1]<1e-8 and value[2]<1e-8 and value[3]<1e-6 and value[4]<1e-10 and value[5]==0 and value[6]>0,value
        if amplitude==1e-7:assert value[7]>0,value
finally:
    if w is not None:w.Close(False)
    app.Quit()
assert hashlib.sha256(book.read_bytes()).hexdigest()==original
(out/'result.json').write_text(json.dumps(dict(passed=True,book_sha256=original,records=records),indent=2),encoding='utf8')
