"""Exercise P6SolveResidualRecovery before the band-capacity guards."""
from pathlib import Path
import argparse,hashlib,json,shutil
import numpy as np
import psutil,win32com.client,win32process
from scipy.sparse import csr_matrix

DRIVER='''
Public Function LMRRun(ByVal nx As Long,ByVal ny As Long,ByVal limitMB As Double,ByVal enabled As Long) As Variant
 On Error GoTo Failed
 Dim i As Long,p As Long,n As Long,calls As Long,ok As Boolean,t As Double,bw As Long,n0 As Long
 SuppressUserMessages=True
 FEMWriteNumericSetting "NATIVE_SPARSE_LM",enabled
 FEMWriteNumericSetting "SOLVER_MEMORY_LIMIT_MB",limitMB
 FEMNativeSetMode "AUTO"
 NumberOfElement=2:ReDim Elem(1)
 n=nx*ny:nDof=n:lastDof=n-1:BandWidth=nx
 P6UseCSR=True:P6CSRReady=True:P6MixedUP=False:P6ConsolActive=False:FSActive=False
 P6IterativeTolerance=0.000000001:P6SolverMemoryLimitBytes=limitMB*1048576#
 ReDim P6CSRRowPtr(n):ReDim P6CSRColumnIndex(5*n-1):ReDim P6CSROriginalValues(5*n-1)
 ReDim NodeCond(n-1):ReDim force(n-1):ReDim Disp(n-1)
 For i=0 To n-1
  P6CSRRowPtr(i)=p
  If i>=nx Then P6CSRColumnIndex(p)=i-nx:P6CSROriginalValues(p)=-0.7:p=p+1
  If i Mod nx>0 Then P6CSRColumnIndex(p)=i-1:P6CSROriginalValues(p)=-0.9:p=p+1
  P6CSRColumnIndex(p)=i:P6CSROriginalValues(p)=5#:p=p+1
  If i Mod nx<nx-1 Then P6CSRColumnIndex(p)=i+1:P6CSROriginalValues(p)=-1.1:p=p+1
  If i+nx<n Then P6CSRColumnIndex(p)=i+nx:P6CSROriginalValues(p)=-1.3:p=p+1
  force(i)=1#+CDbl(i Mod 19)/19#:Disp(i)=54321#
 Next i
 P6CSRRowPtr(n)=p:P6CSRNNZ=p
 P6CSRStorageBytes=CDbl(p)*20#+CDbl(2*n+1)*4#+2048#
 calls=FEMSparseLMCalls:n0=P3SuccessfulIncrementCount:t=Timer
 ok=P6SolveResidualRecovery(0.00000001,False)
 If n0<>P3SuccessfulIncrementCount Then Err.Raise 1912,,"Linear recovery committed a material increment"
 bw=2*nx:If bw>lastDof Then bw=lastDof
 LMRRun=Array("PASS",ok,FEMSparseLMCalls-calls,P6ElapsedMs(t)/1000#,P6CSRStorageBytes+CDbl(n)*(CDbl(bw+1)*8#+32#),P6CSRStorageBytes):Exit Function
Failed:
 LMRRun=Array("ERROR",Err.Number,Err.Description)
End Function
Public Function LMRData(ByVal key As String) As Variant
 Select Case key
 Case "rows":LMRData=P6CSRRowPtr
 Case "columns":LMRData=P6CSRColumnIndex
 Case "values":LMRData=P6CSROriginalValues
 Case "force":LMRData=force
 Case "result":LMRData=Disp
 End Select
End Function
'''

ap=argparse.ArgumentParser(description=__doc__);ap.add_argument('--book',type=Path,required=True);ap.add_argument('--out',type=Path,required=True);ap.add_argument('--legacy-sparse-dll',type=Path);a=ap.parse_args();a.out=a.out.resolve();a.out.mkdir(parents=True,exist_ok=False);book=a.book.resolve();digest=hashlib.sha256(book.read_bytes()).hexdigest();dest=a.out/'routing.xlsm';shutil.copy2(book,dest)
for name in ['soilfem_native_x64.dll','soilfem_sparse_x64.dll']:shutil.copy2(a.legacy_sparse_dll if name=='soilfem_sparse_x64.dll' and a.legacy_sparse_dll else book.parent/name,a.out/name)
before={p.pid for p in psutil.process_iter(['name']) if (p.info['name'] or '').lower()=='excel.exe'};win32com.client.gencache.GetClassForCLSID=lambda _:None;app=win32com.client.DispatchEx('Excel.Application');_,pid=win32process.GetWindowThreadProcessId(app.Hwnd);assert pid not in before
(a.out/'excel_owner.json').write_text(json.dumps(dict(pid=pid,start=psutil.Process(pid).create_time(),preexisting_pids=list(before))))
app.Visible=False;app.DisplayAlerts=False;app.EnableEvents=False;app.AutomationSecurity=1;w=None;records=[];solutions={}
try:
 w=app.Workbooks.Open(str(dest),UpdateLinks=0);w.VBProject.VBComponents('FEMSolver').CodeModule.AddFromString(DRIVER);macro="'"+w.Name+"'!"
 control=app.VBE.CommandBars.FindControl(1,578)
 if control.Enabled:control.Execute()
 assert not app.VBE.CommandBars.FindControl(1,578).Enabled
 cases=[('band_over_budget',256,64,64,1,True),('both_fit',256,64,128,1,True),('sparse_over_budget',256,64,1,1,False),('off_band_over_budget',256,64,64,0,False),('off_both_fit',256,64,128,0,True),('packed_index_overflow',32768,2,256,1,True)]
 if a.legacy_sparse_dll:cases=[('missing_export_over_budget',256,64,64,1,False),('missing_export_band_fallback',128,128,64,1,True)]
 for name,nx,ny,limit,enabled,success in cases:
  v=list(app.Run(macro+'LMRRun',nx,ny,float(limit),enabled));assert len(v)==6 and v[0]=='PASS',v
  assert bool(v[1])==success,(name,v)
  nn=nx*ny;arr={k:np.asarray(app.Run(macro+'LMRData',k)) for k in ['rows','columns','values','force','result']};rp=arr['rows'].astype(int);nnz=int(rp[-1]);A=csr_matrix((arr['values'][:nnz],arr['columns'][:nnz].astype(int),rp),shape=(nn,nn));x=arr['result'];record=dict(case=name,accepted=bool(v[1]),sparse_calls=v[2],seconds=v[3],band_total_bytes=v[4],reserved_csr_bytes=v[5],limit_mb=limit)
  row_id=np.repeat(np.arange(nn),np.diff(rp));col=arr['columns'][:nnz].astype(int)
  expected=np.where(col==row_id,5.,np.where(col==row_id-nx,-.7,np.where(col==row_id-1,-.9,np.where(col==row_id+1,-1.1,-1.3))))
  np.testing.assert_array_equal(A.data,expected)
  np.testing.assert_allclose(arr['force'],1+(np.arange(nn)%19)/19,rtol=0,atol=3e-16)
  if success:
   scale=np.sqrt(np.asarray(A.power(2).sum(axis=0)).ravel());B=A.multiply(1/scale).tocsr();y=scale*x;rhs=B.T@arr['force'];relative=float(np.linalg.norm(rhs-B.T@(B@y)-1e-8*y)/np.linalg.norm(rhs));assert relative<1e-9,(name,relative);record['independent_normal_residual']=relative;solutions[name]=x.copy()
   assert v[2]==int(enabled and not a.legacy_sparse_dll),(name,v)
  else:assert v[2]==0 and np.all(x==54321),(name,v)
  records.append(record);(a.out/'progress.json').write_text(json.dumps(records,indent=2));print(name,v[1:4],flush=True)
 if not a.legacy_sparse_dll:
  np.testing.assert_allclose(solutions['band_over_budget'],solutions['both_fit'],rtol=1e-10,atol=1e-10)
  np.testing.assert_allclose(solutions['band_over_budget'],solutions['off_both_fit'],rtol=1e-8,atol=1e-8)
finally:
 if w is not None:w.Close(False)
 app.Quit()
assert hashlib.sha256(book.read_bytes()).hexdigest()==digest
(a.out/'verification.json').write_text(json.dumps(dict(passed=True,source_unchanged=True,records=records),indent=2))
