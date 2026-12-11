"""Exercise the actual VBA general-LU budget gate and legacy-DLL fallback."""
from pathlib import Path
import argparse,hashlib,json,shutil
import numpy as np
import psutil,win32com.client,win32process
from scipy.sparse import csr_matrix

DRIVER='''
Public Function LUBPrepare() As String
 On Error GoTo Failed
 FEMUiAfterLayout
 LUBPrepare="PASS":Exit Function
Failed:
 LUBPrepare="ERROR|" & Err.Source & "|" & Err.Description
End Function
Public Function LUBRun(ByVal limitMB As Double,ByVal enabled As Long) As Variant
 On Error GoTo Failed
 Dim i As Long,p As Long,n As Long,ok As Boolean,n0 As Long,c0 As Long
 FEMWriteNumericSetting "NATIVE_SPARSE_LU",enabled
 FEMWriteNumericSetting "SOLVER_MEMORY_LIMIT_MB",limitMB
 FEMNativeSetMode "AUTO"
 n=16384:nDof=n:lastDof=n-1:BandWidth=128
 P6UseCSR=True:P6CSRReady=True:P6MixedUP=False:P6ConsolActive=False:FSActive=False
 ReDim P6CSRRowPtr(n):ReDim P6CSRColumnIndex(5*n-1):ReDim P6CSRValues(5*n-1)
 ReDim force(n-1):ReDim Disp(n-1)
 For i=0 To n-1
  P6CSRRowPtr(i)=p
  If i>=128 Then P6CSRColumnIndex(p)=i-128:P6CSRValues(p)=-1.2:p=p+1
  If i Mod 128>0 Then P6CSRColumnIndex(p)=i-1:P6CSRValues(p)=-0.95:p=p+1
  P6CSRColumnIndex(p)=i:P6CSRValues(p)=5#:p=p+1
  If i Mod 128<127 Then P6CSRColumnIndex(p)=i+1:P6CSRValues(p)=-1.15:p=p+1
  If i+128<n Then P6CSRColumnIndex(p)=i+128:P6CSRValues(p)=-0.8:p=p+1
  Disp(i)=54321#
 Next i
 P6CSRRowPtr(n)=p:P6CSRNNZ=p
 P6CSRStorageBytes=CDbl(p)*20#+CDbl(2*n+1)*4#
 For i=0 To n-1
  For p=P6CSRRowPtr(i) To P6CSRRowPtr(i+1)-1:force(i)=force(i)+P6CSRValues(p):Next p
 Next i
 n0=P3SuccessfulIncrementCount:c0=P6FactorizationCount
 ok=FEMSparseTryCSRLU()
 If n0<>P3SuccessfulIncrementCount Then Err.Raise 1914,,"Linear solve committed a material increment"
 LUBRun=Array("PASS",ok,P6FactorizationCount-c0,P6CSRStorageBytes):Exit Function
Failed:
 LUBRun=Array("ERROR",Err.Number,Err.Description)
End Function
Public Function LUBData(ByVal key As String) As Variant
 Select Case key
 Case "rows":LUBData=P6CSRRowPtr
 Case "columns":LUBData=P6CSRColumnIndex
 Case "values":LUBData=P6CSRValues
 Case "force":LUBData=force
 Case "result":LUBData=Disp
 End Select
End Function
'''

ap=argparse.ArgumentParser(description=__doc__);ap.add_argument('--book',type=Path,required=True);ap.add_argument('--out',type=Path,required=True);ap.add_argument('--legacy-sparse-dll',type=Path);a=ap.parse_args();a.out=a.out.resolve();a.out.mkdir(parents=True,exist_ok=False);book=a.book.resolve();sha=hashlib.sha256(book.read_bytes()).hexdigest();dest=a.out/'lu_budget.xlsm';shutil.copy2(book,dest)
for name in ['soilfem_native_x64.dll','soilfem_sparse_x64.dll']:shutil.copy2(a.legacy_sparse_dll if name=='soilfem_sparse_x64.dll' and a.legacy_sparse_dll else book.parent/name,a.out/name)
before={p.pid for p in psutil.process_iter(['name']) if (p.info['name'] or '').lower()=='excel.exe'};win32com.client.gencache.GetClassForCLSID=lambda _:None;app=win32com.client.DispatchEx('Excel.Application');_,pid=win32process.GetWindowThreadProcessId(app.Hwnd);assert pid not in before
(a.out/'excel_owner.json').write_text(json.dumps(dict(pid=pid,start=psutil.Process(pid).create_time(),preexisting_pids=list(before))))
app.Visible=False;app.DisplayAlerts=False;app.EnableEvents=False;app.AutomationSecurity=1;w=None;records=[]
try:
 w=app.Workbooks.Open(str(dest),UpdateLinks=0);w.VBProject.VBComponents('FEMSolver').CodeModule.AddFromString(DRIVER);w.VBProject.VBComponents('FEMSparse').CodeModule.AddFromString('Public Function LUBBudgetText() As String\n LUBBudgetText=FEMSparseLUBudgetText()\nEnd Function');macro="'"+w.Name+"'!"
 control=app.VBE.CommandBars.FindControl(1,578)
 if control.Enabled:control.Execute()
 assert not app.VBE.CommandBars.FindControl(1,578).Enabled
 assert app.Run(macro+'LUBPrepare')=='PASS'
 assert app.Run(macro+'LUBPrepare')=='PASS'
 matches=[]
 for page in ['メッシュ設定','解析設定','高速化設定','出力・表示','詳細設定']:
  ws=w.Worksheets(page)
  for row in range(8,int(ws.Cells(ws.Rows.Count,6).End(-4162).Row)+1):
   if str(ws.Cells(row,6).Value2).strip()=='SOLVER_MEMORY_LIMIT_MB':matches.append((page,row))
 assert len(matches)==1,matches
 ws=w.Worksheets(matches[0][0]);row=matches[0][1];text=str(ws.Cells(row,5).Value2)
 assert 'ソルバ作業領域の予算' in text and 'Excel本体' in text
 ws.Unprotect();cell=ws.Cells(row,3);cell.Formula='=32*2';assert app.Run(macro+'LUBPrepare')=='PASS'
 assert cell.Formula=='=32*2' and cell.Value2==64
 w.SaveCopyAs(str(a.out/'ui_scope.xlsm'))
 cases=[(7,1,False),(64,1,True),(64,0,False)] if not a.legacy_sparse_dll else [(64,1,False)]
 for limit,enabled,expected in cases:
  v=list(app.Run(macro+'LUBRun',float(limit),enabled));assert len(v)==4 and v[0]=='PASS' and bool(v[1])==expected,v
  data={k:np.asarray(app.Run(macro+'LUBData',k)) for k in ['rows','columns','values','force','result']};rp=data['rows'].astype(int);nnz=int(rp[-1]);A=csr_matrix((data['values'][:nnz],data['columns'][:nnz].astype(int),rp),shape=(16384,16384));x=data['result'];text=app.Run(macro+'LUBBudgetText') if enabled else 'NOT_CALLED';record=dict(limit_mb=limit,enabled=enabled,accepted=bool(v[1]),factor_calls=v[2],reserved_csr_bytes=v[3],budget_text=text)
  row_id=np.repeat(np.arange(16384),np.diff(rp));col=data['columns'][:nnz].astype(int);expected_data=np.where(col==row_id,5,np.where(col==row_id-128,-1.2,np.where(col==row_id-1,-.95,np.where(col==row_id+1,-1.15,-.8))));np.testing.assert_array_equal(A.data,expected_data)
  np.testing.assert_allclose(data['force'],A@np.ones(16384),rtol=0,atol=3e-15)
  if expected:
   residual=float(np.linalg.norm(data['force']-A@x)/np.linalg.norm(data['force']));assert v[2]==1 and residual<1e-10;np.testing.assert_allclose(x,1,atol=1e-12,rtol=0);record['independent_true_residual']=residual;assert 'factor_allocation_guard=ON' in text and 'process_rss_limit=False' in text
  else:
   assert v[2]==0 and np.all(x==54321)
   if a.legacy_sparse_dll:assert 'UNAVAILABLE' in text
   elif enabled:assert 'numeric_compute_called=0' in text
  records.append(record);print(record,flush=True)
finally:
 if w is not None:w.Close(False)
 app.Quit()
assert hashlib.sha256(book.read_bytes()).hexdigest()==sha
(a.out/'verification.json').write_text(json.dumps(dict(passed=True,source_unchanged=True,ui_scope_help=True,ui_migration_idempotent=True,ui_formula_preserved=True,sparse_dll_sha256=hashlib.sha256((a.out/'soilfem_sparse_x64.dll').read_bytes()).hexdigest(),records=records),indent=2))
