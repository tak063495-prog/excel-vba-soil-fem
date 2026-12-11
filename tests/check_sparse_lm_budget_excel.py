"""Exercise LDLT rejection and actual P6SolveResidualRecovery band fallback."""
from pathlib import Path
import argparse,ast,hashlib,json,shutil
import numpy as np
import psutil,win32com.client,win32process
from scipy.sparse import csr_matrix

source=Path(__file__).with_name('check_sparse_lm_routing_excel.py')
tree=ast.parse(source.read_text(encoding='utf8'));DRIVER=next(ast.literal_eval(n.value) for n in tree.body if isinstance(n,ast.Assign) and any(isinstance(t,ast.Name) and t.id=='DRIVER' for t in n.targets))
ap=argparse.ArgumentParser(description=__doc__);ap.add_argument('--book',type=Path,required=True);ap.add_argument('--out',type=Path,required=True);ap.add_argument('--legacy-sparse-dll',type=Path);a=ap.parse_args();a.out=a.out.resolve();a.out.mkdir(parents=True,exist_ok=False);book=a.book.resolve();digest=hashlib.sha256(book.read_bytes()).hexdigest();dest=a.out/'lm_budget.xlsm';shutil.copy2(book,dest)
for dll in ['soilfem_native_x64.dll','soilfem_sparse_x64.dll']:shutil.copy2(a.legacy_sparse_dll if dll=='soilfem_sparse_x64.dll' and a.legacy_sparse_dll else book.parent/dll,a.out/dll)
before={p.pid for p in psutil.process_iter(['name']) if (p.info['name'] or '').lower()=='excel.exe'};win32com.client.gencache.GetClassForCLSID=lambda _:None;app=win32com.client.DispatchEx('Excel.Application');_,pid=win32process.GetWindowThreadProcessId(app.Hwnd);assert pid not in before
(a.out/'excel_owner.json').write_text(json.dumps(dict(pid=pid,start=psutil.Process(pid).create_time(),preexisting_pids=list(before))));app.Visible=False;app.DisplayAlerts=False;app.EnableEvents=False;app.AutomationSecurity=1;w=None;records=[];solutions={}
try:
 w=app.Workbooks.Open(str(dest),UpdateLinks=0);w.VBProject.VBComponents('FEMSolver').CodeModule.AddFromString(DRIVER);w.VBProject.VBComponents('FEMSparse').CodeModule.AddFromString('Public Function LMBBudgetText() As String\n LMBBudgetText=FEMSparseLMBudgetText()\nEnd Function');macro="'"+w.Name+"'!";control=app.VBE.CommandBars.FindControl(1,578)
 if control.Enabled:control.Execute()
 assert not app.VBE.CommandBars.FindControl(1,578).Enabled
 cases=[(25,1,False),(28,1,False),(64,1,False),(80,1,True),(128,0,True)] if not a.legacy_sparse_dll else [(28,1,False),(128,1,True)]
 for limit,enabled,expected in cases:
  v=list(app.Run(macro+'LMRRun',160,160,float(limit),enabled));assert len(v)==6 and v[0]=='PASS' and bool(v[1])==expected,v
  arr={k:np.asarray(app.Run(macro+'LMRData',k)) for k in ['rows','columns','values','force','result']};rp=arr['rows'].astype(int);nnz=int(rp[-1]);A=csr_matrix((arr['values'][:nnz],arr['columns'][:nnz].astype(int),rp),shape=(25600,25600));x=arr['result'];text=app.Run(macro+'LMBBudgetText') if enabled else 'NOT_CALLED';record=dict(limit_mb=limit,enabled=enabled,accepted=bool(v[1]),sparse_calls=v[2],seconds=v[3],band_total_bytes=v[4],reserved_csr_bytes=v[5],budget_text=text)
  rows=np.repeat(np.arange(25600),np.diff(rp));cols=arr['columns'][:nnz].astype(int);expected_data=np.where(cols==rows,5.,np.where(cols==rows-160,-.7,np.where(cols==rows-1,-.9,np.where(cols==rows+1,-1.1,-1.3))));np.testing.assert_array_equal(A.data,expected_data);np.testing.assert_allclose(arr['force'],1+(np.arange(25600)%19)/19,rtol=0,atol=3e-16)
  if expected:
   scale=np.sqrt(np.asarray(A.power(2).sum(axis=0)).ravel());B=A.multiply(1/scale).tocsr();y=scale*x;rhs=B.T@arr['force'];relative=float(np.linalg.norm(rhs-B.T@(B@y)-1e-8*y)/np.linalg.norm(rhs));assert relative<1e-9;record['independent_normal_residual']=relative;solutions[limit]=x.copy();np.save(a.out/f'solution_{limit}.npy',x)
   assert v[2]==int(enabled and not a.legacy_sparse_dll),v
  else:assert v[2]==0 and np.all(x==54321),v
  if enabled:
   if a.legacy_sparse_dll:assert 'UNAVAILABLE' in text
   else:
    assert 'factor_allocation_guard=ON' in text and 'process_rss_limit=False' in text
    if not expected:assert 'numeric_factor_called=0' in text
  records.append(record);(a.out/'progress.json').write_text(json.dumps(records,indent=2));print(record,flush=True)
 difference=None
 if not a.legacy_sparse_dll:difference=float(np.max(abs(solutions[80]-solutions[128])));np.testing.assert_allclose(solutions[80],solutions[128],rtol=1e-8,atol=1e-8)
finally:
 if w is not None:w.Close(False)
 app.Quit()
assert hashlib.sha256(book.read_bytes()).hexdigest()==digest
(a.out/'verification.json').write_text(json.dumps(dict(passed=True,source_unchanged=True,sparse_band_maximum_difference=difference,records=records),indent=2))
