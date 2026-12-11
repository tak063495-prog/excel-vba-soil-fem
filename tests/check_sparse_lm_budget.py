"""Isolated native LDLT budget probes, including the 160x160 issue #137 grid."""
from pathlib import Path
import argparse,ctypes,hashlib,json,os,subprocess,sys
import numpy as np
import psutil
from scipy.sparse import csr_matrix

def matrix():
 n=160*160;columns=[];values=[];rows=[0]
 for i in range(n):
  entries={i:5.}
  if i>=160:entries[i-160]=-.7
  if i%160:entries[i-1]=-.9
  if i%160<159:entries[i+1]=-1.1
  if i+160<n:entries[i+160]=-1.3
  for j,v in sorted(entries.items()):columns.append(j);values.append(v)
  rows.append(len(values))
 return csr_matrix((np.array(values),np.array(columns,np.int32),np.array(rows,np.int32)),shape=(n,n))

def worker(a):
 A=matrix();n=A.shape[0];force=1+np.arange(n)%19/19;locked=np.zeros(n,np.int32);out=np.full(n,54321.);metrics=np.zeros(8);diag=np.zeros(8);reserved=20*A.nnz+4*(2*n+1)+2048;limit=a.limit*1048576-reserved;dll=ctypes.CDLL(str(a.dll.resolve()));f=dll.sfslu_regularized_csr
 ip=ctypes.POINTER(ctypes.c_int);dp=ctypes.POINTER(ctypes.c_double);f.argtypes=[ctypes.c_int,ctypes.c_int,ip,ip,dp,ip,dp,ctypes.c_double,ctypes.c_double,ctypes.c_double,dp,dp];f.restype=ctypes.c_int
 process=psutil.Process();before=process.memory_info();rc=f(n,A.nnz,A.indptr.ctypes.data_as(ip),A.indices.ctypes.data_as(ip),A.data.ctypes.data_as(dp),locked.ctypes.data_as(ip),force.ctypes.data_as(dp),1e-8,1e-9,limit,out.ctypes.data_as(dp),metrics.ctypes.data_as(dp));after=process.memory_info();guard=hasattr(dll,'sfslm_budget_diagnostics')
 if guard:
  get=dll.sfslm_budget_diagnostics;get.argtypes=[dp];get.restype=ctypes.c_int;assert get(diag.ctypes.data_as(dp))==0
 record=dict(limit_mb=a.limit,n=n,nnz=A.nnz,reserved_csr_bytes=reserved,dll_budget_bytes=limit,rc=rc,metrics=metrics.tolist(),allocation_guard=guard,budget_diagnostics=diag.tolist() if guard else None,output_unchanged=bool(np.all(out==54321)),peak_rss_increase=max(0,getattr(after,'peak_wset',after.rss)-getattr(before,'peak_wset',before.rss)),dll_sha256=hashlib.sha256(a.dll.read_bytes()).hexdigest(),matrix_sha256=hashlib.sha256(A.indptr.tobytes()+A.indices.tobytes()+A.data.tobytes()+force.tobytes()).hexdigest())
 if rc==0:
  scale=np.sqrt(np.asarray(A.power(2).sum(axis=0)).ravel());B=A.multiply(1/scale).tocsr();rhs=B.T@force;y=scale*out;res=rhs-B.T@(B@y)-1e-8*y;record['independent_normal_residual']=float(np.linalg.norm(res)/np.linalg.norm(rhs));assert record['independent_normal_residual']<1e-9;np.save(a.output.with_suffix('.npy'),out)
 else:assert record['output_unchanged'],record
 a.output.write_text(json.dumps(record,indent=2));print(json.dumps(record),flush=True)

def main():
 ap=argparse.ArgumentParser(description=__doc__);ap.add_argument('--dll',type=Path,required=True);ap.add_argument('--legacy-dll',type=Path);ap.add_argument('--out',type=Path);ap.add_argument('--worker',action='store_true');ap.add_argument('--limit',type=float);ap.add_argument('--output',type=Path);a=ap.parse_args()
 if a.worker:worker(a);return
 a.out=a.out.resolve();a.out.mkdir(parents=True,exist_ok=False);records=[];paths={};env=dict(os.environ,PYTHONUTF8='1',OPENBLAS_NUM_THREADS='1',OMP_NUM_THREADS='1')
 for label,dll in [('current',a.dll)]+([('legacy',a.legacy_dll)] if a.legacy_dll else []):
  for limit in [25,28,64,80]:
   name=f'{label}_{limit}';path=a.out/(name+'.json');p=subprocess.run([sys.executable,'-B',__file__,'--worker','--dll',str(dll.resolve()),'--limit',str(limit),'--output',str(path)],env=env,capture_output=True,text=True,encoding='utf8');assert p.returncode==0,(p.stdout,p.stderr);r=json.loads(path.read_text());r['version']=label;records.append(r);paths[name]=path
   if label=='current':
    assert r['allocation_guard'];v=r['budget_diagnostics'];assert v[2]<=r['dll_budget_bytes']
    if limit<80:assert r['rc']==7 and v[5]==0 and r['metrics'][1]==0,r
    else:assert r['rc']==0 and v[4]==v[5]==v[7]==1,r
   elif limit==28:assert r['rc']==7 and r['metrics'][1]==1,r
   print(name,r['rc'],r['budget_diagnostics'],flush=True)
 difference=None
 if a.legacy_dll:
  x=np.load(paths['current_80'].with_suffix('.npy'));y=np.load(paths['legacy_80'].with_suffix('.npy'));difference=float(np.max(abs(x-y)));np.testing.assert_allclose(x,y,rtol=1e-12,atol=1e-12)
 (a.out/'verification.json').write_text(json.dumps(dict(passed=True,maximum_solution_difference=difference,records=records),indent=2))

if __name__=='__main__':main()
