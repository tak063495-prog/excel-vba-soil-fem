"""Run each native SparseLU budget probe in an isolated Windows process."""
from pathlib import Path
import argparse,ctypes,hashlib,json,os,subprocess,sys
import numpy as np
import psutil
from scipy.sparse import csr_matrix

def matrix(kind):
    columns=[];values=[];rows=[0]
    if kind=='grid':
        n=128*128
        for i in range(n):
            entries={i:5.}
            if i>=128:entries[i-128]=-1.2
            if i%128:entries[i-1]=-.95
            if i%128<127:entries[i+1]=-1.15
            if i+128<n:entries[i+128]=-.8
            for j,v in sorted(entries.items()):columns.append(j);values.append(v)
            rows.append(len(values))
    else:
        n=1024;rng=np.random.default_rng(113)
        for i in range(n):
            chosen=rng.choice(n-1,7,replace=False);chosen+=chosen>=i;entries={i:10.}
            entries.update(zip(chosen,rng.uniform(-1.,-.1,7)))
            for j,v in sorted(entries.items()):columns.append(int(j));values.append(v)
            rows.append(len(values))
    return csr_matrix((np.array(values),np.array(columns,dtype=np.int32),np.array(rows,dtype=np.int32)),shape=(n,n))

def worker(a):
    A=matrix(a.matrix);n=A.shape[0];rhs=np.asarray(A.sum(axis=1)).ravel();out=np.full(n,54321.);metrics=np.zeros(8);diag=np.zeros(8);dll=ctypes.CDLL(str(a.dll.resolve()));fn=dll.sfslu_solve_csr;ip=ctypes.POINTER(ctypes.c_int);dp=ctypes.POINTER(ctypes.c_double)
    fn.argtypes=[ctypes.c_int,ctypes.c_int,ip,ip,dp,dp,ctypes.c_double,ctypes.c_double,dp,dp];fn.restype=ctypes.c_int
    process=psutil.Process();before=process.memory_info();rc=fn(n,A.nnz,A.indptr.ctypes.data_as(ip),A.indices.ctypes.data_as(ip),A.data.ctypes.data_as(dp),rhs.ctypes.data_as(dp),1e-10,a.limit*1048576.,out.ctypes.data_as(dp),metrics.ctypes.data_as(dp));after=process.memory_info()
    guarded=hasattr(dll,'sfslu_budget_diagnostics')
    if guarded:
        get=dll.sfslu_budget_diagnostics;get.argtypes=[dp];get.restype=ctypes.c_int;assert get(diag.ctypes.data_as(dp))==0
    record=dict(matrix=a.matrix,limit_mb=a.limit,rc=rc,dofs=n,nnz=A.nnz,dll_sha256=hashlib.sha256(a.dll.read_bytes()).hexdigest(),matrix_sha256=hashlib.sha256(A.indptr.tobytes()+A.indices.tobytes()+A.data.tobytes()+rhs.tobytes()).hexdigest(),metrics=metrics.tolist(),allocation_guard=guarded,budget_diagnostics=diag.tolist() if guarded else None,output_unchanged=bool(np.all(out==54321)),rss_before=before.rss,rss_after=after.rss,peak_rss_increase=max(0,getattr(after,'peak_wset',after.rss)-getattr(before,'peak_wset',before.rss)))
    if rc==0:
        record['independent_true_residual']=float(np.linalg.norm(rhs-A@out)/np.linalg.norm(rhs));record['maximum_solution_error']=float(np.max(abs(out-1)));assert record['independent_true_residual']<1e-10 and record['maximum_solution_error']<1e-10
        np.save(a.output.with_suffix('.npy'),out)
    else:assert record['output_unchanged'],record
    a.output.write_text(json.dumps(record,indent=2));print(json.dumps(record),flush=True)

def main():
    ap=argparse.ArgumentParser(description=__doc__);ap.add_argument('--dll',type=Path,required=True);ap.add_argument('--legacy-dll',type=Path);ap.add_argument('--out',type=Path);ap.add_argument('--worker',action='store_true');ap.add_argument('--matrix',choices=['grid','growth']);ap.add_argument('--limit',type=float);ap.add_argument('--output',type=Path);a=ap.parse_args()
    if a.worker:worker(a);return
    assert a.out is not None;a.out=a.out.resolve();a.out.mkdir(parents=True,exist_ok=False);records=[];paths={};env=dict(os.environ,PYTHONUTF8='1',OPENBLAS_NUM_THREADS='1',OMP_NUM_THREADS='1')
    cases=[('current',a.dll,'grid',5),('current',a.dll,'grid',7),('current',a.dll,'grid',64),('current',a.dll,'growth',7),('current',a.dll,'growth',64)]
    if a.legacy_dll:cases += [('legacy',a.legacy_dll,'grid',7),('legacy',a.legacy_dll,'grid',64),('legacy',a.legacy_dll,'growth',7),('legacy',a.legacy_dll,'growth',64)]
    for label,dll,kind,limit in cases:
        name=f'{label}_{kind}_{limit}';path=a.out/(name+'.json');run=subprocess.run([sys.executable,'-B',__file__,'--worker','--dll',str(dll.resolve()),'--matrix',kind,'--limit',str(limit),'--output',str(path)],env=env,capture_output=True,text=True,encoding='utf8');assert run.returncode==0,(name,run.stdout,run.stderr);record=json.loads(path.read_text());record['version']=label;records.append(record);paths[name]=path
        if label=='current':
            assert record['allocation_guard'];d=record['budget_diagnostics'];assert d[2]<=limit*1048576,record
            if kind=='grid' and limit<64:assert record['rc']==7 and d[4]==0 and d[5]==0 and record['metrics'][2]==0,record
            elif kind=='growth' and limit==7:assert record['rc']==7 and d[4]==1 and d[5]==1 and d[6]>4 and d[3]>limit*1048576 and d[7]==0,record
            else:assert record['rc']==0 and d[7]==1 and d[2]<=limit*1048576,record
        elif kind=='grid' and limit==7:assert record['rc']==7 and record['metrics'][2]>0,record
        print(name,record['rc'],record['budget_diagnostics'],flush=True)
    differences={}
    if a.legacy_dll:
        for kind in ['grid','growth']:
            old=np.load(paths[f'legacy_{kind}_64'].with_suffix('.npy'));new=np.load(paths[f'current_{kind}_64'].with_suffix('.npy'));np.testing.assert_allclose(new,old,rtol=1e-13,atol=1e-13);differences[kind]=float(np.max(abs(new-old)))
    (a.out/'verification.json').write_text(json.dumps(dict(passed=True,maximum_solution_differences=differences,records=records),indent=2))

if __name__=='__main__':main()
