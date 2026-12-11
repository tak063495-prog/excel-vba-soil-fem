"""Audit native general sparse LU against independent NumPy solutions."""
import argparse
import ctypes as ct
import json
from pathlib import Path
import numpy as np
from scipy.sparse import csr_matrix


def main():
    p=argparse.ArgumentParser(description=__doc__);p.add_argument('--dll',type=Path,required=True);p.add_argument('--out',type=Path,required=True)
    a=p.parse_args();a.out.mkdir(parents=True,exist_ok=False)
    dll=ct.CDLL(str(a.dll.resolve()));f=dll.sfslu_solve_csr
    f.argtypes=[ct.c_int,ct.c_int,*([ct.c_void_p]*4),ct.c_double,ct.c_double,ct.c_void_p,ct.c_void_p];f.restype=ct.c_int
    def solve(matrix,rhs,limit=512*1024**2,alias=False):
        matrix=csr_matrix(matrix);rows=matrix.indptr.astype(np.int32);columns=matrix.indices.astype(np.int32);values=matrix.data.astype(float)
        rhs=np.array(rhs,float);output=rhs if alias else np.full(len(rhs),12345.);before=output.copy();metrics=np.zeros(8)
        code=f(len(rhs),len(values),rows.ctypes.data,columns.ctypes.data,values.ctypes.data,rhs.ctypes.data,1e-11,limit,output.ctypes.data,metrics.ctypes.data)
        return code,output,metrics,before
    checks=[];rng=np.random.default_rng(60211)
    for n in [2,7,31,83]:
        for trial in range(4):
            A=rng.normal(size=(n,n));A[rng.random((n,n))>.08]=0;A+=np.diag(np.linspace(-3,3,n)+5)
            x=rng.normal(size=n);b=A@x
            rc,y,metrics,_=solve(A,b,alias=trial==3)
            assert rc==0,(n,rc);np.testing.assert_allclose(y,np.linalg.solve(A,b),atol=1e-9,rtol=1e-9)
            assert np.linalg.norm(A@y-b)/np.linalg.norm(b)<=1e-11
            checks.append(dict(n=n,relative_residual=metrics[6]))
    rc,y,_,_=solve([[0,1],[1,1]],[2,5]);assert rc==0;np.testing.assert_allclose(y,[3,2],atol=1e-12)
    A=np.array([[3.,1.,0.],[-2.,4.,1.],[1.,0.,-2.]])
    column_scale=np.array([1e-8,1,1e8])
    A=np.diag([1e-12,1,1e12])@A@np.diag(column_scale);x=np.array([.5,-2.,1.5])/column_scale;rc,y,_,_=solve(A,A@x)
    assert rc==0;np.testing.assert_allclose(y,x,atol=1e-7,rtol=1e-7)
    for matrix,rhs,limit in [([[1,2],[2,4]],[1,2],512*1024**2),([[1,0],[0,1]],[1,2],16),([[np.nan,0],[0,1]],[1,2],512*1024**2),([[1,0],[0,1]],[np.inf,2],512*1024**2)]:
        rc,y,_,before=solve(matrix,rhs,limit);assert rc!=0;np.testing.assert_array_equal(y,before)
    # Malformed indices are rejected before constructing an Eigen map.
    rows=np.array([0,2,2],np.int32);cols=np.array([1,0],np.int32);values=np.ones(2);rhs=np.ones(2);out=np.full(2,12345.);metrics=np.zeros(8)
    assert f(2,2,rows.ctypes.data,cols.ctypes.data,values.ctypes.data,rhs.ctypes.data,1e-11,512*1024**2,out.ctypes.data,metrics.ctypes.data)!=0
    np.testing.assert_array_equal(out,12345.)
    (a.out/'result.json').write_text(json.dumps(dict(passed=True,checks=checks,zero_diagonal_indefinite=True,scaling=True,invalid_input_and_singular_preserve_output=True),indent=2)+'\n',encoding='utf8')
    print('PASS: nonsymmetric CSR LU, pivoting, scaling, true residual, aliasing and rejected inputs')


if __name__=='__main__':main()
