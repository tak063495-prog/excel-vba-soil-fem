// Optional general sparse LU. Wrapper Apache-2.0; Eigen headers MPL-2.0/BSD.
// No symmetrization, positive-definite assumption or material regularization.
#define EIGEN_MPL2_ONLY
#include <Eigen/SparseLU>
#include <algorithm>
#include <chrono>
#include <cmath>
#include <new>

extern "C" __declspec(dllexport) int __cdecl sfslu_solve_csr(
    int n, int nnz, const int* rows, const int* columns, const double* values,
    const double* rhs, double tolerance, double limitBytes, double* output, double* metrics) noexcept {
    if (n<1 || nnz<1 || !rows || !columns || !values || !rhs || !output || !metrics ||
        !std::isfinite(tolerance) || tolerance<=0 || tolerance>1e-3 ||
        !std::isfinite(limitBytes) || limitBytes<=0) return 100;
    try {
        using Sparse=Eigen::SparseMatrix<double>;
        using RowSparse=Eigen::SparseMatrix<double,Eigen::RowMajor>;
        using Clock=std::chrono::steady_clock;
        if (rows[0]!=0 || rows[n]!=nnz) return 2;
        const double inputBytes=48.0*nnz+128.0*n;
        if (inputBytes>limitBytes) return 7;
        Eigen::VectorXd rowMax=Eigen::VectorXd::Zero(n),columnMax=Eigen::VectorXd::Zero(n);
        for(int i=0;i<n;++i) {
            if(rows[i]<0 || rows[i]>rows[i+1] || rows[i+1]>nnz || !std::isfinite(rhs[i])) return 2;
            int last=-1;
            for(int p=rows[i];p<rows[i+1];++p) {
                const int j=columns[p];
                if(j<=last || j>=n || !std::isfinite(values[p])) return 2;
                last=j;rowMax[i]=std::max(rowMax[i],std::abs(values[p]));
            }
            if(rowMax[i]==0) return 3;
        }
        for(int i=0;i<n;++i)for(int p=rows[i];p<rows[i+1];++p)
            columnMax[columns[p]]=std::max(columnMax[columns[p]],std::abs(values[p]/rowMax[i]));
        if((columnMax.array()==0).any()) return 3;
        Eigen::Map<const RowSparse> original(n,n,nnz,rows,columns,values);
        RowSparse scaled=original;
        for(int i=0;i<n;++i)for(RowSparse::InnerIterator it(scaled,i);it;++it)
            it.valueRef()=(it.value()/rowMax[i])/columnMax[it.col()];
        Sparse matrix=scaled;matrix.makeCompressed();
        Eigen::SparseLU<Sparse,Eigen::COLAMDOrdering<int>> solver;
        auto start=Clock::now();solver.compute(matrix);
        metrics[4]=std::chrono::duration<double>(Clock::now()-start).count();
        if(solver.info()!=Eigen::Success) return 3;
        metrics[2]=static_cast<double>(solver.nnzL())+solver.nnzU();
        metrics[3]=inputBytes+24.0*metrics[2];
        if(metrics[3]>limitBytes) return 7;
        Eigen::VectorXd b=Eigen::Map<const Eigen::VectorXd>(rhs,n);
        Eigen::VectorXd scaledB=b.cwiseQuotient(rowMax);
        if(!scaledB.allFinite()) return 2;
        start=Clock::now();
        Eigen::VectorXd y=solver.solve(scaledB);
        Eigen::VectorXd x=y.cwiseQuotient(columnMax);
        if(solver.info()!=Eigen::Success || !x.allFinite()) return 5;
        const double norm=b.stableNorm();double relative=0;
        for(int step=0;step<=4;++step) {
            Eigen::VectorXd residual=b-original*x;
            if(!residual.allFinite()) return 5;
            relative=residual.stableNorm()/(norm>0 ? norm : 1.0);
            metrics[7]=step;
            if(!std::isfinite(relative)) return 5;
            if(relative<=tolerance || step==4) break;
            y=solver.solve(residual.cwiseQuotient(rowMax));
            if(solver.info()!=Eigen::Success || !y.allFinite()) return 5;
            x+=y.cwiseQuotient(columnMax);
            if(!x.allFinite()) return 5;
        }
        metrics[5]=std::chrono::duration<double>(Clock::now()-start).count();
        metrics[0]=n;metrics[1]=nnz;metrics[6]=relative;
        if(relative>tolerance) return 5;
        Eigen::Map<Eigen::VectorXd>(output,n)=x;
        return 0;
    } catch(const std::bad_alloc&) {return 7;}
      catch(...) {return 100;}
}
