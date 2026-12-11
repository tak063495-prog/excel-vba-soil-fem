// Optional general sparse LU. Wrapper Apache-2.0; Eigen headers MPL-2.0/BSD.
// The LU entry point below does not symmetrize or assume positive definiteness.
#define EIGEN_MPL2_ONLY
#include <Eigen/SparseLU>
#include <Eigen/SparseCholesky>
#include <algorithm>
#include <chrono>
#include <cmath>
#include <new>
#include <vector>
#include <limits>
#include "sparse_lu_budget_expand.h"
#include "sparse_lm_budget_symbolic.h"

extern "C" __declspec(dllexport) int __cdecl sfslm_budget_diagnostics(double* output) noexcept {
    if(!output) return 100;
    for(int i=0;i<8;++i) output[i]=soilfem_lm_budget::last[i];
    return 0;
}

extern "C" __declspec(dllexport) int __cdecl sfslu_budget_diagnostics(double* output) noexcept {
    if(!output) return 100;
    for(int i=0;i<8;++i) output[i]=soilfem_lu_budget::last[i];
    return 0;
}

extern "C" __declspec(dllexport) int __cdecl sfslu_solve_csr(
    int n, int nnz, const int* rows, const int* columns, const double* values,
    const double* rhs, double tolerance, double limitBytes, double* output, double* metrics) noexcept {
    soilfem_lu_budget::last.fill(0);
    if (n<1 || nnz<1 || !rows || !columns || !values || !rhs || !output || !metrics ||
        !std::isfinite(tolerance) || tolerance<=0 || tolerance>1e-3 ||
        !std::isfinite(limitBytes) || limitBytes<=0) return 100;
    for(int i=0;i<8;++i) metrics[i]=0;
    try {
        using Sparse=Eigen::SparseMatrix<double>;
        using RowSparse=Eigen::SparseMatrix<double,Eigen::RowMajor>;
        using Clock=std::chrono::steady_clock;
        if (rows[0]!=0 || rows[n]!=nnz) return 2;
        const double inputBytes=48.0*nnz+128.0*n;
        if (!soilfem_lu_budget::preflight(n,nnz,limitBytes)) {
            metrics[3]=soilfem_lu_budget::last[1];
            return 7;
        }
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
        soilfem_lu_budget::scope quota(n,nnz,limitBytes);
        soilfem_lu_budget::last[5]=1;
        auto start=Clock::now();solver.compute(matrix);
        metrics[4]=std::chrono::duration<double>(Clock::now()-start).count();
        if(solver.info()!=Eigen::Success) return 3;
        soilfem_lu_budget::last[7]=1;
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
    } catch(const soilfem_lu_budget::exceeded&) {metrics[3]=soilfem_lu_budget::last[3];return 7;}
      catch(const std::bad_alloc&) {return 7;}
      catch(...) {return 100;}
}

// The existing residual recovery equation, with the same column scaling,
// fixed-DOF mask and damping. This changes the linear factorization only.
// metrics: normal residual, factor done, nonzeros, bytes, factor seconds,
// solve seconds, original nnz, refinement count. Output is untouched on reject.
extern "C" __declspec(dllexport) int __cdecl sfslu_regularized_csr(
    int n, int nnz, const int* rows, const int* columns, const double* values,
    const int* locked, const double* force, double damping, double tolerance,
    double limitBytes, double* output, double* metrics) noexcept {
    soilfem_lm_budget::last.fill(0);
    if (n<1 || nnz<1 || !rows || !columns || !values || !locked || !force ||
        !output || !metrics || !std::isfinite(damping) || damping<=0 ||
        !std::isfinite(tolerance) || tolerance<=0 || tolerance>1e-3 ||
        !std::isfinite(limitBytes) || limitBytes<=0) return 100;
    for (int i=0;i<8;++i) metrics[i]=0;
    try {
        using Sparse=Eigen::SparseMatrix<double>;
        using Clock=std::chrono::steady_clock;
        if (rows[0]!=0 || rows[n]!=nnz) return 2;
        const double inputBytes=64.0*nnz+256.0*n;
        if (!soilfem_lm_budget::approve(inputBytes,limitBytes)) {metrics[3]=inputBytes;return 7;}
        Eigen::VectorXd scale=Eigen::VectorXd::Zero(n);
        double potential=0;
        for (int i=0;i<n;++i) {
            if (rows[i]<0 || rows[i]>rows[i+1] || rows[i+1]>nnz) return 2;
            if (!locked[i] && !std::isfinite(force[i])) return 2;
            int last=-1, count=0;
            for (int p=rows[i];p<rows[i+1];++p) {
                const int j=columns[p];
                if (j<=last || j<0 || j>=n) return 2;
                last=j;
                if (!locked[i] && !locked[j]) {
                    if (!std::isfinite(values[p])) return 2;
                    scale[j]+=values[p]*values[p];
                    if (values[p]!=0) ++count;
                }
            }
            potential+=static_cast<double>(count)*count;
            const double construction=soilfem_lm_budget::construction_bytes(inputBytes,potential);
            soilfem_lm_budget::last[0]=construction;
            if (potential>std::numeric_limits<int>::max() ||
                !soilfem_lm_budget::approve(construction,limitBytes)) {metrics[3]=construction;return 7;}
        }
        for (int i=0;i<n;++i) {
            scale[i]=std::sqrt(scale[i]);
            if (!std::isfinite(scale[i])) return 2;
            if (scale[i]<1e-30) scale[i]=1;
        }
        std::vector<Eigen::Triplet<double>> triplets;
        triplets.reserve(nnz);
        Eigen::VectorXd rhs=Eigen::VectorXd::Zero(n);
        for (int i=0;i<n;++i) if (!locked[i]) {
            for (int p=rows[i];p<rows[i+1];++p) {
                const int j=columns[p];
                if (!locked[j] && values[p]!=0) {
                    const double v=values[p]/scale[j];
                    triplets.emplace_back(i,j,v);
                    rhs[j]+=v*force[i];
                }
            }
        }
        if (!rhs.allFinite()) return 2;
        const double norm=rhs.stableNorm();
        if (!std::isfinite(norm) || norm<=1e-30) return 4;
        Sparse matrix(n,n);
        matrix.setFromTriplets(triplets.begin(),triplets.end());
        matrix.makeCompressed();
        std::vector<Eigen::Triplet<double>>().swap(triplets);
        Sparse normal=matrix.transpose()*matrix;
        Sparse diagonal(n,n);diagonal.reserve(n);
        for (int i=0;i<n;++i) diagonal.insert(i,i)=locked[i] ? 1.0 : damping;
        diagonal.makeCompressed();normal+=diagonal;normal.makeCompressed();
        metrics[2]=static_cast<double>(normal.nonZeros());
        metrics[3]=inputBytes+24.0*normal.nonZeros();
        if (metrics[3]>limitBytes) return 7;
        Eigen::SoilFemBudgetLDLT solver;
        const double symbolic=soilfem_lm_budget::symbolic_bytes(n,nnz,normal.nonZeros());
        soilfem_lm_budget::last[1]=symbolic;
        if (!soilfem_lm_budget::approve(symbolic,limitBytes)) {metrics[3]=symbolic;return 7;}
        soilfem_lm_budget::scope quota(limitBytes,symbolic,metrics[3]);
        auto start=Clock::now();soilfem_lm_budget::last[4]=1;
        solver.analyzePattern(normal);
        if(solver.info()!=Eigen::Success) return 3;
        soilfem_lm_budget::last[5]=1;solver.factorize(normal);
        metrics[4]=std::chrono::duration<double>(Clock::now()-start).count();
        if (solver.info()!=Eigen::Success || !solver.vectorD().allFinite() ||
            (solver.vectorD().array()<=0).any()) return 3;
        metrics[1]=1;
        soilfem_lm_budget::last[7]=1;
        metrics[2]+=static_cast<double>(solver.matrixL().nestedExpression().nonZeros());
        metrics[3]=inputBytes+24.0*metrics[2];
        if (metrics[3]>limitBytes) return 7;
        start=Clock::now();Eigen::VectorXd y=solver.solve(rhs);
        if (solver.info()!=Eigen::Success || !y.allFinite()) return 5;
        Eigen::VectorXd residual(n);
        double relative=0;
        for (int iteration=0;iteration<=4;++iteration) {
            // Recompute from the original CSR, not the assembled normal matrix.
            residual=rhs-damping*y;
            for (int i=0;i<n;++i) if (!locked[i]) {
                double temp=0;
                for (int p=rows[i];p<rows[i+1];++p) {
                    const int j=columns[p];
                    if (!locked[j]) temp+=(values[p]*y[j])/scale[j];
                }
                for (int p=rows[i];p<rows[i+1];++p) {
                    const int j=columns[p];
                    if (!locked[j]) residual[j]-=(values[p]*temp)/scale[j];
                }
            }
            for (int i=0;i<n;++i) if (locked[i]) residual[i]=-y[i];
            if (!residual.allFinite()) return 5;
            relative=residual.stableNorm()/norm;
            metrics[0]=relative;metrics[7]=iteration;
            if (!std::isfinite(relative)) return 5;
            if (relative<=std::min(tolerance,1e-12) || iteration==4) break;
            Eigen::VectorXd correction=solver.solve(residual);
            if (solver.info()!=Eigen::Success || !correction.allFinite()) return 5;
            y+=correction;
            if (!y.allFinite()) return 5;
        }
        metrics[5]=std::chrono::duration<double>(Clock::now()-start).count();
        metrics[6]=nnz;
        if (relative>tolerance) return 5;
        Eigen::VectorXd result=y.cwiseQuotient(scale);
        if (!result.allFinite()) return 5;
        for (int i=0;i<n;++i) if (locked[i]) result[i]=0;
        Eigen::Map<Eigen::VectorXd>(output,n)=result;
        return 0;
    } catch (const soilfem_lm_budget::exceeded&) {metrics[3]=soilfem_lm_budget::last[3];return 7;}
      catch (const std::bad_alloc&) { return 7; }
      catch (...) { return 100; }
}
