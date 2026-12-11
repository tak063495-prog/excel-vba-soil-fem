// This file is part of Eigen, a lightweight C++ template library
// for linear algebra.
//
// Copyright (C) 2008-2012 Gael Guennebaud <gael.guennebaud@inria.fr>
//
// This Source Code Form is subject to the terms of the Mozilla
// Public License v. 2.0. If a copy of the MPL was not distributed
// with this file, You can obtain one at http://mozilla.org/MPL/2.0/.
/*
NOTE: these functions have been adapted from the LDL library:
LDL Copyright (c) 2005 by Timothy A. Davis. All Rights Reserved.
The author of LDL, Timothy A. Davis., has executed a license with Google LLC
to permit distribution of this code and derivative works as part of Eigen under
the Mozilla Public License v. 2.0, as stated at the top of this file.
*/
// Modified 2026-12: SoilFEM checks symbolic/numeric work and exact symbolic
// L capacity before allocating L. Numeric factorization remains Eigen's code.
#ifndef SOILFEM_SPARSE_LM_BUDGET_SYMBOLIC_H
#define SOILFEM_SPARSE_LM_BUDGET_SYMBOLIC_H
#include <array>
#include <algorithm>
#include <cmath>
#include <limits>
#include <Eigen/SparseCholesky>
static_assert(EIGEN_WORLD_VERSION==3 && EIGEN_MAJOR_VERSION==4 && EIGEN_MINOR_VERSION==0,
              "The verified symbolic/workspace guard requires Eigen 3.4.0");

namespace soilfem_lm_budget {
struct exceeded {};
struct ordering:Eigen::AMDOrdering<int> {};
struct state { double limit=0,reserve=0,legacyBase=0; };
inline thread_local state* active=nullptr;
// construction reserve, symbolic reserve, approved peak, denied required,
// symbolic called, numeric called, symbolic L entries, factor complete.
inline thread_local std::array<double,8> last{};
inline bool approve(double required,double limit) {
    if(!std::isfinite(required)||required>limit) {last[3]=required;return false;}
    last[2]=std::max(last[2],required);return true;
}
inline double construction_bytes(double input,double potential) {
    // Sparse product/addition may hold old, growing and temporary storage.
    return input+48.0*potential;
}
inline double symbolic_bytes(int n,int nnz,Eigen::Index normalNnz) {
    // Input/normal/ordered matrices, AMD adjacency and work, symbolic tree,
    // pointers, D and numeric/solve vectors. Excludes the yet unallocated L.
    return 64.0*nnz+512.0*n+64.0*normalNnz+65536.0;
}
struct scope {
    state value;state* previous;
    scope(double limit,double reserve,double legacyBase):previous(active) {value.limit=limit;value.reserve=reserve;value.legacyBase=legacyBase;active=&value;}
    ~scope(){active=previous;}
};
inline void factor_capacity(long long entries) {
    if(!active)return;
    last[6]=static_cast<double>(entries);
    const double required=std::max(active->reserve+12.0*entries,active->legacyBase+24.0*entries);
    if(entries<0||entries>std::numeric_limits<int>::max()||!approve(required,active->limit)) {
        last[3]=required;throw exceeded{};
    }
}
} // namespace soilfem_lm_budget

namespace Eigen {
using SoilFemBudgetLDLT=SimplicialLDLT<SparseMatrix<double>,Lower,soilfem_lm_budget::ordering>;
template<>
inline void SimplicialCholeskyBase<SoilFemBudgetLDLT>::analyzePattern_preordered(const CholMatrixType& ap,bool doLDLT)
{
  const StorageIndex size=StorageIndex(ap.rows());
  m_matrix.resize(size,size);
  m_parent.resize(size);
  m_nonZerosPerCol.resize(size);
  ei_declare_aligned_stack_constructed_variable(StorageIndex,tags,size,0);
  for(StorageIndex k=0;k<size;++k)
  {
    m_parent[k]=-1;tags[k]=k;m_nonZerosPerCol[k]=0;
    for(typename CholMatrixType::InnerIterator it(ap,k);it;++it)
    {
      StorageIndex i=it.index();
      if(i<k)
      {
        for(;tags[i]!=k;i=m_parent[i])
        {
          if(m_parent[i]==-1)m_parent[i]=k;
          m_nonZerosPerCol[i]++;
          tags[i]=k;
        }
      }
    }
  }
  StorageIndex* Lp=m_matrix.outerIndexPtr();Lp[0]=0;
  long long count=0;
  for(StorageIndex k=0;k<size;++k)
  {
    count+=m_nonZerosPerCol[k]+(doLDLT?0:1);
    if(count>std::numeric_limits<StorageIndex>::max()) {
      soilfem_lm_budget::factor_capacity(count);throw soilfem_lm_budget::exceeded{};
    }
    Lp[k+1]=static_cast<StorageIndex>(count);
  }
  soilfem_lm_budget::factor_capacity(count);
  m_matrix.resizeNonZeros(Lp[size]);
  m_isInitialized=true;m_info=Success;m_analysisIsOk=true;m_factorizationIsOk=false;
}
} // namespace Eigen
#endif
