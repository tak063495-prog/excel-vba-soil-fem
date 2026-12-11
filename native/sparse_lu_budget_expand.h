// This file is part of Eigen, a lightweight C++ template library
// for linear algebra.
//
// Copyright (C) 2012 Désiré Nuentsa-Wakam <desire.nuentsa_wakam@inria.fr>
//
// This Source Code Form is subject to the terms of the Mozilla
// Public License v. 2.0. If a copy of the MPL was not distributed
// with this file, You can obtain one at http://mozilla.org/MPL/2.0/.

/*

 * NOTE: This file is the modified version of [s,d,c,z]memory.c files in SuperLU

 * -- SuperLU routine (version 3.1) --
 * Univ. of California Berkeley, Xerox Palo Alto Research Center,
 * and Lawrence Berkeley National Lab.
 * August 1, 2008
 *
 * Copyright (c) 1994 by Xerox Corporation.  All rights reserved.
 *
 * THIS MATERIAL IS PROVIDED AS IS, WITH ABSOLUTELY NO WARRANTY
 * EXPRESSED OR IMPLIED.  ANY USE IS AT YOUR OWN RISK.
 *
 * Permission is hereby granted to use or copy this program for any
 * purpose, provided the above notices are retained on all copies.
 * Permission to modify the code and to distribute modified code is
 * granted, provided the above notices are retained, and a notice that
 * the code was modified is included with the above copyright notice.
 */


// Modified 2026-12: SoilFEM checks the initial/growing LU factor allocations
// before allocating, including the old_vec copy used during expansion.
// Only the double/int SparseLU specialization is changed. Eigen 3.4.0.
#ifndef SOILFEM_SPARSE_LU_BUDGET_EXPAND_H
#define SOILFEM_SPARSE_LU_BUDGET_EXPAND_H
#include <array>
#include <algorithm>
#include <cstddef>
#include <cmath>
#include <Eigen/SparseLU>

static_assert(EIGEN_WORLD_VERSION==3 && EIGEN_MAJOR_VERSION==4 && EIGEN_MINOR_VERSION==0,
              "The SparseLU allocation guard requires the verified Eigen 3.4.0 expansion interface");
static_assert(sizeof(Eigen::Index)==8 && sizeof(int)==4 && sizeof(double)==8,
              "The verified SparseLU workspace accounting requires 64-bit Eigen indices and 32-bit storage indices");

namespace soilfem_lu_budget {
struct exceeded {};
struct slot { const void* key=nullptr; double bytes=0; };
struct state { double limit=0,reserve=0; std::array<slot,4> factors{}; };
inline thread_local state* active=nullptr;
// reserve, initial required, checked peak, denied required, preflight passed,
// numeric compute called, expansion checks, factor complete.
inline thread_local std::array<double,8> last{};
inline double reserve_bytes(int n,int nnz) {
    // Input/scaled/ordered matrices, permutations, panel work and five
    // persistent factor pointers. This is a conservative solver-work budget,
    // not an Excel/process RSS limit.
    return 48.0*nnz+128.0*n+448.0*n+5.0*(n+1)*sizeof(int)+16384.0+64.0;
}
inline double initial_factor_bytes(int n,int nnz) {
    const long long u=std::min(20LL*(nnz+1LL)/n,static_cast<long long>(n))*n;
    const long long l=20LL*(nnz+1LL)/4;
    return 2.0*u*sizeof(double)+(static_cast<double>(l)+u)*sizeof(int);
}
inline bool preflight(int n,int nnz,double limit) {
    last.fill(0);last[0]=reserve_bytes(n,nnz);last[1]=last[0]+initial_factor_bytes(n,nnz);
    if(last[1]>limit) {last[3]=last[1];return false;}
    last[4]=1;return true;
}
struct scope {
    state value;state* previous;
    scope(int n,int nnz,double limit):previous(active) {value.limit=limit;value.reserve=reserve_bytes(n,nnz);active=&value;}
    ~scope(){active=previous;}
};
inline slot& entry(const void* key) {
    for(auto& s:active->factors) if(s.key==key) return s;
    for(auto& s:active->factors) if(!s.key) {s.key=key;return s;}
    throw exceeded{};
}
inline void before(const void* key,Eigen::Index current,Eigen::Index proposed,Eigen::Index copied,std::size_t scalar) {
    if(!active) return;
    if(current<0||proposed<0||copied<0) throw exceeded{};
    auto& s=entry(key);s.bytes=static_cast<double>(current)*scalar;
    double required=active->reserve;
    for(const auto& f:active->factors) required+=f.bytes;
    required+=(static_cast<double>(proposed)+copied)*scalar;
    ++last[6];
    if(!std::isfinite(required)||required>active->limit) {last[3]=required;throw exceeded{};}
    last[2]=std::max(last[2],required);
}
inline void after(const void* key,Eigen::Index current,std::size_t scalar) {
    if(active) entry(key).bytes=static_cast<double>(current)*scalar;
}
template <typename VectorType>
Eigen::Index expand(VectorType& vec, Eigen::Index& length, Eigen::Index nbElts, Eigen::Index keep_prev, Eigen::Index& num_expansions)
{
  using Eigen::Index;
  float alpha = 1.5; // Ratio of the memory increase
  Index new_len; // New size of the allocated memory

  if(num_expansions == 0 || keep_prev)
    new_len = length ; // First time allocate requested
  else
    new_len = (std::max)(length+1,Index(alpha * length));

  before(&vec, vec.size(), new_len, nbElts, sizeof(typename VectorType::Scalar));
  VectorType old_vec; // Temporary vector to hold the previous values
  if (nbElts > 0 )
    old_vec = vec.segment(0,nbElts);

  //Allocate or expand the current vector
#ifdef EIGEN_EXCEPTIONS
  try
#endif
  {
    vec.resize(new_len);
  }
#ifdef EIGEN_EXCEPTIONS
  catch(std::bad_alloc& )
#else
  if(!vec.size())
#endif
  {
    if (!num_expansions)
    {
      // First time to allocate from LUMemInit()
      // Let LUMemInit() deals with it.
      return -1;
    }
    if (keep_prev)
    {
      // In this case, the memory length should not not be reduced
      return new_len;
    }
    else
    {
      // Reduce the size and increase again
      Index tries = 0; // Number of attempts
      do
      {
        alpha = (alpha + 1)/2;
        new_len = (std::max)(length+1,Index(alpha * length));
#ifdef EIGEN_EXCEPTIONS
        try
#endif
        {
          vec.resize(new_len);
        }
#ifdef EIGEN_EXCEPTIONS
        catch(std::bad_alloc& )
#else
        if (!vec.size())
#endif
        {
          tries += 1;
          if ( tries > 10) return new_len;
        }
      } while (!vec.size());
    }
  }
  //Copy the previous values to the newly allocated space
  if (nbElts > 0)
    vec.segment(0, nbElts) = old_vec;


  after(&vec, vec.size(), sizeof(typename VectorType::Scalar));
  length  = new_len;
  if(num_expansions) ++num_expansions;
  return 0;
}

} // namespace soilfem_lu_budget

namespace Eigen { namespace internal {
template<> template<>
inline Index SparseLUImpl<double,int>::expand<Matrix<double,Dynamic,1>>(
    Matrix<double,Dynamic,1>& v,Index& length,Index used,Index keep,Index& expansions) {
    return soilfem_lu_budget::expand(v,length,used,keep,expansions);
}
template<> template<>
inline Index SparseLUImpl<double,int>::expand<Matrix<int,Dynamic,1>>(
    Matrix<int,Dynamic,1>& v,Index& length,Index used,Index keep,Index& expansions) {
    return soilfem_lu_budget::expand(v,length,used,keep,expansions);
}
}} // namespace Eigen::internal
#endif
