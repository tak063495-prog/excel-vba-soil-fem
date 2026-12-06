// Optional symmetric sparse direct solver with supernodal tree-parallel LDLT,
// symbolic pattern caching, direct mapped band assembly, and element SPD assembly.
// Wrapper: Apache-2.0. Eigen 3.4.0 headers (AMDOrdering / SparseMatrix): MPL-2.0/BSD.
#define EIGEN_MPL2_ONLY
#define WIN32_LEAN_AND_MEAN
#include <windows.h>
#include <intrin.h>
#include <emmintrin.h>
#include <Eigen/SparseCore>
#include <Eigen/OrderingMethods>
#include <algorithm>
#include <atomic>
#include <chrono>
#include <cmath>
#include <cstdint>
#include <cstring>
#include <memory>
#include <mutex>
#include <unordered_map>
#include <vector>

extern "C" {
void sfs_avx2_axpy_sub(int len, double* dst, const double* src, double scale) noexcept;
void sfs_avx2_fmadd(int len, double* dst, const double* src, double scale) noexcept;
void sfs_avx2_scale(int len, double* dst, double scale) noexcept;
}

using Sparse = Eigen::SparseMatrix<double>;
using Clock = std::chrono::steady_clock;

static bool detect_avx2_fma() noexcept {
    int r[4];
    __cpuid(r, 0);
    if (r[0] < 7) return false;
    __cpuidex(r, 1, 0);
    if ((r[2] & ((1 << 27) | (1 << 28) | (1 << 12))) != ((1 << 27) | (1 << 28) | (1 << 12))) return false;
    if ((_xgetbv(0) & 6) != 6) return false;
    __cpuidex(r, 7, 0);
    return (r[1] & (1 << 5)) != 0;
}
static const bool g_use_avx2 = detect_avx2_fma();

static inline void vec_axpy_sub(int len, double* dst, const double* src, double scale) noexcept {
    if (g_use_avx2) { sfs_avx2_axpy_sub(len, dst, src, scale); return; }
    int i = 0;
    const __m128d sv = _mm_set1_pd(scale);
    for (; i + 2 <= len; i += 2)
        _mm_storeu_pd(dst + i, _mm_sub_pd(_mm_loadu_pd(dst + i), _mm_mul_pd(sv, _mm_loadu_pd(src + i))));
    for (; i < len; ++i) dst[i] -= scale * src[i];
}
static inline void vec_fmadd(int len, double* dst, const double* src, double scale) noexcept {
    if (g_use_avx2) { sfs_avx2_fmadd(len, dst, src, scale); return; }
    int i = 0;
    const __m128d sv = _mm_set1_pd(scale);
    for (; i + 2 <= len; i += 2)
        _mm_storeu_pd(dst + i, _mm_add_pd(_mm_loadu_pd(dst + i), _mm_mul_pd(sv, _mm_loadu_pd(src + i))));
    for (; i < len; ++i) dst[i] += scale * src[i];
}
static inline void vec_scale(int len, double* dst, double scale) noexcept {
    if (g_use_avx2) { sfs_avx2_scale(len, dst, scale); return; }
    int i = 0;
    const __m128d sv = _mm_set1_pd(scale);
    for (; i + 2 <= len; i += 2)
        _mm_storeu_pd(dst + i, _mm_mul_pd(_mm_loadu_pd(dst + i), sv));
    for (; i < len; ++i) dst[i] *= scale;
}

// Lightweight persistent Win32 thread pool for supernodal tree factorization.
namespace {
constexpr int SFS_MAX_THREADS = 16;
constexpr int SFS_SPIN_ITERS = 4000;
using PoolFn = void (*)(int tid, int nThreads, void* ctx);

SRWLOCK g_pool_api = SRWLOCK_INIT;
SRWLOCK g_pool_cv_lock = SRWLOCK_INIT;
CONDITION_VARIABLE g_pool_cv = CONDITION_VARIABLE_INIT;
volatile LONG g_pool_init = 0;
int g_pool_n = 1;
volatile LONG g_pool_gen = 0;
volatile LONG g_pool_done = 0;
volatile LONG g_pool_sleep = 0;
volatile LONG g_pool_stop = 0;
PoolFn g_pool_fn = nullptr;
void* g_pool_ctx = nullptr;
int g_pool_active = 1;

DWORD WINAPI pool_worker(LPVOID arg) {
    int tid = static_cast<int>(reinterpret_cast<intptr_t>(arg));
    LONG seen = 0;
    while (_InterlockedCompareExchange(&g_pool_stop, 0, 0) == 0) {
        LONG cur = _InterlockedCompareExchange(&g_pool_gen, 0, 0);
        if (cur == seen) {
            for (int s = 0; s < SFS_SPIN_ITERS; ++s) {
                _mm_pause();
                cur = _InterlockedCompareExchange(&g_pool_gen, 0, 0);
                if (cur != seen) break;
            }
            if (cur == seen) {
                AcquireSRWLockExclusive(&g_pool_cv_lock);
                _InterlockedIncrement(&g_pool_sleep);
                while ((cur = _InterlockedCompareExchange(&g_pool_gen, 0, 0)) == seen)
                    SleepConditionVariableSRW(&g_pool_cv, &g_pool_cv_lock, INFINITE, 0);
                _InterlockedDecrement(&g_pool_sleep);
                ReleaseSRWLockExclusive(&g_pool_cv_lock);
            }
        }
        seen = cur;
        if (tid < g_pool_active) {
            g_pool_fn(tid, g_pool_active, g_pool_ctx);
            _InterlockedIncrement(&g_pool_done);
        }
    }
    return 0;
}

int pool_threads() noexcept {
    if (_InterlockedCompareExchange(&g_pool_init, 0, 0) == 0) {
        AcquireSRWLockExclusive(&g_pool_api);
        if (g_pool_init == 0) {
            SYSTEM_INFO si;
            GetSystemInfo(&si);
            int target = static_cast<int>(si.dwNumberOfProcessors);
            if (target > 8) target = 8;
            if (target > SFS_MAX_THREADS) target = SFS_MAX_THREADS;
            if (target < 1) target = 1;
            g_pool_n = 1;
            for (int i = 1; i < target; ++i) {
                HANDLE h = CreateThread(nullptr, 0, pool_worker, reinterpret_cast<LPVOID>(static_cast<intptr_t>(i)), 0, nullptr);
                if (h) { CloseHandle(h); g_pool_n = i + 1; }
                else break;
            }
            _InterlockedExchange(&g_pool_init, 1);
        }
        ReleaseSRWLockExclusive(&g_pool_api);
    }
    return g_pool_n;
}

void pool_run(int maxT, PoolFn fn, void* ctx) noexcept {
    int nt = pool_threads();
    if (maxT > 0 && maxT < nt) nt = maxT;
    if (nt <= 1) { fn(0, 1, ctx); return; }
    AcquireSRWLockExclusive(&g_pool_api);
    g_pool_fn = fn; g_pool_ctx = ctx; g_pool_active = nt;
    _InterlockedExchange(&g_pool_done, 0);
    _InterlockedIncrement(&g_pool_gen);
    if (_InterlockedCompareExchange(&g_pool_sleep, 0, 0) > 0) {
        AcquireSRWLockExclusive(&g_pool_cv_lock);
        WakeAllConditionVariable(&g_pool_cv);
        ReleaseSRWLockExclusive(&g_pool_cv_lock);
    }
    fn(0, nt, ctx);
    int spin = 0;
    while (_InterlockedCompareExchange(&g_pool_done, 0, 0) < nt - 1) {
        _mm_pause();
        if (++spin > 20000) { SwitchToThread(); spin = 0; }
    }
    ReleaseSRWLockExclusive(&g_pool_api);
}
} // namespace

struct BoundaryTerm { int row, fixed; double value; };

struct SupernodalPattern {
    int n = 0;
    int64_t aNnz = 0;
    uint64_t patternHash = 0;
    std::vector<int> aOuter;
    std::vector<int> aInner;

    std::vector<int> perm;       // old = perm[new]
    std::vector<int> invPerm;    // new = invPerm[old]
    int nSup = 0;
    std::vector<int> supCol;
    std::vector<int> colToSup;
    std::vector<int> supRowPtr;
    std::vector<int> supRows;
    std::vector<int64_t> supValPtr;
    std::vector<int> supParent;
    std::vector<int> supChildCount;
    int64_t totalLnnz = 0;

    struct ScatterEntry { int aIdx; int r; int c; int64_t lPos; };
    std::vector<ScatterEntry> scatterMap;

    static uint64_t hash_csc(int n, const int* outer, const int* inner, int64_t nnz) noexcept {
        uint64_t h = 14695981039346656037ULL ^ static_cast<uint64_t>(n) ^ (static_cast<uint64_t>(nnz) << 17);
        for (int i = 0; i <= n; ++i) { h ^= static_cast<uint64_t>(outer[i]); h *= 1099511628211ULL; }
        for (int64_t p = 0; p < nnz; ++p) { h ^= static_cast<uint64_t>(inner[p]); h *= 1099511628211ULL; }
        return h;
    }

    bool matches(const Sparse& A) const noexcept {
        if (A.rows() != n || A.nonZeros() != aNnz) return false;
        const int* out = A.outerIndexPtr();
        const int* inn = A.innerIndexPtr();
        if (hash_csc(n, out, inn, aNnz) != patternHash) return false;
        return std::memcmp(out, aOuter.data(), static_cast<size_t>(n + 1) * sizeof(int)) == 0 &&
               (aNnz == 0 || std::memcmp(inn, aInner.data(), static_cast<size_t>(aNnz) * sizeof(int)) == 0);
    }

    void analyze(const Sparse& A) {
        n = static_cast<int>(A.rows());
        aNnz = A.nonZeros();
        aOuter.assign(A.outerIndexPtr(), A.outerIndexPtr() + n + 1);
        aInner.assign(A.innerIndexPtr(), A.innerIndexPtr() + aNnz);
        patternHash = hash_csc(n, aOuter.data(), aInner.data(), aNnz);

        // 1. AMD ordering (Eigen MPL-2.0)
        Eigen::AMDOrdering<int> amd;
        Eigen::PermutationMatrix<Eigen::Dynamic, Eigen::Dynamic, int> pAmd;
        amd(A.selfadjointView<Eigen::Lower>(), pAmd);

        // Build permuted upper-triangle CSC (col k has row i <= k) for AMD etree
        std::vector<int> amdInv(n);
        for (int i = 0; i < n; ++i) amdInv[pAmd.indices()[i]] = i;

        auto buildUpperAndEtree = [&](const std::vector<int>& invP,
                                      std::vector<int>& uCol, std::vector<int>& uRow,
                                      std::vector<int>& parent) {
            uCol.assign(n + 1, 0);
            for (int c = 0; c < n; ++c) {
                int nc = invP[c];
                for (int idx = aOuter[c]; idx < aOuter[c + 1]; ++idx) {
                    int r = aInner[idx];
                    if (r < c) continue;
                    int nr = invP[r];
                    int hi = nr > nc ? nr : nc;
                    uCol[hi + 1]++;
                }
            }
            for (int i = 0; i < n; ++i) uCol[i + 1] += uCol[i];
            uRow.resize(uCol[n]);
            std::vector<int> cur = uCol;
            for (int c = 0; c < n; ++c) {
                int nc = invP[c];
                for (int idx = aOuter[c]; idx < aOuter[c + 1]; ++idx) {
                    int r = aInner[idx];
                    if (r < c) continue;
                    int nr = invP[r];
                    int lo = nr < nc ? nr : nc;
                    int hi = nr > nc ? nr : nc;
                    uRow[cur[hi]++] = lo;
                }
            }
            parent.assign(n, -1);
            std::vector<int> ancestor(n, -1);
            for (int k = 0; k < n; ++k) {
                for (int p = uCol[k]; p < uCol[k + 1]; ++p) {
                    int i = uRow[p];
                    while (i != -1 && i < k) {
                        int inext = ancestor[i];
                        ancestor[i] = k;
                        if (inext == -1) parent[i] = k;
                        i = inext;
                    }
                }
            }
        };

        std::vector<int> uCol, uRow, parent;
        buildUpperAndEtree(amdInv, uCol, uRow, parent);

        // 2. Postorder elimination tree (iterative DFS)
        std::vector<int> firstChild(n, -1), nextSib(n, -1);
        for (int j = n - 1; j >= 0; --j) {
            int p = parent[j];
            if (p != -1) { nextSib[j] = firstChild[p]; firstChild[p] = j; }
        }
        std::vector<int> post(n), stack(n);
        int kPost = 0;
        for (int root = 0; root < n; ++root) {
            if (parent[root] != -1) continue;
            int top = 0;
            stack[0] = root;
            while (top >= 0) {
                int u = stack[top];
                int ch = firstChild[u];
                if (ch != -1) {
                    firstChild[u] = nextSib[ch];
                    stack[++top] = ch;
                } else {
                    --top;
                    post[kPost++] = u;
                }
            }
        }
        perm.resize(n);
        invPerm.resize(n);
        for (int newI = 0; newI < n; ++newI) {
            int oldI = pAmd.indices()[post[newI]];
            perm[newI] = oldI;
            invPerm[oldI] = newI;
        }
        buildUpperAndEtree(invPerm, uCol, uRow, parent);

        // 3. Exact column nonzero counts of L
        std::vector<int> lColCount(n, 1);
        std::vector<int> mark(n, -1);
        for (int k = 0; k < n; ++k) {
            mark[k] = k;
            for (int p = uCol[k]; p < uCol[k + 1]; ++p) {
                int i = uRow[p];
                while (i != -1 && i < k && mark[i] != k) {
                    mark[i] = k;
                    lColCount[i]++;
                    i = parent[i];
                }
            }
        }

        // 4. Fundamental supernodes (cap width at 64 for L1/L2 cache locality)
        constexpr int MAX_SUP_W = 64;
        supCol.clear();
        supCol.push_back(0);
        colToSup.resize(n);
        colToSup[0] = 0;
        int curW = 1;
        for (int j = 1; j < n; ++j) {
            if (parent[j - 1] == j && lColCount[j - 1] == lColCount[j] + 1 && curW < MAX_SUP_W) {
                colToSup[j] = static_cast<int>(supCol.size()) - 1;
                curW++;
            } else {
                supCol.push_back(j);
                colToSup[j] = static_cast<int>(supCol.size()) - 1;
                curW = 1;
            }
        }
        supCol.push_back(n);
        nSup = static_cast<int>(supCol.size()) - 1;

        // 5. Supernode row lists (strictly sorted per supernode)
        supRowPtr.assign(nSup + 1, 0);
        for (int s = 0; s < nSup; ++s) supRowPtr[s + 1] = supRowPtr[s] + lColCount[supCol[s]];
        supRows.resize(supRowPtr[nSup]);
        std::vector<int> supRowCur(nSup);
        for (int s = 0; s < nSup; ++s) {
            supRowCur[s] = supRowPtr[s];
            for (int c = supCol[s]; c < supCol[s + 1]; ++c) supRows[supRowCur[s]++] = c;
        }
        std::fill(mark.begin(), mark.end(), -1);
        for (int k = 0; k < n; ++k) {
            int sk = colToSup[k];
            mark[sk] = k;
            for (int p = uCol[k]; p < uCol[k + 1]; ++p) {
                int i = uRow[p];
                while (i != -1 && i < k) {
                    int si = colToSup[i];
                    if (mark[si] == k) break;
                    mark[si] = k;
                    if (k >= supCol[si + 1]) supRows[supRowCur[si]++] = k;
                    i = parent[supCol[si + 1] - 1];
                }
            }
        }

        // 6. Supernodal tree and dense column-major block offsets
        supParent.assign(nSup, -1);
        supChildCount.assign(nSup, 0);
        supValPtr.assign(nSup + 1, 0);
        totalLnnz = 0;
        for (int s = 0; s < nSup; ++s) {
            int w = supCol[s + 1] - supCol[s];
            int h = supRowPtr[s + 1] - supRowPtr[s];
            supValPtr[s + 1] = supValPtr[s] + static_cast<int64_t>(h) * w;
            totalLnnz += static_cast<int64_t>(h) * w - static_cast<int64_t>(w) * (w - 1) / 2;
            int p = parent[supCol[s + 1] - 1];
            if (p != -1) {
                int ps = colToSup[p];
                supParent[s] = ps;
                supChildCount[ps]++;
            }
        }

        // 7. Direct scatter map from CSC A.valuePtr() -> Lval (with on-the-fly scaling)
        scatterMap.clear();
        scatterMap.reserve(static_cast<size_t>(aNnz / 2 + n));
        for (int c = 0; c < n; ++c) {
            int nc = invPerm[c];
            for (int idx = aOuter[c]; idx < aOuter[c + 1]; ++idx) {
                int r = aInner[idx];
                if (r < c) continue;
                int nr = invPerm[r];
                int lo = nr < nc ? nr : nc;
                int hi = nr > nc ? nr : nc;
                int s = colToSup[lo];
                int localCol = lo - supCol[s];
                int h = supRowPtr[s + 1] - supRowPtr[s];
                const int* rBegin = supRows.data() + supRowPtr[s];
                const int* found = std::lower_bound(rBegin, rBegin + h, hi);
                int localRow = static_cast<int>(found - rBegin);
                int64_t lPos = supValPtr[s] + static_cast<int64_t>(localCol) * h + localRow;
                scatterMap.push_back({idx, r, c, lPos});
            }
        }
    }
};

struct Factor {
    Sparse matrix;
    std::shared_ptr<SupernodalPattern> pat;
    std::vector<double> Lval;
    Eigen::VectorXd D;
    Eigen::VectorXd scale;
    std::vector<int> fixed;
    std::vector<BoundaryTerm> boundary;

    bool factorize_numeric() {
        const SupernodalPattern& P = *pat;
        Lval.assign(static_cast<size_t>(P.supValPtr[P.nSup]), 0.0);
        D.resize(P.n);
        const double* aVal = matrix.valuePtr();
        const double* sc = scale.data();
        for (const auto& e : P.scatterMap) {
            Lval[static_cast<size_t>(e.lPos)] += aVal[e.aIdx] * sc[e.r] * sc[e.c];
        }

        const int nSup = P.nSup;
        if (nSup < 32 || P.n < 256 || pool_threads() <= 1) {
            // Fast single-threaded path (zero lock/queue overhead for small matrices)
            std::vector<double> wBuf, colAcc;
            std::vector<int> rowMap;
            for (int s = 0; s < nSup; ++s) {
                int c0 = P.supCol[s], w = P.supCol[s + 1] - c0;
                int r0 = P.supRowPtr[s], h = P.supRowPtr[s + 1] - r0, m = h - w;
                const int* rows = P.supRows.data() + r0;
                double* L = Lval.data() + P.supValPtr[s];
                for (int k = 0; k < w; ++k) {
                    double* colK = L + static_cast<int64_t>(k) * h;
                    double d = colK[k];
                    if (!std::isfinite(d) || d <= 1e-14) return false;
                    D[c0 + k] = d;
                    double invD = 1.0 / d;
                    for (int j = k + 1; j < w; ++j) {
                        double ljk = colK[j] * invD;
                        if (ljk != 0.0) vec_axpy_sub(h - j, L + static_cast<int64_t>(j) * h + j, colK + j, ljk);
                    }
                    if (h > k + 1) vec_scale(h - (k + 1), colK + k + 1, invD);
                }
                if (m > 0) {
                    if (static_cast<int>(wBuf.size()) < w * m) wBuf.resize(static_cast<size_t>(w) * m);
                    for (int k = 0; k < w; ++k) {
                        double dk = D[c0 + k];
                        const double* lk = L + static_cast<int64_t>(k) * h + w;
                        for (int p = 0; p < m; ++p) wBuf[static_cast<size_t>(p) * w + k] = dk * lk[p];
                    }
                    if (static_cast<int>(rowMap.size()) < m) rowMap.resize(m);
                    int p = 0;
                    while (p < m) {
                        int anc = P.colToSup[rows[w + p]];
                        int ancC0 = P.supCol[anc], ancC1 = P.supCol[anc + 1];
                        int pEnd = p + 1;
                        while (pEnd < m && rows[w + pEnd] < ancC1) ++pEnd;
                        int ancR0 = P.supRowPtr[anc], ancH = P.supRowPtr[anc + 1] - ancR0;
                        const int* ancRows = P.supRows.data() + ancR0;
                        int ap = 0;
                        for (int q = p; q < m; ++q) {
                            int target = rows[w + q];
                            while (ancRows[ap] < target) ++ap;
                            rowMap[q] = ap;
                        }
                        double* ancL = Lval.data() + P.supValPtr[anc];
                        int nCols = pEnd - p, nRows = m - p;
                        if (static_cast<int>(colAcc.size()) < nRows * nCols) colAcc.resize(static_cast<size_t>(nRows) * nCols);
                        std::fill(colAcc.begin(), colAcc.begin() + static_cast<size_t>(nRows) * nCols, 0.0);
                        for (int q = 0; q < nCols; ++q) {
                            double* accCol = colAcc.data() + static_cast<size_t>(q) * nRows;
                            const double* wCol = wBuf.data() + static_cast<size_t>(p + q) * w;
                            for (int k = 0; k < w; ++k) {
                                double wk = wCol[k];
                                if (wk == 0.0) continue;
                                const double* lk = L + static_cast<int64_t>(k) * h + w + p + q;
                                vec_fmadd(m - (p + q), accCol + q, lk, wk);
                            }
                        }
                        for (int q = 0; q < nCols; ++q) {
                            int ancLocalCol = rows[w + p + q] - ancC0;
                            double* dstCol = ancL + static_cast<int64_t>(ancLocalCol) * ancH;
                            const double* accCol = colAcc.data() + static_cast<size_t>(q) * nRows;
                            for (int r = q; r < nRows; ++r) dstCol[rowMap[p + r]] -= accCol[r];
                        }
                        p = pEnd;
                    }
                }
            }
            return true;
        }

        // Parallel supernodal elimination-tree factorization
        struct ParCtx {
            const SupernodalPattern* P;
            double* Lval;
            double* D;
            std::vector<std::atomic<int>> remChildren;
            std::vector<SRWLOCK> supLock;
            std::vector<int> queue;
            SRWLOCK qLock = SRWLOCK_INIT;
            CONDITION_VARIABLE qCv = CONDITION_VARIABLE_INIT;
            int doneSups = 0;
            std::atomic<int> failed{0};
            explicit ParCtx(int nSup) : remChildren(nSup), supLock(nSup) {}
        };
        ParCtx ctx(nSup);
        ctx.P = &P; ctx.Lval = Lval.data(); ctx.D = D.data();
        ctx.queue.reserve(nSup);
        for (int s = 0; s < nSup; ++s) {
            InitializeSRWLock(&ctx.supLock[s]);
            int nc = P.supChildCount[s];
            ctx.remChildren[s].store(nc, std::memory_order_relaxed);
            if (nc == 0) ctx.queue.push_back(s);
        }

        auto task = [](int, int, void* arg) {
            ParCtx& c = *static_cast<ParCtx*>(arg);
            const SupernodalPattern& P = *c.P;
            const int nSup = P.nSup;
            std::vector<double> wBuf, colAcc;
            std::vector<int> rowMap;
            for (;;) {
                int s = -1;
                AcquireSRWLockExclusive(&c.qLock);
                while (c.queue.empty() && c.doneSups < nSup && !c.failed.load(std::memory_order_relaxed))
                    SleepConditionVariableSRW(&c.qCv, &c.qLock, INFINITE, 0);
                if (!c.queue.empty() && !c.failed.load(std::memory_order_relaxed)) {
                    s = c.queue.back();
                    c.queue.pop_back();
                }
                ReleaseSRWLockExclusive(&c.qLock);
                if (s < 0) break;

                int c0 = P.supCol[s], w = P.supCol[s + 1] - c0;
                int r0 = P.supRowPtr[s], h = P.supRowPtr[s + 1] - r0, m = h - w;
                const int* rows = P.supRows.data() + r0;
                double* L = c.Lval + P.supValPtr[s];

                for (int k = 0; k < w; ++k) {
                    double* colK = L + static_cast<int64_t>(k) * h;
                    double d = colK[k];
                    if (!std::isfinite(d) || d <= 1e-14) {
                        c.failed.store(1, std::memory_order_relaxed);
                        AcquireSRWLockExclusive(&c.qLock);
                        WakeAllConditionVariable(&c.qCv);
                        ReleaseSRWLockExclusive(&c.qLock);
                        return;
                    }
                    c.D[c0 + k] = d;
                    double invD = 1.0 / d;
                    for (int j = k + 1; j < w; ++j) {
                        double ljk = colK[j] * invD;
                        if (ljk != 0.0) vec_axpy_sub(h - j, L + static_cast<int64_t>(j) * h + j, colK + j, ljk);
                    }
                    if (h > k + 1) vec_scale(h - (k + 1), colK + k + 1, invD);
                }

                if (m > 0) {
                    if (static_cast<int>(wBuf.size()) < w * m) wBuf.resize(static_cast<size_t>(w) * m);
                    for (int k = 0; k < w; ++k) {
                        double dk = c.D[c0 + k];
                        const double* lk = L + static_cast<int64_t>(k) * h + w;
                        for (int p = 0; p < m; ++p) wBuf[static_cast<size_t>(p) * w + k] = dk * lk[p];
                    }
                    if (static_cast<int>(rowMap.size()) < m) rowMap.resize(m);
                    int p = 0;
                    while (p < m) {
                        int anc = P.colToSup[rows[w + p]];
                        int ancC0 = P.supCol[anc], ancC1 = P.supCol[anc + 1];
                        int pEnd = p + 1;
                        while (pEnd < m && rows[w + pEnd] < ancC1) ++pEnd;
                        int ancR0 = P.supRowPtr[anc], ancH = P.supRowPtr[anc + 1] - ancR0;
                        const int* ancRows = P.supRows.data() + ancR0;
                        int ap = 0;
                        for (int q = p; q < m; ++q) {
                            int target = rows[w + q];
                            while (ancRows[ap] < target) ++ap;
                            rowMap[q] = ap;
                        }
                        double* ancL = c.Lval + P.supValPtr[anc];
                        int nCols = pEnd - p, nRows = m - p;
                        if (static_cast<int>(colAcc.size()) < nRows * nCols) colAcc.resize(static_cast<size_t>(nRows) * nCols);
                        std::fill(colAcc.begin(), colAcc.begin() + static_cast<size_t>(nRows) * nCols, 0.0);
                        for (int q = 0; q < nCols; ++q) {
                            double* accCol = colAcc.data() + static_cast<size_t>(q) * nRows;
                            const double* wCol = wBuf.data() + static_cast<size_t>(p + q) * w;
                            for (int k = 0; k < w; ++k) {
                                double wk = wCol[k];
                                if (wk == 0.0) continue;
                                const double* lk = L + static_cast<int64_t>(k) * h + w + p + q;
                                vec_fmadd(m - (p + q), accCol + q, lk, wk);
                            }
                        }
                        AcquireSRWLockExclusive(&c.supLock[anc]);
                        for (int q = 0; q < nCols; ++q) {
                            int ancLocalCol = rows[w + p + q] - ancC0;
                            double* dstCol = ancL + static_cast<int64_t>(ancLocalCol) * ancH;
                            const double* accCol = colAcc.data() + static_cast<size_t>(q) * nRows;
                            for (int r = q; r < nRows; ++r) dstCol[rowMap[p + r]] -= accCol[r];
                        }
                        ReleaseSRWLockExclusive(&c.supLock[anc]);
                        p = pEnd;
                    }
                }

                int ps = P.supParent[s];
                bool pushParent = false;
                if (ps != -1 && c.remChildren[ps].fetch_sub(1, std::memory_order_acq_rel) == 1) pushParent = true;
                AcquireSRWLockExclusive(&c.qLock);
                c.doneSups++;
                if (pushParent) c.queue.push_back(ps);
                if (pushParent || c.doneSups == nSup) WakeAllConditionVariable(&c.qCv);
                ReleaseSRWLockExclusive(&c.qLock);
            }
        };

        pool_run(0, task, &ctx);
        return ctx.failed.load() == 0;
    }

    Eigen::VectorXd solve_scaled(const Eigen::VectorXd& b) const {
        const SupernodalPattern& P = *pat;
        const int n = P.n;
        Eigen::VectorXd y(n);
        for (int i = 0; i < n; ++i) y[i] = b[P.perm[i]];
        for (int s = 0; s < P.nSup; ++s) {
            int c0 = P.supCol[s], w = P.supCol[s + 1] - c0;
            int r0 = P.supRowPtr[s], h = P.supRowPtr[s + 1] - r0;
            const int* rows = P.supRows.data() + r0;
            const double* L = Lval.data() + P.supValPtr[s];
            for (int k = 0; k < w; ++k) {
                double yk = y[c0 + k];
                if (yk == 0.0) continue;
                const double* colK = L + static_cast<int64_t>(k) * h;
                for (int r = k + 1; r < w; ++r) y[c0 + r] -= colK[r] * yk;
                for (int r = w; r < h; ++r) y[rows[r]] -= colK[r] * yk;
            }
        }
        for (int i = 0; i < n; ++i) y[i] /= D[i];
        for (int s = P.nSup - 1; s >= 0; --s) {
            int c0 = P.supCol[s], w = P.supCol[s + 1] - c0;
            int r0 = P.supRowPtr[s], h = P.supRowPtr[s + 1] - r0;
            const int* rows = P.supRows.data() + r0;
            const double* L = Lval.data() + P.supValPtr[s];
            for (int k = w - 1; k >= 0; --k) {
                double yk = y[c0 + k];
                const double* colK = L + static_cast<int64_t>(k) * h;
                for (int r = w; r < h; ++r) yk -= colK[r] * y[rows[r]];
                for (int r = k + 1; r < w; ++r) yk -= colK[r] * y[c0 + r];
                y[c0 + k] = yk;
            }
        }
        Eigen::VectorXd x(n);
        for (int i = 0; i < n; ++i) x[P.perm[i]] = y[i];
        return x;
    }
};

// Mapped band structure cache: avoids scanning the 209MB dense band array on every Newton step.
struct MappedBandCache {
    int64_t key = 0;
    int n = 0, bw = 0;
    std::vector<int> fixed;
    std::vector<int> rawScRow;
    std::vector<int> rawScCol;
    // Unique structural (row, colOffset) pairs in the upper band (colOffset >= 1).
    struct BandSlot { int row; int col; int offset; int cscPos1; int cscPos2; int boundIdx; };
    std::vector<BandSlot> slots;
    std::vector<int> diagCscPos; // size n
    std::vector<int> aOuter;
    std::vector<int> aInner;
    std::shared_ptr<SupernodalPattern> pat;
};

static std::mutex registryMutex;
static std::unordered_map<int64_t, std::unique_ptr<Factor>> registry;
static int64_t nextToken = 1;
static std::shared_ptr<SupernodalPattern> lastPattern;
static std::unique_ptr<MappedBandCache> lastMapped;
static int64_t nextSessionKey = 1;

static std::shared_ptr<SupernodalPattern> get_or_analyze(const Sparse& A) {
    std::shared_ptr<SupernodalPattern> cached;
    {
        std::lock_guard<std::mutex> guard(registryMutex);
        cached = lastPattern;
    }
    if (cached && cached->matches(A)) return cached;
    auto pat = std::make_shared<SupernodalPattern>();
    pat->analyze(A);
    {
        std::lock_guard<std::mutex> guard(registryMutex);
        lastPattern = pat;
    }
    return pat;
}

static int finalize_factor(std::unique_ptr<Factor>& f, double limitBytes,
                           Clock::time_point start, int64_t* token, double* metrics) {
    if (!f->pat) f->pat = get_or_analyze(f->matrix);
    double lnnz = static_cast<double>(f->pat->totalLnnz);
    double bytes = (2.0 * f->matrix.nonZeros() + lnnz) * (sizeof(double) + sizeof(int)) +
                   static_cast<double>(f->pat->n) * 128 + f->boundary.size() * sizeof(BoundaryTerm);
    if (bytes > limitBytes) return 7;
    if (!f->factorize_numeric()) return 3;
    if (!f->D.allFinite() || f->D.minCoeff() <= 1e-14) return 3;
    metrics[0] = f->D.minCoeff();
    metrics[1] = f->D.maxCoeff();
    metrics[2] = lnnz;
    metrics[3] = static_cast<double>(f->matrix.nonZeros());
    metrics[4] = std::chrono::duration<double>(Clock::now() - start).count();
    metrics[5] = bytes;
    std::lock_guard<std::mutex> guard(registryMutex);
    if (nextToken <= 0 || nextToken == INT64_MAX) return 100;
    *token = nextToken++;
    registry.emplace(*token, std::move(f));
    return 0;
}

#define API extern "C" __declspec(dllexport) int __stdcall
#define API_I64 extern "C" __declspec(dllexport) int64_t __stdcall

API sfs_abi() noexcept { return 0x10000; }

API_I64 sfs_next_session_key() noexcept {
    std::lock_guard<std::mutex> guard(registryMutex);
    if (nextSessionKey <= 0 || nextSessionKey == INT64_MAX) nextSessionKey = 1;
    return nextSessionKey++;
}

// VBA upper band a(row,offset), column-major. Exact Dirichlet elimination;
// no penalty diagonal, diagonal shift, entry dropping, or force-law changes.
API sfs_factor_band(int n, int bw, int ld, const double* band, const int* locked,
                    double limitBytes, int64_t* token, double* metrics) noexcept {
    if (!token || !metrics) return 100;
    *token = 0;
    if (n < 1 || n > 2000000 || bw < 0 || bw >= n || ld < n || !band || !locked ||
        !std::isfinite(limitBytes) || limitBytes <= 0) return 100;
    try {
        auto start = Clock::now();
        auto f = std::make_unique<Factor>();
        f->fixed.assign(locked, locked + n);
        f->scale.resize(n);
        std::vector<int> colCounts(n + 1, 1); // diagonal always present
        colCounts[0] = 0;
        for (int i = 0; i < n; ++i) {
            double d = locked[i] ? 1.0 : band[i];
            if (!std::isfinite(d) || d <= 0) return 2;
            f->scale[i] = 1.0 / std::sqrt(d);
            colCounts[i + 1] = 1;
        }
        // Pass 1: count nonzeros per column directly (avoids Triplet sorting)
        for (int j = 1; j <= bw; ++j) {
            const double* column = band + static_cast<int64_t>(j) * ld;
            int lim = n - j;
            for (int i = 0; i < lim; ++i) {
                double v = column[i];
                if (!std::isfinite(v)) return 2;
                if (v == 0.0) continue;
                int k = i + j;
                if (!locked[i] && !locked[k]) {
                    colCounts[i + 1]++;
                    colCounts[k + 1]++;
                }
            }
        }
        for (int i = 0; i < n; ++i) colCounts[i + 1] += colCounts[i];
        int nnz = colCounts[n];
        f->matrix.resize(n, n);
        f->matrix.reserve(nnz);
        int* outer = f->matrix.outerIndexPtr();
        std::memcpy(outer, colCounts.data(), static_cast<size_t>(n + 1) * sizeof(int));
        int* inner = f->matrix.innerIndexPtr();
        double* vals = f->matrix.valuePtr();
        // Fill columns in strictly sorted row order:
        // Upper triangle entries (r < c) come from j = bw..1, then diagonal (r == c),
        // then lower triangle (r > c) from j = 1..bw.
        // We track per-column write cursor and place upper/diag/lower in exact order.
        std::vector<int> cur(colCounts.begin(), colCounts.begin() + n);
        // Upper entries for column k = i + j (row i < k): iterate j = bw down to 1 so i = k - j increases!
        for (int j = bw; j >= 1; --j) {
            const double* column = band + static_cast<int64_t>(j) * ld;
            int lim = n - j;
            for (int i = 0; i < lim; ++i) {
                double v = column[i];
                if (v == 0.0) continue;
                int k = i + j;
                if (!locked[i] && !locked[k]) {
                    int pos = cur[k]++;
                    inner[pos] = i;
                    vals[pos] = v;
                } else if (!locked[i]) {
                    f->boundary.push_back({i, k, v});
                } else if (!locked[k]) {
                    f->boundary.push_back({k, i, v});
                }
            }
        }
        // Diagonal entries (row == col)
        for (int i = 0; i < n; ++i) {
            int pos = cur[i]++;
            inner[pos] = i;
            vals[pos] = locked[i] ? 1.0 : band[i];
        }
        // Lower entries for column i (row k = i + j > i): iterate j = 1 up to bw so k increases!
        for (int j = 1; j <= bw; ++j) {
            const double* column = band + static_cast<int64_t>(j) * ld;
            int lim = n - j;
            for (int i = 0; i < lim; ++i) {
                double v = column[i];
                if (v == 0.0) continue;
                int k = i + j;
                if (!locked[i] && !locked[k]) {
                    int pos = cur[i]++;
                    inner[pos] = k;
                    vals[pos] = v;
                }
            }
        }
        return finalize_factor(f, limitBytes, start, token, metrics);
    } catch (const std::bad_alloc&) { return 7; }
      catch (...) { return 100; }
}

// Fast-path mapped band factorization: uses the FEM structural scatter list
// (scRow, scCol) to read ONLY structural nonzeros from `band` without scanning
// the entire n * bw dense band array, and reuses the cached symbolic pattern.
API sfs_factor_band_mapped(int n, int bw, int ld, const double* band, const int* locked,
                           int nScatter, const int* scRow, const int* scCol,
                           int64_t patternKey, double limitBytes, int64_t* token, double* metrics) noexcept {
    if (!token || !metrics) return 100;
    *token = 0;
    if (n < 1 || n > 2000000 || bw < 0 || bw >= n || ld < n || !band || !locked ||
        nScatter < 1 || !scRow || !scCol || patternKey == 0 ||
        !std::isfinite(limitBytes) || limitBytes <= 0) return 100;
    try {
        auto start = Clock::now();
        std::unique_ptr<MappedBandCache> cache;
        bool cacheHit = false;
        {
            std::lock_guard<std::mutex> guard(registryMutex);
            if (lastMapped && lastMapped->key == patternKey &&
                lastMapped->n == n && lastMapped->bw == bw &&
                static_cast<int>(lastMapped->fixed.size()) == n &&
                static_cast<int>(lastMapped->rawScRow.size()) == nScatter &&
                static_cast<int>(lastMapped->rawScCol.size()) == nScatter &&
                std::memcmp(lastMapped->fixed.data(), locked, static_cast<size_t>(n) * sizeof(int)) == 0 &&
                std::memcmp(lastMapped->rawScRow.data(), scRow, static_cast<size_t>(nScatter) * sizeof(int)) == 0 &&
                std::memcmp(lastMapped->rawScCol.data(), scCol, static_cast<size_t>(nScatter) * sizeof(int)) == 0) {
                cache = std::move(lastMapped);
                cacheHit = true;
            }
        }

        if (!cacheHit) {
            cache = std::make_unique<MappedBandCache>();
            cache->key = patternKey;
            cache->n = n;
            cache->bw = bw;
            cache->fixed.assign(locked, locked + n);
            cache->rawScRow.assign(scRow, scRow + nScatter);
            cache->rawScCol.assign(scCol, scCol + nScatter);
            // Collect unique structural upper-band (row, offset >= 1) pairs from scRow/scCol
            std::vector<uint64_t> pairs;
            pairs.reserve(static_cast<size_t>(nScatter));
            for (int s = 0; s < nScatter; ++s) {
                int r = scRow[s], off = scCol[s];
                if (r < 0 || r >= n || off < 0 || off > bw || r + off >= n) return 100;
                if (off == 0) continue;
                pairs.push_back((static_cast<uint64_t>(r) << 32) | static_cast<uint64_t>(off));
            }
            std::sort(pairs.begin(), pairs.end());
            pairs.erase(std::unique(pairs.begin(), pairs.end()), pairs.end());

            // Build structural CSC counts
            std::vector<int> colCounts(n + 1, 0);
            for (int i = 0; i < n; ++i) colCounts[i + 1] = 1; // diag
            int boundCount = 0;
            for (uint64_t pk : pairs) {
                int i = static_cast<int>(pk >> 32);
                int off = static_cast<int>(pk & 0xFFFFFFFFULL);
                int k = i + off;
                if (!locked[i] && !locked[k]) {
                    colCounts[i + 1]++;
                    colCounts[k + 1]++;
                } else if (!locked[i] || !locked[k]) {
                    boundCount++;
                }
            }
            for (int i = 0; i < n; ++i) colCounts[i + 1] += colCounts[i];
            int nnz = colCounts[n];
            cache->aOuter = colCounts;
            cache->aInner.resize(nnz);
            cache->diagCscPos.resize(n);
            // Build temporary per-column lists (sorted)
            std::vector<int> cur(colCounts.begin(), colCounts.begin() + n);
            // For each column, store (row, slotIdx, which): simpler: build CSC via Eigen or direct sorted fill!
            // pairs is sorted by (i ascending, off ascending) => for column i, lower entries k = i+off are ascending!
            // For column k, upper entries i < k are ALSO ascending because i increases in `pairs`!
            // So do 3 passes over `pairs`: 1) upper entries into col k (ascending i), 2) diag into col i, 3) lower entries into col i (ascending k)!
            cache->slots.resize(pairs.size());
            int bIdx = 0;
            for (size_t idx = 0; idx < pairs.size(); ++idx) {
                int i = static_cast<int>(pairs[idx] >> 32);
                int off = static_cast<int>(pairs[idx] & 0xFFFFFFFFULL);
                int k = i + off;
                cache->slots[idx] = {i, k, off, -1, -1, -1};
                if (!locked[i] && !locked[k]) {
                    int p1 = cur[k]++;
                    cache->aInner[p1] = i;
                    cache->slots[idx].cscPos1 = p1;
                } else if (!locked[i] || !locked[k]) {
                    cache->slots[idx].boundIdx = bIdx++;
                }
            }
            for (int i = 0; i < n; ++i) {
                int pd = cur[i]++;
                cache->aInner[pd] = i;
                cache->diagCscPos[i] = pd;
            }
            for (size_t idx = 0; idx < pairs.size(); ++idx) {
                auto& sl = cache->slots[idx];
                if (sl.cscPos1 >= 0) {
                    int p2 = cur[sl.row]++;
                    cache->aInner[p2] = sl.col;
                    sl.cscPos2 = p2;
                }
            }
            // Analyze pattern once!
            Sparse tmpA(n, n);
            tmpA.reserve(nnz);
            std::memcpy(tmpA.outerIndexPtr(), cache->aOuter.data(), static_cast<size_t>(n + 1) * sizeof(int));
            std::memcpy(tmpA.innerIndexPtr(), cache->aInner.data(), static_cast<size_t>(nnz) * sizeof(int));
            std::fill(tmpA.valuePtr(), tmpA.valuePtr() + nnz, 1.0);
            cache->pat = std::make_shared<SupernodalPattern>();
            cache->pat->analyze(tmpA);
        }

        // Populate Factor directly from cached slots (ZERO dense band scan, ZERO analyzePattern!)
        auto f = std::make_unique<Factor>();
        f->fixed = cache->fixed;
        f->scale.resize(n);
        int nnz = cache->aOuter[n];
        f->matrix.resize(n, n);
        f->matrix.reserve(nnz);
        std::memcpy(f->matrix.outerIndexPtr(), cache->aOuter.data(), static_cast<size_t>(n + 1) * sizeof(int));
        std::memcpy(f->matrix.innerIndexPtr(), cache->aInner.data(), static_cast<size_t>(nnz) * sizeof(int));
        double* vals = f->matrix.valuePtr();
        for (int i = 0; i < n; ++i) {
            double d = locked[i] ? 1.0 : band[i];
            if (!std::isfinite(d) || d <= 0) {
                std::lock_guard<std::mutex> guard(registryMutex);
                lastMapped = std::move(cache);
                return 2;
            }
            f->scale[i] = 1.0 / std::sqrt(d);
            vals[cache->diagCscPos[i]] = d;
        }
        f->boundary.reserve(2048);
        for (const auto& sl : cache->slots) {
            double v = band[sl.row + static_cast<int64_t>(sl.offset) * ld];
            if (!std::isfinite(v)) {
                std::lock_guard<std::mutex> guard(registryMutex);
                lastMapped = std::move(cache);
                return 2;
            }
            if (sl.cscPos1 >= 0) {
                vals[sl.cscPos1] = v;
                vals[sl.cscPos2] = v;
            } else if (v != 0.0) {
                if (!locked[sl.row]) f->boundary.push_back({sl.row, sl.col, v});
                else if (!locked[sl.col]) f->boundary.push_back({sl.col, sl.row, v});
            }
        }
        f->pat = cache->pat;
        int rc = finalize_factor(f, limitBytes, start, token, metrics);
        {
            std::lock_guard<std::mutex> guard(registryMutex);
            lastMapped = std::move(cache);
        }
        return rc;
    } catch (const std::bad_alloc&) { return 7; }
      catch (...) { return 100; }
}

// Element-assembled SPD sparse factorization for GWSeepSolve (mLocal=8) and
// FSFlowSolve (mLocal=4). Replaces pure-VBA Jacobi-PCG with exact sparse LDLT.
// blocks: VBA 3D column-major (0..mLocal-1, 0..mLocal-1, 0..ne-1)
// mapping: VBA 2D column-major (0..mLocal-1, 0..ne-1), negative = skip
// activeMask: optional (0..ne-1), element included iff activeMask == nullptr || activeMask[e] > 0
API sfs_factor_elements_spd(int n, int ne, int mLocal, const double* blocks, const int* mapping,
                            const double* activeMask, const int* locked, double limitBytes,
                            int64_t* token, double* metrics) noexcept {
    if (!token || !metrics) return 100;
    *token = 0;
    if (n < 1 || n > 2000000 || ne < 1 || mLocal < 1 || mLocal > 16 ||
        !blocks || !mapping || !locked || !std::isfinite(limitBytes) || limitBytes <= 0) return 100;
    try {
        auto start = Clock::now();
        auto f = std::make_unique<Factor>();
        f->fixed.assign(locked, locked + n);
        std::vector<double> diag(n, 0.0);
        std::vector<Eigen::Triplet<double>> entries;
        entries.reserve(static_cast<size_t>(ne) * mLocal * mLocal);
        const int64_t blockStride = static_cast<int64_t>(mLocal) * mLocal;
        for (int e = 0; e < ne; ++e) {
            if (activeMask) {
                double am = activeMask[e];
                if (!std::isfinite(am)) return 2;
                if (am <= 0.0) continue;
            }
            const int* mapE = mapping + static_cast<int64_t>(e) * mLocal;
            const double* blkE = blocks + static_cast<int64_t>(e) * blockStride;
            for (int b = 0; b < mLocal; ++b) {
                int col = mapE[b];
                if (col < 0) continue;
                if (col >= n) return 100;
                for (int a = 0; a < mLocal; ++a) {
                    int row = mapE[a];
                    if (row < 0) continue;
                    if (row >= n) return 100;
                    double v = blkE[a + b * mLocal];
                    if (!std::isfinite(v)) return 2;
                    if (v == 0.0) continue;
                    if (row == col) {
                        if (!locked[row]) diag[row] += v;
                    } else if (!locked[row] && !locked[col]) {
                        entries.emplace_back(row, col, v);
                    } else if (!locked[row] && locked[col]) {
                        f->boundary.push_back({row, col, v});
                    }
                }
            }
        }
        f->scale.resize(n);
        for (int i = 0; i < n; ++i) {
            double d = locked[i] ? 1.0 : diag[i];
            if (!std::isfinite(d) || d <= 0.0) return 2;
            f->scale[i] = 1.0 / std::sqrt(d);
            entries.emplace_back(i, i, d);
        }
        f->matrix.resize(n, n);
        f->matrix.setFromTriplets(entries.begin(), entries.end());
        entries.clear();
        entries.shrink_to_fit();
        return finalize_factor(f, limitBytes, start, token, metrics);
    } catch (const std::bad_alloc&) { return 7; }
      catch (...) { return 100; }
}

API sfs_solve(int64_t token, int n, const double* rhs, const double* prescribed,
              double tolerance, double* result, double* metrics) noexcept {
    if (!rhs || !prescribed || !result || !metrics || !std::isfinite(tolerance) || tolerance <= 0) return 100;
    try {
        std::lock_guard<std::mutex> guard(registryMutex);
        auto found = registry.find(token);
        if (found == registry.end() || found->second->matrix.rows() != n) return 4;
        auto start = Clock::now(); auto& f = *found->second;
        Eigen::VectorXd b(n);
        for (int i = 0; i < n; ++i) {
            if (!std::isfinite(rhs[i]) || !std::isfinite(prescribed[i])) return 2;
            b[i] = f.fixed[i] ? prescribed[i] : rhs[i];
        }
        for (const auto& term : f.boundary) b[term.row] -= term.value * prescribed[term.fixed];
        if (!b.allFinite()) return 2;
        Eigen::VectorXd x = f.scale.cwiseProduct(f.solve_scaled(f.scale.cwiseProduct(b)));
        if (!x.allFinite()) return 5;
        double norm = b.norm(), relative = 0;
        // Iterative refinement checks the actual eliminated, unscaled matrix.
        for (int step = 0; step <= 4; ++step) {
            Eigen::VectorXd r = b - f.matrix * x;
            relative = r.norm() / (norm > 0 ? norm : 1.0);
            if (!std::isfinite(relative)) return 5;
            if (relative <= tolerance || step == 4) break;
            x += f.scale.cwiseProduct(f.solve_scaled(f.scale.cwiseProduct(r)));
            if (!x.allFinite()) return 5;
        }
        metrics[6] = relative;
        metrics[7] = std::chrono::duration<double>(Clock::now() - start).count();
        if (relative > tolerance) return 5;
        Eigen::Map<Eigen::VectorXd>(result, n) = x;
        return 0;
    } catch (const std::bad_alloc&) { return 7; }
      catch (...) { return 100; }
}

API sfs_release(int64_t token) noexcept {
    try { std::lock_guard<std::mutex> guard(registryMutex); registry.erase(token); return 0; }
    catch (...) { return 100; }
}
