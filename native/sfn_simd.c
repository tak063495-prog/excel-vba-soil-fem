/* Compiled separately with /arch:AVX2; entered only after CPUID + XGETBV.
 * No fast-math: NaN/Inf checks in the caller remain effective. */
#include <immintrin.h>
#include "sfn_simd.h"
static __m256d load4(const double *p, int64_t step) {
    if (step == 1) return _mm256_loadu_pd(p);
    return _mm256_set_pd(p[3 * step], p[2 * step], p[step], p[0]);
}
void sfv_axpy(int64_t n, double *y, const double *x, double s) {
    int64_t i = 0;
    const __m256d v = _mm256_set1_pd(s);
    for (; i + 8 <= n; i += 8) {
        _mm256_storeu_pd(y + i, _mm256_fnmadd_pd(v, _mm256_loadu_pd(x + i), _mm256_loadu_pd(y + i)));
        _mm256_storeu_pd(y + i + 4, _mm256_fnmadd_pd(v, _mm256_loadu_pd(x + i + 4), _mm256_loadu_pd(y + i + 4)));
    }
    for (; i + 4 <= n; i += 4)
        _mm256_storeu_pd(y + i, _mm256_fnmadd_pd(v, _mm256_loadu_pd(x + i), _mm256_loadu_pd(y + i)));
    for (; i < n; i++)
        _mm_store_sd(y + i, _mm_fnmadd_sd(_mm_set_sd(s), _mm_load_sd(x + i), _mm_load_sd(y + i)));
}
double sfv_dot(int64_t n, const double *a, int64_t as, const double *b, int64_t bs) {
    int64_t i = 0; double t[4], sum;
    __m256d acc = _mm256_setzero_pd();
    as /= 8; bs /= 8;
    for (; i + 4 <= n; i += 4)
        acc = _mm256_fmadd_pd(load4(a + i * as, as), load4(b + i * bs, bs), acc);
    _mm256_storeu_pd(t, acc); sum = (t[0] + t[1]) + (t[2] + t[3]);
    for (; i < n; i++) sum += a[i * as] * b[i * bs];
    return sum;
}
/* Register-blocked AVX2/FMA trailing-row update:
 *   row[t] -= sum_{p=0..kb-1} lvals[p] * urows[p][t]  for t = 0..len-1.
 * Keeps 12 doubles (3 YMM registers) live across all kb pivot rows, slashing
 * memory traffic by kb x while preserving exact IEEE-754 double + FMA. */
void sfv_panel_update_row(int64_t len, double *row, int32_t kb,
                          const double *lvals, const double *const *urows) {
    int64_t t = 0;
    int32_t p;
    for (; t + 12 <= len; t += 12) {
        __m256d a0 = _mm256_loadu_pd(row + t);
        __m256d a1 = _mm256_loadu_pd(row + t + 4);
        __m256d a2 = _mm256_loadu_pd(row + t + 8);
        for (p = 0; p < kb; ++p) {
            __m256d lv = _mm256_set1_pd(lvals[p]);
            const double *u = urows[p] + t;
            a0 = _mm256_fnmadd_pd(lv, _mm256_loadu_pd(u), a0);
            a1 = _mm256_fnmadd_pd(lv, _mm256_loadu_pd(u + 4), a1);
            a2 = _mm256_fnmadd_pd(lv, _mm256_loadu_pd(u + 8), a2);
        }
        _mm256_storeu_pd(row + t, a0);
        _mm256_storeu_pd(row + t + 4, a1);
        _mm256_storeu_pd(row + t + 8, a2);
    }
    for (; t + 4 <= len; t += 4) {
        __m256d a0 = _mm256_loadu_pd(row + t);
        for (p = 0; p < kb; ++p) {
            __m256d lv = _mm256_set1_pd(lvals[p]);
            a0 = _mm256_fnmadd_pd(lv, _mm256_loadu_pd(urows[p] + t), a0);
        }
        _mm256_storeu_pd(row + t, a0);
    }
    for (; t < len; ++t) {
        double a0 = row[t];
        for (p = 0; p < kb; ++p) {
            __m128d r = _mm_fnmadd_sd(_mm_set_sd(lvals[p]), _mm_load_sd(urows[p] + t), _mm_set_sd(a0));
            _mm_store_sd(&a0, r);
        }
        row[t] = a0;
    }
}
