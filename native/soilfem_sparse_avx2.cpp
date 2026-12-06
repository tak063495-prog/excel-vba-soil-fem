// AVX2/FMA double-precision kernels for soilfem_sparse_x64.dll.
// Compiled separately with /arch:AVX2; called only after CPUID + XGETBV check.
// Wrapper: Apache-2.0.
#include <immintrin.h>

extern "C" {

void sfs_avx2_axpy_sub(int len, double* dst, const double* src, double scale) noexcept {
    int i = 0;
    const __m256d sv = _mm256_set1_pd(scale);
    for (; i + 8 <= len; i += 8) {
        _mm256_storeu_pd(dst + i, _mm256_fnmadd_pd(sv, _mm256_loadu_pd(src + i), _mm256_loadu_pd(dst + i)));
        _mm256_storeu_pd(dst + i + 4, _mm256_fnmadd_pd(sv, _mm256_loadu_pd(src + i + 4), _mm256_loadu_pd(dst + i + 4)));
    }
    for (; i + 4 <= len; i += 4)
        _mm256_storeu_pd(dst + i, _mm256_fnmadd_pd(sv, _mm256_loadu_pd(src + i), _mm256_loadu_pd(dst + i)));
    for (; i < len; ++i) dst[i] -= scale * src[i];
}

void sfs_avx2_fmadd(int len, double* dst, const double* src, double scale) noexcept {
    int i = 0;
    const __m256d sv = _mm256_set1_pd(scale);
    for (; i + 8 <= len; i += 8) {
        _mm256_storeu_pd(dst + i, _mm256_fmadd_pd(sv, _mm256_loadu_pd(src + i), _mm256_loadu_pd(dst + i)));
        _mm256_storeu_pd(dst + i + 4, _mm256_fmadd_pd(sv, _mm256_loadu_pd(src + i + 4), _mm256_loadu_pd(dst + i + 4)));
    }
    for (; i + 4 <= len; i += 4)
        _mm256_storeu_pd(dst + i, _mm256_fmadd_pd(sv, _mm256_loadu_pd(src + i), _mm256_loadu_pd(dst + i)));
    for (; i < len; ++i) dst[i] += scale * src[i];
}

void sfs_avx2_scale(int len, double* dst, double scale) noexcept {
    int i = 0;
    const __m256d sv = _mm256_set1_pd(scale);
    for (; i + 8 <= len; i += 8) {
        _mm256_storeu_pd(dst + i, _mm256_mul_pd(_mm256_loadu_pd(dst + i), sv));
        _mm256_storeu_pd(dst + i + 4, _mm256_mul_pd(_mm256_loadu_pd(dst + i + 4), sv));
    }
    for (; i + 4 <= len; i += 4)
        _mm256_storeu_pd(dst + i, _mm256_mul_pd(_mm256_loadu_pd(dst + i), sv));
    for (; i < len; ++i) dst[i] *= scale;
}

}
