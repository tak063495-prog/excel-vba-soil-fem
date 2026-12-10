/* Lightweight persistent Win32 thread pool for soilfem_native_x64.dll.
 * Hybrid spin + SRW condition variable: sub-microsecond wakeup during active
 * factorization bursts, zero CPU usage when Excel is idle.
 * Each worker owns an isolated 64-byte-aligned dispatch slot (gen/fn/ctx/done)
 * so non-participating workers never observe generations they do not join and
 * completion is tracked per worker without double-counting across thread-count
 * changes.
 * SPDX-License-Identifier: Apache-2.0 */
#define WIN32_LEAN_AND_MEAN
#include <windows.h>
#include <intrin.h>
#include <stdint.h>
#include "sfn_pool.h"

extern void sfa_get_cw(uint16_t *out);
extern void sfa_set_cw(uint16_t cw);

#define SFN_MAX_THREADS 16
#define SFN_SPIN_ITERS 6000

typedef struct {
    volatile LONG gen;
    volatile LONG done;
    sfn_task_fn fn;
    void *ctx;
    int32_t active_threads;
    int32_t sync_x87;
    uint16_t caller_cw;
    uint8_t pad[30]; /* 64-byte cache-line isolation, zero false sharing */
} sfn_worker_slot_t;

static SRWLOCK g_api_lock = SRWLOCK_INIT;
static SRWLOCK g_cv_lock = SRWLOCK_INIT;
static CONDITION_VARIABLE g_cv = CONDITION_VARIABLE_INIT;

static volatile LONG g_initialized = 0;
static int32_t g_num_threads = 1;
static int32_t g_user_threads = 0; /* 0 = auto */

static volatile LONG g_sleeping = 0;
static volatile LONG g_shutdown = 0;
static sfn_worker_slot_t g_slots[SFN_MAX_THREADS];

#ifdef SFN_POOL_TEST
/* Regression-build instrumentation; absent from production DLLs. */
static volatile LONG g_test_sync_runs = 0;
__declspec(dllexport) int32_t __stdcall sfn_test_sync_runs(void) {
    return (int32_t)_InterlockedCompareExchange(&g_test_sync_runs, 0, 0);
}
#endif

static DWORD WINAPI worker_main(LPVOID arg) {
    int32_t tid = (int32_t)(intptr_t)arg;
    sfn_worker_slot_t *slot = &g_slots[tid];
    LONG seen_gen = 0;
    while (_InterlockedCompareExchange(&g_shutdown, 0, 0) == 0) {
        LONG cur_gen = _InterlockedCompareExchange(&slot->gen, 0, 0);
        if (cur_gen == seen_gen) {
            int spin;
            for (spin = 0; spin < SFN_SPIN_ITERS; ++spin) {
                _mm_pause();
                cur_gen = _InterlockedCompareExchange(&slot->gen, 0, 0);
                if (cur_gen != seen_gen) break;
            }
            if (cur_gen == seen_gen) {
                AcquireSRWLockExclusive(&g_cv_lock);
                _InterlockedIncrement(&g_sleeping);
                while ((cur_gen = _InterlockedCompareExchange(&slot->gen, 0, 0)) == seen_gen &&
                       _InterlockedCompareExchange(&g_shutdown, 0, 0) == 0) {
                    SleepConditionVariableSRW(&g_cv, &g_cv_lock, INFINITE, 0);
                }
                _InterlockedDecrement(&g_sleeping);
                ReleaseSRWLockExclusive(&g_cv_lock);
                if (cur_gen == seen_gen) continue;
            }
        }
        seen_gen = cur_gen;
        {
            sfn_task_fn fn = slot->fn;
            void *ctx = slot->ctx;
            int32_t active = slot->active_threads;
            int32_t sync_x87 = slot->sync_x87;
            uint16_t caller_cw = slot->caller_cw;
            uint16_t saved_cw = 0;
            if (sync_x87) {
                sfa_get_cw(&saved_cw);
                sfa_set_cw(caller_cw);
            }
            fn(tid, active, ctx);
            if (sync_x87) {
                sfa_set_cw(saved_cw);
            }
            _InterlockedExchange(&slot->done, 1);
        }
    }
    return 0;
}

static int32_t detect_default_threads(void) {
    SYSTEM_INFO si;
    int32_t n;
    GetSystemInfo(&si);
    n = (int32_t)si.dwNumberOfProcessors;
    /* Cap default auto threads at 8 (sweet spot for memory-bound band/FEM). */
    if (n > 8) n = 8;
    if (n < 1) n = 1;
    return n;
}

static void ensure_pool(void) {
    int32_t target, i;
    if (_InterlockedCompareExchange(&g_initialized, 0, 0) != 0) return;
    AcquireSRWLockExclusive(&g_api_lock);
    if (g_initialized == 0) {
        target = detect_default_threads();
        if (target > SFN_MAX_THREADS) target = SFN_MAX_THREADS;
        g_num_threads = 1;
        for (i = 1; i < target; ++i) {
            HANDLE h = CreateThread(NULL, 0, worker_main, (LPVOID)(intptr_t)i, 0, NULL);
            if (h) {
                CloseHandle(h);
                g_num_threads = i + 1;
            } else {
                break;
            }
        }
        _InterlockedExchange(&g_initialized, 1);
    }
    ReleaseSRWLockExclusive(&g_api_lock);
}

int32_t sfn_pool_threads(void) {
    int32_t n;
    ensure_pool();
    n = g_user_threads > 0 ? g_user_threads : g_num_threads;
    if (n > g_num_threads) n = g_num_threads;
    if (n < 1) n = 1;
    return n;
}

__declspec(dllexport) int32_t __stdcall sfn_set_threads(int32_t n) {
    if (n < 0 || n > SFN_MAX_THREADS) return 100;
    ensure_pool();
    AcquireSRWLockExclusive(&g_api_lock);
    g_user_threads = n;
    ReleaseSRWLockExclusive(&g_api_lock);
    return 0;
}

__declspec(dllexport) int32_t __stdcall sfn_get_threads(void) {
    return sfn_pool_threads();
}

void sfn_pool_run(int32_t max_threads, int32_t sync_x87, sfn_task_fn fn, void *ctx) {
    int32_t n, i;
    uint16_t caller_cw = 0x027Fu;
    if (!fn) return;
    n = sfn_pool_threads();
    if (max_threads > 0 && max_threads < n) n = max_threads;
    if (n <= 1) {
        fn(0, 1, ctx);
        return;
    }
    AcquireSRWLockExclusive(&g_api_lock);
    if (sync_x87) sfa_get_cw(&caller_cw);
#ifdef SFN_POOL_TEST
    if (sync_x87) _InterlockedIncrement(&g_test_sync_runs);
#endif
    for (i = 1; i < n; ++i) {
        sfn_worker_slot_t *slot = &g_slots[i];
        slot->fn = fn;
        slot->ctx = ctx;
        slot->active_threads = n;
        slot->sync_x87 = sync_x87;
        slot->caller_cw = caller_cw;
        _InterlockedExchange(&slot->done, 0);
        _InterlockedIncrement(&slot->gen);
    }
    if (_InterlockedCompareExchange(&g_sleeping, 0, 0) > 0) {
        AcquireSRWLockExclusive(&g_cv_lock);
        WakeAllConditionVariable(&g_cv);
        ReleaseSRWLockExclusive(&g_cv_lock);
    }
    fn(0, n, ctx);
    for (i = 1; i < n; ++i) {
        int spin = 0;
        while (_InterlockedCompareExchange(&g_slots[i].done, 0, 0) == 0) {
            _mm_pause();
            if (++spin > 20000) {
                SwitchToThread();
                spin = 0;
            }
        }
    }
    ReleaseSRWLockExclusive(&g_api_lock);
}
