#ifndef SFN_POOL_H
#define SFN_POOL_H
#include <stdint.h>

typedef void (*sfn_task_fn)(int32_t tid, int32_t nthreads, void *ctx);

/* Returns the active worker thread count (1..SFN_MAX_THREADS). */
int32_t sfn_pool_threads(void);

/* Executes fn(tid, nthreads, ctx) for tid = 0..nthreads-1.
 * When sync_x87 != 0, every worker loads the caller's exact x87 control word
 * before invoking fn, preserving bit-identical x87 rounding across threads. */
void sfn_pool_run(int32_t max_threads, int32_t sync_x87, sfn_task_fn fn, void *ctx);

#endif
