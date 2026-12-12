/* Test-only translation unit. Use the actual material code and a deterministic
 * four-lane scheduler, with a 10000 tick dispatch penalty per pool launch. */
#include <windows.h>
#include <stdint.h>

static int64_t ticks;
static int32_t launches;
static BOOL WINAPI test_counter(LARGE_INTEGER *stamp) {
  stamp->QuadPart = ticks;
  ticks += 256;
  return TRUE;
}
#define QueryPerformanceCounter test_counter
#include "../../native/soilfem_mat.c"

int32_t sfn_pool_threads(void) { return 4; }

void sfn_pool_run(int32_t nt, int32_t sync_x87,
                  void (*fn)(int32_t, int32_t, void *), void *ctx) {
  ++launches;
  ticks += 10000;
  for (int32_t i = nt - 1; i >= 0; --i) fn(i, nt, ctx);
}

__declspec(dllexport) int32_t test_take_launches(void) {
  int32_t n = launches;
  launches = 0;
  return n;
}
