# Strict VBA band arithmetic

`soilfem_band_fast_x64.dll` is an optional 64-bit Excel backend for the existing
packed symmetric band factorization and solve. Put it beside the workbook and
import `FEMBandFast.bas` together with the updated `FEMNative.bas`. Source import
tools must use the updated `src/vba/modules.json`.

Build with Zig 0.14.1: `python build.py --zig path/to/zig.exe`. The supplied PE has
no imported runtime libraries and does not require AVX. Compiler reassociation,
fast math, reciprocal transformations and FMA contraction are disabled.

VBA evaluates compound expressions with extended intermediates on the tested
64-bit Excel. Every original VBA assignment is explicitly rounded back to Double;
using ordinary SSE2 `double` expressions alone produced different low bits. The
loader checks the ABI, exports, full loaded path and arithmetic probes before use.

The operation order, pivot threshold, pivot rejection index and RHS mutation
match the VBA routines. Missing/invalid DLLs, 32-bit Excel and an incompatible
arithmetic probe use the existing backend. A numeric pivot rejection is returned
to the existing solver, never hidden by fallback. `NATIVE_DLL=OFF` disables it.
It changes no material, load, step, Newton or SRM acceptance settings.

Phase 8 trims only exact trailing zeros in each pivot row and skips updates
with a zero multiplier. It retains the original stride, rejection index and
x87 rounding sequence for the remaining entries. With both DLLs installed,
select `NATIVE_PRECISION=STRICT` to run this path. AUTO normally uses the
combined DLL's SIMD factorization. Check the actual `band_fast` factor and
solve counts in `perf_summary.txt`. The Excel comparison now covers 117
cases including wide and sparse bands and a rejected sixth pivot. See
[Phase 8](../../docs/PERF_PHASE8_SRM.md) for the reproduction commands.

Earlier verification on the supplied 1m model and 70 kernel cases is recorded in
`docs/20261127_issue_audit.md`. Exact equality is evidence for the tested inputs,
not a guarantee about untested platforms. The arithmetic probe disables this
backend where its basic arithmetic does not match Excel.
