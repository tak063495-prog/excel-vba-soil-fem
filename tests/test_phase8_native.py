"""Regression and microbenchmark for the strict band DLL.

The reference is the previous checked-in DLL.  Inputs are deterministic and
cover dense, sparse, wide-band and pivot-rejection cases.  Factor and solve
outputs must remain byte-identical.
"""
from __future__ import annotations

import ctypes
import os
import random
from statistics import median
import time
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
DLL = ROOT / "native" / "strict_band" / "soilfem_band_fast_x64.dll"


def load(path: Path):
    lib = ctypes.WinDLL(str(path))
    lib.sfbs_factor.argtypes = [
        ctypes.c_int32, ctypes.c_int32, ctypes.c_int32,
        ctypes.POINTER(ctypes.c_double), ctypes.POINTER(ctypes.c_double),
        ctypes.POINTER(ctypes.c_double), ctypes.c_double,
        ctypes.POINTER(ctypes.c_int32),
    ]
    lib.sfbs_factor.restype = ctypes.c_int32
    lib.sfbs_solve.argtypes = [
        ctypes.c_int32, ctypes.c_int32, ctypes.POINTER(ctypes.c_double),
        ctypes.POINTER(ctypes.c_double), ctypes.POINTER(ctypes.c_double),
        ctypes.c_double, ctypes.POINTER(ctypes.c_int32),
    ]
    lib.sfbs_solve.restype = ctypes.c_int32
    return lib


def run_factor(lib, n, bw, values, tol=1e-12):
    ld = n
    band = (ctypes.c_double * (ld * (bw + 1)))()
    for i, x in enumerate(values):
        band[i] = x[0]
        for j in range(1, bw + 1):
            band[i + ld * j] = x[j]
    packed = (ctypes.c_double * (n * (bw + 1)))()
    akj = (ctypes.c_double * (bw + 1))()
    fail = ctypes.c_int32(-99)
    rc = lib.sfbs_factor(n, bw, ld, band, packed, akj, tol, ctypes.byref(fail))
    return rc, fail.value, bytes(packed)


def main():
    assert DLL.exists(), DLL
    default = ROOT / "workbook/perf_20261212/DLL/soilfem_band_fast_x64.dll"
    old = Path(os.environ.get("PHASE8_OLD_DLL", default))
    assert old.read_bytes() != DLL.read_bytes(), "expected pre-Phase 8 reference"
    ref, new = load(old), load(DLL)
    rng = random.Random(8128)
    cases = []
    for n, bw, sparse in [(7, 1, False), (31, 4, False),
                          (96, 31, True), (128, 64, True)]:
        rows = []
        for i in range(n):
            row = [10.0 + rng.random() * 3.0]
            for j in range(1, bw + 1):
                row.append(0.0 if sparse and rng.random() < .72
                           else rng.uniform(-0.25, 0.25))
            rows.append(row)
        cases.append((n, bw, rows))
    # A rejection must retain the same pivot index and return code.
    reject = [[1.0, 0.0], [0.0, 0.0], [2.0, 0.0]]
    cases.append((3, 1, reject))
    for n, bw, rows in cases:
        a = run_factor(ref, n, bw, rows)
        b = run_factor(new, n, bw, rows)
        assert a == b, (n, bw, a[:2], b[:2])
        if rows is reject:
            assert a[:2] == (1, 1)
        else:
            assert a[:2] == (0, -1)
        if a[0] == 0:
            rhs1 = (ctypes.c_double * n)(*[rng.uniform(-1, 1) for _ in range(n)])
            rhs2 = (ctypes.c_double * n)(*rhs1)
            x1, x2 = (ctypes.c_double * n)(), (ctypes.c_double * n)()
            f1, f2 = ctypes.c_int32(-99), ctypes.c_int32(-99)
            p1 = (ctypes.c_double * (n * (bw + 1))).from_buffer_copy(a[2])
            p2 = (ctypes.c_double * (n * (bw + 1))).from_buffer_copy(b[2])
            r1 = ref.sfbs_solve(n, bw, p1, rhs1, x1, 1e-12, ctypes.byref(f1))
            r2 = new.sfbs_solve(n, bw, p2, rhs2, x2, 1e-12, ctypes.byref(f2))
            assert (r1, f1.value, bytes(x1), bytes(rhs1)) == (r2, f2.value, bytes(x2), bytes(rhs2))
    print(f"PASS cases={len(cases)}")
    # Time just the kernel including packing. Alternate order and compare bytes.
    n, bw = 1024, 192
    for step in (1, 3):
        buffer = ctypes.c_double * (n * (bw + 1))
        band, work = buffer(), (ctypes.c_double * (bw + 1))()
        for i in range(n):
            band[i] = 20.0
            for j in range(step, min(bw + 1, n - i), step):
                band[i + n * j] = 0.03
        outputs = [buffer(), buffer()]
        samples = [[], []]
        for index in (0, 1, 1, 0, 0, 1, 1, 0):
            dll = (ref, new)[index]
            fail = ctypes.c_int32(-99)
            t0 = time.perf_counter()
            rc = dll.sfbs_factor(n, bw, n, band, outputs[index], work, 1e-12, ctypes.byref(fail))
            samples[index].append(time.perf_counter() - t0)
            assert (rc, fail.value) == (0, -1)
        assert bytes(outputs[0]) == bytes(outputs[1])
        before, after = map(median, samples)
        print(f"stride={step} old={before:.5f}s new={after:.5f}s speedup={before/after:.2f}x")


if __name__ == "__main__":
    main()
