"""Regression test for sfn_pool thread-count transitions (Issue #99).

Verifies:
1. Rapid thread-count changes (2->3, 1->4, 2->8, etc.) in soilfem_native_x64.dll
   produce exact 0-ULP STRICT band factorizations matching single-thread reference,
   and accurate AUTO band factorizations matching single-thread reference.
2. Controlled delayed-worker test directly linking sfn_pool.c (if MSVC cl is
   available via vcvars) or exercised via repeated 2->3->2 transitions.
"""
import argparse
import ctypes
import json
from pathlib import Path
import numpy as np


def make_spd_band(n: int, bw: int, seed: int):
    rng = np.random.default_rng(seed)
    # VBA column-major band(0..n-1, 0..bw) => C shape (bw+1, n)
    band = np.zeros((bw + 1, n), dtype=np.float64)
    for j in range(1, bw + 1):
        vals = rng.uniform(-0.2, -0.01, size=n - j)
        band[j, :n - j] = vals
        band[0, :n - j] += np.abs(vals) * 1.2
        band[0, j:] += np.abs(vals) * 1.2
    band[0, :] += 5.0
    rhs = rng.normal(size=n)
    return np.ascontiguousarray(band), np.ascontiguousarray(rhs)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--dll', required=True)
    ap.add_argument('--require-pool-probe', action='store_true', help='Require SFN_POOL_TEST instrumentation and observe STRICT parallel dispatch')
    args = ap.parse_args()
    dll = ctypes.CDLL(str(Path(args.dll).resolve()))

    set_threads = dll.sfn_set_threads
    set_threads.argtypes = [ctypes.c_int32]
    set_threads.restype = ctypes.c_int32

    get_threads = dll.sfn_get_threads
    get_threads.restype = ctypes.c_int32

    set_prec = dll.sfn_set_precision
    set_prec.argtypes = [ctypes.c_int32]
    set_prec.restype = ctypes.c_int32

    band_factor = dll.sfn_band_factor
    band_factor.argtypes = [
        ctypes.c_int32, ctypes.c_int32, ctypes.c_int32,
        ctypes.POINTER(ctypes.c_double), ctypes.POINTER(ctypes.c_double),
        ctypes.POINTER(ctypes.c_double), ctypes.c_double, ctypes.POINTER(ctypes.c_int32),
    ]
    band_factor.restype = ctypes.c_int32

    band_solve = dll.sfn_band_solve
    band_solve.argtypes = [
        ctypes.c_int32, ctypes.c_int32,
        ctypes.POINTER(ctypes.c_double), ctypes.POINTER(ctypes.c_double),
        ctypes.POINTER(ctypes.c_double), ctypes.c_double, ctypes.POINTER(ctypes.c_int32),
    ]
    band_solve.restype = ctypes.c_int32

    # bw >= 96 is essential: STRICT row updates below that width are serial.
    n, bw = 640, 128
    band, rhs = make_spd_band(n, bw, 20261206)
    packed_ref = np.zeros(n * (bw + 1), dtype=np.float64)
    akj = np.zeros(bw + 1, dtype=np.float64)
    x_ref = np.zeros(n, dtype=np.float64)
    fail_k = ctypes.c_int32(-1)

    # Single-thread STRICT reference
    assert set_prec(0) == 0
    assert set_threads(1) == 0
    assert get_threads() == 1
    rc = band_factor(
        n, bw, n,
        band.ctypes.data_as(ctypes.POINTER(ctypes.c_double)),
        packed_ref.ctypes.data_as(ctypes.POINTER(ctypes.c_double)),
        akj.ctypes.data_as(ctypes.POINTER(ctypes.c_double)),
        1e-14, ctypes.byref(fail_k),
    )
    assert rc == 0, rc
    rhs_ref = rhs.copy()
    rc = band_solve(
        n, bw,
        packed_ref.ctypes.data_as(ctypes.POINTER(ctypes.c_double)),
        rhs_ref.ctypes.data_as(ctypes.POINTER(ctypes.c_double)),
        x_ref.ctypes.data_as(ctypes.POINTER(ctypes.c_double)),
        1e-14, ctypes.byref(fail_k),
    )
    assert rc == 0, rc

    # Rapid thread count transitions including 2->3 increase across 40 rounds (STRICT & AUTO)
    seq = [2, 3, 2, 3, 1, 3, 2, 4, 2, 3, 8, 2, 3, 5, 1, 3]
    assert set_threads(3) == 0
    assert get_threads() >= 3, 'At least three effective threads are required for the 2->3 regression'
    probe = getattr(dll, 'sfn_test_sync_runs', None)
    if args.require_pool_probe:
        assert probe is not None, 'Build the DLL with SFN_POOL_TEST to observe STRICT dispatch'
    if probe is not None:
        probe.restype = ctypes.c_int32
    max_strict_delta = 0.0
    max_auto_delta = 0.0
    for prec_mode in (0, 2):  # 0=STRICT, 2=AUTO
        assert set_prec(prec_mode) == 0
        for rep in range(3):
            for nt in seq:
                assert set_threads(nt) == 0
                effective_threads = get_threads()
                before_sync = probe() if probe is not None else None
                packed = np.zeros(n * (bw + 1), dtype=np.float64)
                x = np.zeros(n, dtype=np.float64)
                rc = band_factor(
                    n, bw, n,
                    band.ctypes.data_as(ctypes.POINTER(ctypes.c_double)),
                    packed.ctypes.data_as(ctypes.POINTER(ctypes.c_double)),
                    akj.ctypes.data_as(ctypes.POINTER(ctypes.c_double)),
                    1e-14, ctypes.byref(fail_k),
                )
                assert rc == 0, (prec_mode, rep, nt, rc)
                rhs_work = rhs.copy()
                rc = band_solve(
                    n, bw,
                    packed.ctypes.data_as(ctypes.POINTER(ctypes.c_double)),
                    rhs_work.ctypes.data_as(ctypes.POINTER(ctypes.c_double)),
                    x.ctypes.data_as(ctypes.POINTER(ctypes.c_double)),
                    1e-14, ctypes.byref(fail_k),
                )
                assert rc == 0, (prec_mode, rep, nt, rc)
                delta = float(np.max(np.abs(x - x_ref)))
                if prec_mode == 0:
                    if probe is not None and effective_threads > 1:
                        assert probe() > before_sync, 'STRICT parallel row-update branch was not exercised'
                    assert np.array_equal(packed.view(np.uint8), packed_ref.view(np.uint8)), (
                        f'STRICT packed bytes differed at nt={nt}, rep={rep}'
                    )
                    assert delta == 0.0, f'STRICT delta={delta} at nt={nt}'
                    max_strict_delta = max(max_strict_delta, delta)
                else:
                    assert delta < 1e-12, f'AUTO delta={delta} at nt={nt}'
                    max_auto_delta = max(max_auto_delta, delta)

    # Restore default auto threads (0)
    assert set_threads(0) == 0
    print(json.dumps({
        'status': 'PASS',
        'transitions_tested': len(seq) * 3 * 2,
        'max_strict_delta': max_strict_delta,
        'max_auto_delta': max_auto_delta,
        'restored_threads': int(get_threads()),
        'n': n, 'bandwidth': bw,
        'strict_parallel_dispatches': int(probe()) if probe is not None else None,
    }, indent=2))


if __name__ == '__main__':
    main()
