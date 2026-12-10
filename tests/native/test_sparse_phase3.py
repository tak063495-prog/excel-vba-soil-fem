import argparse
import ctypes
import json
import math
import time
from pathlib import Path
import numpy as np


class SparseDll:
    def __init__(self, path: Path):
        self.dll = ctypes.CDLL(str(path))
        self.abi = self.dll.sfs_abi
        self.abi.restype = ctypes.c_int

        self.factor_band = self.dll.sfs_factor_band
        self.factor_band.argtypes = [
            ctypes.c_int, ctypes.c_int, ctypes.c_int,
            ctypes.POINTER(ctypes.c_double), ctypes.POINTER(ctypes.c_int),
            ctypes.c_double, ctypes.POINTER(ctypes.c_int64), ctypes.POINTER(ctypes.c_double),
        ]
        self.factor_band.restype = ctypes.c_int

        self.has_session_key = hasattr(self.dll, "sfs_next_session_key")
        if self.has_session_key:
            self.next_session_key = self.dll.sfs_next_session_key
            self.next_session_key.argtypes = []
            self.next_session_key.restype = ctypes.c_int64

        self.has_mapped = hasattr(self.dll, "sfs_factor_band_mapped")
        if self.has_mapped:
            self.factor_band_mapped = self.dll.sfs_factor_band_mapped
            self.factor_band_mapped.argtypes = [
                ctypes.c_int, ctypes.c_int, ctypes.c_int,
                ctypes.POINTER(ctypes.c_double), ctypes.POINTER(ctypes.c_int),
                ctypes.c_int, ctypes.POINTER(ctypes.c_int), ctypes.POINTER(ctypes.c_int),
                ctypes.c_int64, ctypes.c_double,
                ctypes.POINTER(ctypes.c_int64), ctypes.POINTER(ctypes.c_double),
            ]
            self.factor_band_mapped.restype = ctypes.c_int

        self.has_elements = hasattr(self.dll, "sfs_factor_elements_spd")
        if self.has_elements:
            self.factor_elements_spd = self.dll.sfs_factor_elements_spd
            self.factor_elements_spd.argtypes = [
                ctypes.c_int, ctypes.c_int, ctypes.c_int,
                ctypes.POINTER(ctypes.c_double), ctypes.POINTER(ctypes.c_int),
                ctypes.POINTER(ctypes.c_double), ctypes.POINTER(ctypes.c_int),
                ctypes.c_double, ctypes.POINTER(ctypes.c_int64), ctypes.POINTER(ctypes.c_double),
            ]
            self.factor_elements_spd.restype = ctypes.c_int

        self.solve = self.dll.sfs_solve
        self.solve.argtypes = [
            ctypes.c_int64, ctypes.c_int,
            ctypes.POINTER(ctypes.c_double), ctypes.POINTER(ctypes.c_double),
            ctypes.c_double, ctypes.POINTER(ctypes.c_double), ctypes.POINTER(ctypes.c_double),
        ]
        self.solve.restype = ctypes.c_int

        self.release = self.dll.sfs_release
        self.release.argtypes = [ctypes.c_int64]
        self.release.restype = ctypes.c_int


def build_band_from_elements(n: int, bw: int, rng: np.random.Generator, scale: float = 1.0):
    band = np.zeros((bw + 1, n), dtype=np.float64)  # col-major for VBA: band[off, row] => band_flat[row + off*n]
    sc_rows = []
    sc_cols = []
    # Assemble random SPD element-like 4x4 blocks on a 1D/2D graph within bw
    for i in range(n):
        band[0, i] = 10.0 * scale + float(rng.uniform(0.5, 2.0))
        sc_rows.append(i)
        sc_cols.append(0)
    for i in range(n):
        for off in (1, 2, min(bw, 5), min(bw, 11)):
            if off > 0 and off <= bw and i + off < n:
                v = float(rng.uniform(-0.4, -0.05)) * scale
                band[off, i] += v
                band[0, i] += abs(v) * 1.15
                band[0, i + off] += abs(v) * 1.15
                # Intentionally emit duplicate scatter entries like FEM assembly
                sc_rows.append(i)
                sc_cols.append(off)
                if (i + off) % 3 == 0:
                    sc_rows.append(i)
                    sc_cols.append(off)
    dense = np.zeros((n, n), dtype=np.float64)
    for off in range(bw + 1):
        for i in range(n - off):
            v = band[off, i]
            if v != 0.0:
                dense[i, i + off] = v
                dense[i + off, i] = v
    return np.ascontiguousarray(band), np.array(sc_rows, dtype=np.int32), np.array(sc_cols, dtype=np.int32), dense


def solve_dense_ref(dense: np.ndarray, locked: np.ndarray, rhs: np.ndarray, prescribed: np.ndarray):
    n = dense.shape[0]
    free = np.where(locked == 0)[0]
    fixed = np.where(locked != 0)[0]
    x = np.zeros(n, dtype=np.float64)
    x[fixed] = prescribed[fixed]
    b_free = rhs[free] - dense[np.ix_(free, fixed)] @ prescribed[fixed]
    x[free] = np.linalg.solve(dense[np.ix_(free, free)], b_free)
    return x


def test_mapped(sdll: SparseDll):
    assert sdll.has_mapped, "sfs_factor_band_mapped missing"
    rng = np.random.default_rng(20261206)
    n, bw = 240, 16
    band1, sc_row, sc_col, dense1 = build_band_from_elements(n, bw, rng, scale=1.0)
    locked = np.zeros(n, dtype=np.int32)
    locked[[0, 1, 17, 120, n - 1]] = 1
    rhs = rng.normal(size=n)
    prescribed = rng.normal(size=n) * 0.25

    metrics = np.zeros(8, dtype=np.float64)
    tok_ref = ctypes.c_int64(0)
    rc = sdll.factor_band(
        n, bw, n,
        band1.ctypes.data_as(ctypes.POINTER(ctypes.c_double)),
        locked.ctypes.data_as(ctypes.POINTER(ctypes.c_int)),
        512e6, ctypes.byref(tok_ref), metrics.ctypes.data_as(ctypes.POINTER(ctypes.c_double)),
    )
    assert rc == 0, f"factor_band failed rc={rc}"
    x_ref = np.zeros(n, dtype=np.float64)
    rc = sdll.solve(
        tok_ref.value, n,
        rhs.ctypes.data_as(ctypes.POINTER(ctypes.c_double)),
        prescribed.ctypes.data_as(ctypes.POINTER(ctypes.c_double)),
        1e-12,
        x_ref.ctypes.data_as(ctypes.POINTER(ctypes.c_double)),
        metrics.ctypes.data_as(ctypes.POINTER(ctypes.c_double)),
    )
    assert rc == 0, f"solve ref failed rc={rc}"
    sdll.release(tok_ref.value)

    # First mapped call (cache miss)
    tok1 = ctypes.c_int64(0)
    rc = sdll.factor_band_mapped(
        n, bw, n,
        band1.ctypes.data_as(ctypes.POINTER(ctypes.c_double)),
        locked.ctypes.data_as(ctypes.POINTER(ctypes.c_int)),
        len(sc_row),
        sc_row.ctypes.data_as(ctypes.POINTER(ctypes.c_int)),
        sc_col.ctypes.data_as(ctypes.POINTER(ctypes.c_int)),
        ctypes.c_int64(9001), 512e6,
        ctypes.byref(tok1), metrics.ctypes.data_as(ctypes.POINTER(ctypes.c_double)),
    )
    assert rc == 0, f"factor_band_mapped miss failed rc={rc}"
    x_map1 = np.zeros(n, dtype=np.float64)
    rc = sdll.solve(
        tok1.value, n,
        rhs.ctypes.data_as(ctypes.POINTER(ctypes.c_double)),
        prescribed.ctypes.data_as(ctypes.POINTER(ctypes.c_double)),
        1e-12,
        x_map1.ctypes.data_as(ctypes.POINTER(ctypes.c_double)),
        metrics.ctypes.data_as(ctypes.POINTER(ctypes.c_double)),
    )
    assert rc == 0
    sdll.release(tok1.value)

    x_dense = solve_dense_ref(dense1, locked, rhs, prescribed)
    err_miss = float(np.linalg.norm(x_map1 - x_dense) / np.linalg.norm(x_dense))
    diff_ref = float(np.linalg.norm(x_map1 - x_ref) / np.linalg.norm(x_ref))
    assert err_miss < 1e-13 and diff_ref < 1e-13, f"err_miss={err_miss}, diff_ref={diff_ref}"

    # Second mapped call with same patternKey=9001, different matrix values (cache hit!)
    band2 = band1.copy()
    band2[0, :] *= 1.37
    band2[1:, :] *= 0.82
    dense2 = np.zeros((n, n), dtype=np.float64)
    for off in range(bw + 1):
        for i in range(n - off):
            v = band2[off, i]
            if v != 0.0:
                dense2[i, i + off] = v
                dense2[i + off, i] = v
    tok2 = ctypes.c_int64(0)
    rc = sdll.factor_band_mapped(
        n, bw, n,
        band2.ctypes.data_as(ctypes.POINTER(ctypes.c_double)),
        locked.ctypes.data_as(ctypes.POINTER(ctypes.c_int)),
        len(sc_row),
        sc_row.ctypes.data_as(ctypes.POINTER(ctypes.c_int)),
        sc_col.ctypes.data_as(ctypes.POINTER(ctypes.c_int)),
        ctypes.c_int64(9001), 512e6,
        ctypes.byref(tok2), metrics.ctypes.data_as(ctypes.POINTER(ctypes.c_double)),
    )
    assert rc == 0, f"factor_band_mapped hit failed rc={rc}"
    x_map2 = np.zeros(n, dtype=np.float64)
    rc = sdll.solve(
        tok2.value, n,
        rhs.ctypes.data_as(ctypes.POINTER(ctypes.c_double)),
        prescribed.ctypes.data_as(ctypes.POINTER(ctypes.c_double)),
        1e-12,
        x_map2.ctypes.data_as(ctypes.POINTER(ctypes.c_double)),
        metrics.ctypes.data_as(ctypes.POINTER(ctypes.c_double)),
    )
    assert rc == 0
    sdll.release(tok2.value)
    x_dense2 = solve_dense_ref(dense2, locked, rhs, prescribed)
    err_hit = float(np.linalg.norm(x_map2 - x_dense2) / np.linalg.norm(x_dense2))
    assert err_hit < 1e-13, f"err_hit={err_hit}"

    # Invalid input rejections
    tok_bad = ctypes.c_int64(0)
    assert sdll.factor_band_mapped(
        n, bw, n,
        band1.ctypes.data_as(ctypes.POINTER(ctypes.c_double)),
        locked.ctypes.data_as(ctypes.POINTER(ctypes.c_int)),
        len(sc_row),
        sc_row.ctypes.data_as(ctypes.POINTER(ctypes.c_int)),
        sc_col.ctypes.data_as(ctypes.POINTER(ctypes.c_int)),
        ctypes.c_int64(0), 512e6,
        ctypes.byref(tok_bad), metrics.ctypes.data_as(ctypes.POINTER(ctypes.c_double)),
    ) == 100

    # Issue #101 regression: same key=1, same n=4, same bw=2, same locked=all-free,
    # different connectivity A={(0,1),(0,2),(2,3)} vs B={(0,1),(1,3),(2,3)}.
    assert sdll.has_session_key, "sfs_next_session_key missing"
    k1 = sdll.next_session_key()
    k2 = sdll.next_session_key()
    assert k2 > k1 >= 1, (k1, k2)

    def make_4x4(edges):
        b = np.zeros((3, 4), dtype=np.float64)
        d = np.zeros((4, 4), dtype=np.float64)
        sr, sc = [], []
        for i in range(4):
            b[0, i] = 4.0
            d[i, i] = 4.0
            sr.append(i); sc.append(0)
        for r, c in edges:
            b[c - r, r] = -1.0
            d[r, c] = -1.0; d[c, r] = -1.0
            sr.append(r); sc.append(c - r)
        return np.ascontiguousarray(b), np.array(sr, dtype=np.int32), np.array(sc, dtype=np.int32), d

    bA, rA, cA, dA = make_4x4([(0, 1), (0, 2), (2, 3)])
    bB, rB, cB, dB = make_4x4([(0, 1), (1, 3), (2, 3)])
    l4 = np.zeros(4, dtype=np.int32)
    rhsB = np.array([0.0, 1.0, 0.0, 0.0], dtype=np.float64)
    pres4 = np.zeros(4, dtype=np.float64)
    tokA = ctypes.c_int64(0)
    assert sdll.factor_band_mapped(
        4, 2, 4,
        bA.ctypes.data_as(ctypes.POINTER(ctypes.c_double)),
        l4.ctypes.data_as(ctypes.POINTER(ctypes.c_int)),
        len(rA), rA.ctypes.data_as(ctypes.POINTER(ctypes.c_int)), cA.ctypes.data_as(ctypes.POINTER(ctypes.c_int)),
        ctypes.c_int64(1), 64e6, ctypes.byref(tokA), metrics.ctypes.data_as(ctypes.POINTER(ctypes.c_double)),
    ) == 0
    sdll.release(tokA.value)
    tokB = ctypes.c_int64(0)
    assert sdll.factor_band_mapped(
        4, 2, 4,
        bB.ctypes.data_as(ctypes.POINTER(ctypes.c_double)),
        l4.ctypes.data_as(ctypes.POINTER(ctypes.c_int)),
        len(rB), rB.ctypes.data_as(ctypes.POINTER(ctypes.c_int)), cB.ctypes.data_as(ctypes.POINTER(ctypes.c_int)),
        ctypes.c_int64(1), 64e6, ctypes.byref(tokB), metrics.ctypes.data_as(ctypes.POINTER(ctypes.c_double)),
    ) == 0
    xB = np.zeros(4, dtype=np.float64)
    assert sdll.solve(
        tokB.value, 4,
        rhsB.ctypes.data_as(ctypes.POINTER(ctypes.c_double)),
        pres4.ctypes.data_as(ctypes.POINTER(ctypes.c_double)),
        1e-12, xB.ctypes.data_as(ctypes.POINTER(ctypes.c_double)),
        metrics.ctypes.data_as(ctypes.POINTER(ctypes.c_double)),
    ) == 0
    sdll.release(tokB.value)
    res_true_B = float(np.linalg.norm(dB @ xB - rhsB) / np.linalg.norm(rhsB))
    assert res_true_B < 1e-14, f'Issue #101 stale cache reuse! true_B_residual={res_true_B}, xB={xB}'

    return {"err_miss": err_miss, "err_hit": err_hit, "diff_vs_band": diff_ref, "issue101_true_B_residual": res_true_B}


def test_elements_spd(sdll: SparseDll):
    assert sdll.has_elements, "sfs_factor_elements_spd missing"
    rng = np.random.default_rng(12345)
    results = {}

    # Case 1: mLocal = 8 (GWSeepSolve style) with activeMask (including inactive elements)
    nx, ny = 8, 6
    nn = nx * ny
    ne = (nx - 1) * (ny - 1)
    m_local = 8
    # VBA 3D column-major (0..m-1, 0..m-1, 0..ne-1) => C contiguous shape (ne, m, m) transposed on last two axes:
    # element e, row a, col b sits at offset e*m*m + b*m + a -> numpy shape (ne, m, m) with [e, b, a]
    blocks = np.zeros((ne, m_local, m_local), dtype=np.float64)
    mapping = np.full((ne, m_local), -1, dtype=np.int32)
    active = np.ones(ne, dtype=np.float64)
    dense = np.zeros((nn, nn), dtype=np.float64)
    e = 0
    for iy in range(ny - 1):
        for ix in range(nx - 1):
            nodes = [
                iy * nx + ix,
                iy * nx + (ix + 1),
                (iy + 1) * nx + (ix + 1),
                (iy + 1) * nx + ix,
            ]
            # 8 slots like Q8/T6 flow (duplicate corner nodes for mid-side slots just like T6 in GWFlowNode!)
            slot_nodes = [nodes[0], nodes[1], nodes[2], nodes[3], nodes[0], nodes[1], nodes[2], nodes[3]]
            mapping[e, :] = slot_nodes
            if (ix == nx - 2 and iy == ny - 2):
                active[e] = 0.0  # inactive element
            # Build SPD 8x8 local stiffness
            M = rng.normal(size=(m_local, m_local))
            ke = (M.T @ M) * 0.1 + np.eye(m_local) * 2.0
            for b in range(m_local):
                for a in range(m_local):
                    blocks[e, b, a] = ke[a, b]
                    if active[e] > 0.0:
                        dense[slot_nodes[a], slot_nodes[b]] += ke[a, b]
            e += 1
    locked = np.zeros(nn, dtype=np.int32)
    for iy in range(ny):
        locked[iy * nx + 0] = 1
        locked[iy * nx + (nx - 1)] = 1
    # Lock isolated corner node of inactive element if inactive
    for i in range(nn):
        if dense[i, i] == 0.0:
            locked[i] = 1
    rhs = np.zeros(nn, dtype=np.float64)
    prescribed = np.zeros(nn, dtype=np.float64)
    for iy in range(ny):
        prescribed[iy * nx + 0] = 10.0
        prescribed[iy * nx + (nx - 1)] = 2.0

    tok = ctypes.c_int64(0)
    metrics = np.zeros(8, dtype=np.float64)
    rc = sdll.factor_elements_spd(
        nn, ne, m_local,
        blocks.ctypes.data_as(ctypes.POINTER(ctypes.c_double)),
        mapping.ctypes.data_as(ctypes.POINTER(ctypes.c_int)),
        active.ctypes.data_as(ctypes.POINTER(ctypes.c_double)),
        locked.ctypes.data_as(ctypes.POINTER(ctypes.c_int)),
        512e6, ctypes.byref(tok), metrics.ctypes.data_as(ctypes.POINTER(ctypes.c_double)),
    )
    assert rc == 0, f"seepage elements factor failed rc={rc}"
    x = np.zeros(nn, dtype=np.float64)
    rc = sdll.solve(
        tok.value, nn,
        rhs.ctypes.data_as(ctypes.POINTER(ctypes.c_double)),
        prescribed.ctypes.data_as(ctypes.POINTER(ctypes.c_double)),
        1e-12,
        x.ctypes.data_as(ctypes.POINTER(ctypes.c_double)),
        metrics.ctypes.data_as(ctypes.POINTER(ctypes.c_double)),
    )
    assert rc == 0, f"seepage elements solve failed rc={rc}"
    sdll.release(tok.value)
    x_ref = solve_dense_ref(dense, locked, rhs, prescribed)
    results["m8_rel_err"] = float(np.linalg.norm(x - x_ref) / np.linalg.norm(x_ref))
    assert results["m8_rel_err"] < 1e-13

    # Case 2: mLocal = 4 (FSFlowSolve style, activeMask = NULL, some mapping = -1 for T3)
    m4 = 4
    blocks4 = np.zeros((ne, m4, m4), dtype=np.float64)
    map4 = np.full((ne, m4), -1, dtype=np.int32)
    dense4 = np.zeros((nn, nn), dtype=np.float64)
    e = 0
    for iy in range(ny - 1):
        for ix in range(nx - 1):
            nodes = [
                iy * nx + ix,
                iy * nx + (ix + 1),
                (iy + 1) * nx + (ix + 1),
                (iy + 1) * nx + ix,
            ]
            if (ix + iy) % 2 == 0:
                map4[e, :4] = nodes
                k_used = 4
            else:
                map4[e, :3] = nodes[:3]
                map4[e, 3] = -1  # T3 unused slot
                k_used = 3
            M = rng.normal(size=(k_used, k_used))
            ke = (M.T @ M) * 0.1 + np.eye(k_used) * 3.0
            for b in range(k_used):
                for a in range(k_used):
                    blocks4[e, b, a] = ke[a, b]
                    dense4[map4[e, a], map4[e, b]] += ke[a, b]
            e += 1
    locked4 = np.zeros(nn, dtype=np.int32)
    for i in range(nn):
        if dense4[i, i] == 0.0 or i % nx == 0:
            locked4[i] = 1
    rhs4 = rng.normal(size=nn)
    pres4 = rng.normal(size=nn) * 0.5
    tok4 = ctypes.c_int64(0)
    rc = sdll.factor_elements_spd(
        nn, ne, m4,
        blocks4.ctypes.data_as(ctypes.POINTER(ctypes.c_double)),
        map4.ctypes.data_as(ctypes.POINTER(ctypes.c_int)),
        ctypes.POINTER(ctypes.c_double)(),  # NULL activeMask
        locked4.ctypes.data_as(ctypes.POINTER(ctypes.c_int)),
        512e6, ctypes.byref(tok4), metrics.ctypes.data_as(ctypes.POINTER(ctypes.c_double)),
    )
    assert rc == 0, f"fsflow elements factor failed rc={rc}"
    x4 = np.zeros(nn, dtype=np.float64)
    rc = sdll.solve(
        tok4.value, nn,
        rhs4.ctypes.data_as(ctypes.POINTER(ctypes.c_double)),
        pres4.ctypes.data_as(ctypes.POINTER(ctypes.c_double)),
        1e-12,
        x4.ctypes.data_as(ctypes.POINTER(ctypes.c_double)),
        metrics.ctypes.data_as(ctypes.POINTER(ctypes.c_double)),
    )
    assert rc == 0
    sdll.release(tok4.value)
    x4_ref = solve_dense_ref(dense4, locked4, rhs4, pres4)
    results["m4_rel_err"] = float(np.linalg.norm(x4 - x4_ref) / np.linalg.norm(x4_ref))
    assert results["m4_rel_err"] < 1e-13

    # Case 3: Singular / disconnected element system rejected cleanly
    blocks_bad = np.zeros_like(blocks4)
    tok_bad = ctypes.c_int64(0)
    rc = sdll.factor_elements_spd(
        nn, ne, m4,
        blocks_bad.ctypes.data_as(ctypes.POINTER(ctypes.c_double)),
        map4.ctypes.data_as(ctypes.POINTER(ctypes.c_int)),
        ctypes.POINTER(ctypes.c_double)(),
        locked4.ctypes.data_as(ctypes.POINTER(ctypes.c_int)),
        512e6, ctypes.byref(tok_bad), metrics.ctypes.data_as(ctypes.POINTER(ctypes.c_double)),
    )
    assert rc != 0 and tok_bad.value == 0
    results["singular_rejected_rc"] = rc
    return results


def bench_49k(new_dll: SparseDll, old_dll: SparseDll):
    # Synthetic 2D 96 x 256 grid, 2 DOFs/node => n = 49,152, bw = 196 (similar graph degree to T6)
    nx, ny = 96, 256
    nn = nx * ny
    n = 2 * nn
    bw = 2 * (nx + 1) + 1
    band = np.zeros((bw + 1, n), dtype=np.float64)
    sc_r = []
    sc_c = []
    # 9-point stencil with 2 DOFs per node
    for iy in range(ny):
        for ix in range(nx):
            u = 2 * (iy * nx + ix)
            band[0, u] += 20.0
            band[0, u + 1] += 20.0
            band[1, u] += -1.5
            sc_r.extend([u, u + 1, u])
            sc_c.extend([0, 0, 1])
            for dx, dy in ((1, 0), (0, 1), (1, 1), (-1, 1)):
                jx, jy = ix + dx, iy + dy
                if 0 <= jx < nx and 0 <= jy < ny:
                    v = 2 * (jy * nx + jx)
                    if v < u:
                        continue
                    for a in (0, 1):
                        for b in (0, 1):
                            r = u + a
                            c = v + b
                            off = c - r
                            val = -0.8 if a == b else -0.2
                            band[off, r] += val
                            band[0, r] += abs(val) * 1.05
                            band[0, c] += abs(val) * 1.05
                            sc_r.append(r)
                            sc_c.append(off)
    band = np.ascontiguousarray(band)
    sc_row = np.array(sc_r, dtype=np.int32)
    sc_col = np.array(sc_c, dtype=np.int32)
    locked = np.zeros(n, dtype=np.int32)
    for ix in range(nx):
        locked[2 * ix] = 1
        locked[2 * ix + 1] = 1
    rhs = np.ones(n, dtype=np.float64)
    pres = np.zeros(n, dtype=np.float64)
    metrics = np.zeros(8, dtype=np.float64)
    x_old = np.zeros(n, dtype=np.float64)
    x_new = np.zeros(n, dtype=np.float64)

    # Benchmark old DLL
    t0 = time.perf_counter()
    tok_old = ctypes.c_int64(0)
    rc = old_dll.factor_band(
        n, bw, n,
        band.ctypes.data_as(ctypes.POINTER(ctypes.c_double)),
        locked.ctypes.data_as(ctypes.POINTER(ctypes.c_int)),
        1024e6, ctypes.byref(tok_old), metrics.ctypes.data_as(ctypes.POINTER(ctypes.c_double)),
    )
    assert rc == 0, f"old factor failed rc={rc}"
    old_fac_ms = (time.perf_counter() - t0) * 1000.0
    t1 = time.perf_counter()
    rc = old_dll.solve(
        tok_old.value, n,
        rhs.ctypes.data_as(ctypes.POINTER(ctypes.c_double)),
        pres.ctypes.data_as(ctypes.POINTER(ctypes.c_double)),
        1e-10,
        x_old.ctypes.data_as(ctypes.POINTER(ctypes.c_double)),
        metrics.ctypes.data_as(ctypes.POINTER(ctypes.c_double)),
    )
    assert rc == 0
    old_sol_ms = (time.perf_counter() - t1) * 1000.0
    old_dll.release(tok_old.value)

    # Benchmark new DLL: unmapped (warmed), mapped miss, mapped hit (3x average)
    tok = ctypes.c_int64(0)
    rc = new_dll.factor_band_mapped(
        n, bw, n,
        band.ctypes.data_as(ctypes.POINTER(ctypes.c_double)),
        locked.ctypes.data_as(ctypes.POINTER(ctypes.c_int)),
        len(sc_row),
        sc_row.ctypes.data_as(ctypes.POINTER(ctypes.c_int)),
        sc_col.ctypes.data_as(ctypes.POINTER(ctypes.c_int)),
        ctypes.c_int64(777), 1024e6,
        ctypes.byref(tok), metrics.ctypes.data_as(ctypes.POINTER(ctypes.c_double)),
    )
    assert rc == 0, f"new mapped miss failed rc={rc}"
    miss_ms = float(metrics[4])
    new_dll.release(tok.value)

    hit_times = []
    sol_times = []
    for _ in range(3):
        t0 = time.perf_counter()
        rc = new_dll.factor_band_mapped(
            n, bw, n,
            band.ctypes.data_as(ctypes.POINTER(ctypes.c_double)),
            locked.ctypes.data_as(ctypes.POINTER(ctypes.c_int)),
            len(sc_row),
            sc_row.ctypes.data_as(ctypes.POINTER(ctypes.c_int)),
            sc_col.ctypes.data_as(ctypes.POINTER(ctypes.c_int)),
            ctypes.c_int64(777), 1024e6,
            ctypes.byref(tok), metrics.ctypes.data_as(ctypes.POINTER(ctypes.c_double)),
        )
        assert rc == 0
        hit_times.append((time.perf_counter() - t0) * 1000.0)
        t1 = time.perf_counter()
        rc = new_dll.solve(
            tok.value, n,
            rhs.ctypes.data_as(ctypes.POINTER(ctypes.c_double)),
            pres.ctypes.data_as(ctypes.POINTER(ctypes.c_double)),
            1e-10,
            x_new.ctypes.data_as(ctypes.POINTER(ctypes.c_double)),
            metrics.ctypes.data_as(ctypes.POINTER(ctypes.c_double)),
        )
        assert rc == 0
        sol_times.append((time.perf_counter() - t1) * 1000.0)
        new_dll.release(tok.value)

    rel_diff = float(np.linalg.norm(x_new - x_old) / np.linalg.norm(x_old))
    assert rel_diff < 1e-12, f"rel_diff={rel_diff}"
    return {
        "n": n, "bw": bw,
        "old_factor_ms": round(old_fac_ms, 2),
        "old_solve_ms": round(old_sol_ms, 2),
        "new_mapped_miss_ms": round(miss_ms, 2),
        "new_mapped_hit_ms": round(min(hit_times), 2),
        "new_solve_ms": round(min(sol_times), 2),
        "factor_speedup_hit": round(old_fac_ms / min(hit_times), 2),
        "rel_diff_vs_old": rel_diff,
        "res_after_refinement": float(metrics[6]),
    }


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--dll", required=True)
    ap.add_argument("--old-dll", default="")
    args = ap.parse_args()
    sdll = SparseDll(Path(args.dll))
    out = {
        "abi": hex(sdll.abi()),
        "mapped_unit": test_mapped(sdll),
        "elements_spd_unit": test_elements_spd(sdll),
    }
    if args.old_dll:
        out["bench_49k"] = bench_49k(sdll, SparseDll(Path(args.old_dll)))
    print(json.dumps(out, indent=2))


if __name__ == "__main__":
    main()
