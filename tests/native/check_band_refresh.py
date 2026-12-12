"""Check sfm_band_refresh against the two legacy calls (Windows x64)."""
import ctypes as c
from pathlib import Path
from statistics import median
import sys
from time import perf_counter
import numpy as np


def run(path):
    dll = c.CDLL(str(Path(path).resolve()))
    ptr, i, ll = c.c_void_p, c.c_int32, c.c_int64
    refresh = dll.sfm_band_refresh
    refresh.argtypes = [i, ptr, ptr, ptr, ptr, ptr, ptr, i, i, ptr, i, ll, ll, ptr, i, i]
    zero = dll.sfm_band_scatter_zero
    zero.argtypes = [i, ptr, ptr, ptr, ll, i]
    add = dll.sfm_band_scatter
    add.argtypes = [i, ptr, ptr, ptr, ptr, ptr, ptr, ll, ptr, ll, ll]
    rng = np.random.default_rng(20261212)
    ne, ld, bw = 12117, 49136, 531
    # Synthetic T6 pattern with shared nodes, unused rows and padded elements.
    base = np.arange(ne, dtype=np.int32) * 4
    dofs = base[:, None] + np.array([0, 1, 4, 5, 8, 9, 250, 251, 254, 255, 530, 531], np.int32)
    li, lj = np.triu_indices(12)
    row = dofs[:, li].flatten()
    col = dofs[:, lj].flatten() - row
    elem = np.repeat(np.arange(ne, dtype=np.int32), len(li))
    x, y = [np.tile(a.astype(np.int32), ne) for a in (li, lj)]
    n = len(row)
    ks = rng.normal(size=(ne, 320))
    ks[:, 8::17] = -0.0
    ks[:3, 8] = [1e20, -1e20, 1.]
    row[[0, 78, 156]] = 0
    plan = np.empty(2*n + ld + bw + 2, np.int32)
    a = np.full((bw+1, ld), -7.)
    b = a.copy()
    indices = [v.ctypes.data for v in (row, col, elem, x, y)]
    args = (n, *indices, b.ctypes.data, ld, bw, ks.ctypes.data, ne, ks.strides[0], 64,
            plan.ctypes.data, plan.size)

    def reference():
        assert zero(n, *indices[:2], a.ctypes.data, ld, ld) == 0
        assert add(n, *indices, a.ctypes.data, ld, ks.ctypes.data, ks.strides[0], 64) == 0

    def candidate():
        assert refresh(*args, 0) == 0

    assert refresh(*args[:-1], plan.size-1, 1) != 0
    for v, bad in ((row, ld), (col, -1), (elem, ne), (x, 16), (y, -1)):
        old, v[-1] = v[-1], bad
        assert refresh(*args, 1) != 0
        v[-1] = old
    assert (a == b).all()
    for nt in (1, 2, 4, 8):
        dll.sfn_set_threads(nt)
        ks[3:, 8:264] *= -1.
        reference()
        start = perf_counter()
        assert refresh(*args, 1) == 0
        build = (perf_counter()-start)*1000
        np.testing.assert_array_equal(a.view(np.uint64), b.view(np.uint64))
        times = {reference: [], candidate: []}
        for fn in (reference, candidate, candidate, reference)*5:
            start = perf_counter()
            fn()
            times[fn].append(1000*(perf_counter()-start))
        ks[3:, 8:264] *= 0.125
        reference()
        candidate()
        np.testing.assert_array_equal(a.view(np.uint64), b.view(np.uint64))
        print(dll.sfn_get_threads(), "threads; build+refresh / old / reuse ms:",
              round(build, 3), *(round(median(t), 3) for t in times.values()))
        row[0] += 1  # change connectivity before the next build


if __name__ == "__main__":
    run(sys.argv[1])
