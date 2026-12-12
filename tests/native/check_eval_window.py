"""Compare ordered dry batches to the original element-by-element API (x64 Windows)."""
import ctypes as c
from pathlib import Path
import sys
import numpy as np


def test_pass(dll, threads, pattern, *, fixed=False, restart=None):
    if not fixed:
        dll.sfn_set_threads(threads)
    n = 4096 if fixed else 535
    # VBA offsets in O_* order, including spare padding. Deliberately share DOFs.
    widths = [128, 8, 64, 1536, 1536, 1536, 544, 544, 128, 32, 32, 8, 96,
              16, 16, 288, 2048, 32, 128, 8, 8, 512, 8, 8, 8]
    off = np.array([sum(widths), *np.cumsum([0] + widths[:-1])], dtype=np.int64)
    initial = np.zeros((n, off[0]), np.uint8)

    def view(index, dtype=np.float64):
        return initial[:, off[index]:off[index]+widths[index-1]].view(dtype)

    rng = np.random.default_rng(1212)
    view(2, np.int32)[:, 0] = 1
    view(3, np.int32)[:] = np.arange(16)
    view(4)[:] = rng.normal(0, 0.01, size=(n, 192))
    view(18)[:] = 1
    # A finite but out-of-domain previous stress forces a point decline.
    if restart == "nonpoint":
        view(2, np.int32)[pattern, 0] = 2  # invalid material index, reason 3
    else:
        view(8)[pattern, 0] = 1.1e300
    active = np.full(n, -1, np.int16)
    active[19::31] = 0
    mat = np.zeros(32)
    mat[16:28] = [1, 12000, 4000, 4000, .5, np.sqrt(.75), 0, 10000, .25, 20, 1, 1]
    inc = np.zeros(16)
    out = np.zeros(16, np.int64)
    scratch = c.create_string_buffer(dll.sfm_eval_window_bytes())

    def simulate(window):
        disp = np.linspace(0., 1.e-5, 16)
        data = initial.copy()
        force = np.zeros(16)
        plastic = np.zeros(4*n, np.int16)
        p = np.array([data.ctypes.data, off.ctypes.data, n, disp.ctypes.data, inc.ctypes.data,
                      force.ctypes.data, active.ctypes.data, 0, n-1, mat.ctypes.data, 2,
                      plastic.ctypes.data, 2, out.ctypes.data, 0, 15], np.int64)
        k = attempts = hits = 0
        declines = []
        if window:
            assert dll.sfm_eval_window(p.ctypes.data, 0, scratch, len(scratch)-1, 0) == -1
            assert not force.any() and np.array_equal(data, initial)
        resume = False
        while k < n:
            out.fill(0)
            if window:
                r = dll.sfm_eval_window(p.ctypes.data, k, scratch, len(scratch), int(resume))
                attempts += out[10]
                hits += int(out[11])
            else:
                p[2] = k+1
                r = dll.sfm_eval(p.ctypes.data, k)
                if r == k+1:
                    k += 1
                    continue
            assert k <= r <= n
            if r == n:
                break
            assert out[9] == (3 if restart == "nonpoint" else 5) and np.array_equal(data[r], initial[r]), (r, out[9])
            # Emulate an intervening VBA contribution with a very different scale.
            force[r % 16] += (-1.)**r * (r+1)*1.e3
            declines.append(r)
            k = r+1
            resume = True
            if restart and r == pattern[0]:
                disp *= -2
                if restart == "new":
                    resume = False
                elif restart == "params":
                    p[15] += 1  # still admits the same 16 DOFs
                elif restart == "cursor":
                    k += 1  # caller handled an extra element

        if window:
            # A restart discards one pending result after a decline at 1278.
            discarded = int(bool(restart) and pattern == [1278])
            assert attempts == n + discarded - int(restart == "cursor"), attempts
            if fixed:
                count = dll.test_take_launches()
                print(pattern, restart, "pool launches", count, flush=True)
                assert count == (2 if restart else 1), (pattern, restart, count)
                # Without a second sample, element 2559 is inside [2304, 3328).
                expected = {(1278,): 1, (1279, 2559): 768}
                assert hits == (0 if restart else expected.get(tuple(pattern), 0)), hits
            else:
                assert hits > 0 or not pattern
        return data, force.view(np.uint64), plastic, declines

    a = simulate(False)
    b = simulate(True)
    assert a[3] == b[3] == [i for i in pattern if active[i]]
    for before, after in zip(a[:3], b[:3]):
        assert np.array_equal(before, after)


if __name__ == "__main__":
    c.WinDLL(r"C:\Windows\System32\msvcr100.dll")
    lib = c.WinDLL(str(Path(sys.argv[1]).resolve()))
    assert lib.sfm_init() == 4
    lib.sfm_eval.argtypes = [c.c_void_p, c.c_int]
    lib.sfm_eval_window.argtypes = [c.c_void_p, c.c_int, c.c_void_p, c.c_int, c.c_int]
    if "--fixed-clock" in sys.argv:
        for cases in ([], [1278], [1279, 2559], [1279, 2303]):
            test_pass(lib, 4, cases, fixed=True)
        for change in ("new", "params", "cursor", "nonpoint"):
            test_pass(lib, 4, [1279], fixed=True, restart=change)
        test_pass(lib, 4, [1278], fixed=True, restart="new")
        print("PASS: deterministic dispatch counts and exact serial results")
        sys.exit(0)
    for nt in (1, 2, 4, 8):
        for cases in ([], [0, 1, 3, 254, 255, 256, 257, 511, 512, 534], list(range(0, 535, 2))):
            test_pass(lib, nt, cases)
        print(nt, "threads: exact element bytes, shared forces, plastic flags and declines")
