"""Compare two copies of the GUI demo with the same settings in isolated Excel instances.

Usage: python tests/check_perf_phase5_excel.py BASE.xlsm CANDIDATE.xlsm EMPTY_DIR
Place each version beside its corresponding DLLs. Only disposable copies are run.
"""
import argparse
import json
from pathlib import Path
import tempfile

from zipfile import BadZipFile
from benchmark_pair import DEFAULT, check_pair


def run(src, dest, pinned):
    import check_perf_phase4_excel as p
    original = p.DRIVER
    marker = ' FEMWriteNumericSetting "NATIVE_SPARSE_DIRECT"'
    assert original.count(marker) == 1
    p.DRIVER = original.replace(marker, ' FEMWriteTextSetting "NATIVE_DLL", "AUTO"\n' + marker)
    try:
        result = p.run_one(src.resolve(), dest.resolve(), 1, "AUTO", 1, pinned=pinned)
    finally:
        p.DRIVER = original
    result["identity"] = pinned
    (dest / "result.json").write_text(json.dumps(result, indent=2), encoding="utf8")
    assert result["sparse_factor_calls"] > 0 and result["mat_eval_calls"] > 0, result
    print(dest.name, result["macro_wall_seconds"], result["eval_ms"], result["assemble_ms"], flush=True)
    return result


def check(a, b, exact=False):
    import check_perf_phase4_excel as p
    for key in ("solver_mode", "last_stage", "increments", "newton_iters",
                "factorizations", "factor_reuses", "sparse_factor_calls", "sparse_solve_calls"):
        assert a[key] == b[key], (key, a[key], b[key])
    left, right = Path(a["out_dir"]), Path(b["out_dir"])
    x, y, g, h, d, e, plastic = p.verify_checkpoints(left, right)
    print("max abs displacement / stress / DOF / cumulative plastic",
          abs(x[:, 3:5]-y[:, 3:5]).max(), abs(g[:, 2:6]-h[:, 2:6]).max(),
          abs(d-e).max(), plastic)
    for name in ("node.csv", "gauss.csv", "dof.csv", "plastic_cumulative.csv"):
        identical = p.sha256_file(left / name) == p.sha256_file(right / name)
        print(name, "identical" if identical else "within Phase 4 tolerances")
        if exact:
            assert identical, name


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("baseline", type=Path)
    parser.add_argument("candidate", type=Path)
    parser.add_argument("out", type=Path)
    parser.add_argument("--exact", action="store_true",
                        help="require byte equality, e.g. with single-thread sparse test builds")
    parser.add_argument("--manifest", type=Path, default=DEFAULT)
    args = parser.parse_args(argv)
    try:
        a, b = check_pair(args.baseline, args.candidate, "dll", args.manifest)
    except (ValueError, KeyError, OSError, BadZipFile) as exc:
        parser.error(str(exc))
    import win32com.client
    with tempfile.TemporaryDirectory(ignore_cleanup_errors=True) as cache:
        win32com.__gen_path__ = cache
        win32com.gen_py.__path__ = [cache]
        check(run(args.baseline, args.out / "base", a),
              run(args.candidate, args.out / "candidate", b), args.exact)


if __name__ == "__main__":
    main()
