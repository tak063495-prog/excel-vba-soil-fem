"""Audit Phase 8 EXSSAS 1 m full runs against a full reference on the same backend."""
import argparse
from collections import Counter
import json
from pathlib import Path

if __package__:
    from .compare_phase7_progress import fields, read_csv
    from .compare_phase7_search import check, settings
else:
    from compare_phase7_progress import fields, read_csv
    from compare_phase7_search import check, settings


def accepted(folder):
    rows = read_csv(folder / "increment_summary.csv")
    keys = ("fs", "increment", "lambda_start", "lambda_target", "iterations", "relative_residual")
    return [tuple(row[k] for k in keys) for row in rows if row["accepted"] == "True"]


def audit(folder, backend, *, phase8=True):
    """Check search, native calls, load windows, actual depths and cache data."""
    report = check(folder, full=True, expect_stop=(1.25, 1.275), backend=backend)
    assert report["mode"] == "STOP" and report["upper"] is None
    assert [(round(t["fs"], 3), t["classification"]) for t in report["trials"]] == [
        (1.0, "PASS_REUSED"), (1.1, "CONVERGED"), (1.2, "CONVERGED"),
        (1.3, "NONCONVERGENCE_BOUNDARY"), (1.25, "CONVERGED"), (1.275, "LOW_LOAD_PROGRESS")]
    meta = settings(folder / "stg02_SRM/meta.txt")
    policy = fields(meta["SRM_REQUEST"])
    assert float(policy["scan"]) == .1 and float(policy["tol"]) == .025
    rows = read_csv(folder / "increment_summary.csv")
    events = read_csv(folder / "solver_events.csv")
    info = settings(folder / "perf_summary.txt")
    assert int(info["NewtonIterationCount"]) == sum(int(row["newton"]) for row in rows)
    assert int(info["FactorizationCount"]) == sum(int(row["factorizations"]) for row in rows)
    report["newton"] = int(info["NewtonIterationCount"])
    report["factorizations"] = int(info["FactorizationCount"])
    report["factor_seconds"] = int(info["TimeFactorization_ms"]) / 1000
    report["native"] = info["NativeDLL"]
    report["accepted"] = len(accepted(folder))
    report["cache_hits"] = sum(e["event"] == "P7_FACTOR_REUSE" for e in events)
    assert ("p8_steps" in policy) == phase8
    if not phase8:
        assert not any(e["event"].startswith("P8_") for e in events)
        return report
    assert policy["p8_steps"] == policy["inherit"] == policy["predict"] == "1"
    depths = {}
    for row in rows:
        if row["increment"] == "1" and row["srm_stage"] == "2":
            fs = round(float(row["fs"]), 3)
            depth = int(row["retry_count"])
            assert abs(float(row["lambda_target"]) - .1 / 2**depth) < 1e-12
            depths.setdefault(fs, []).append(depth)
    assert depths == {1.1: [0], 1.2: [0, 1], 1.3: list(range(9)), 1.25: [0, 1, 8], 1.275: [8]}, depths
    counts = Counter()
    stored, released, size = {}, set(), {}
    for event in events:
        name, fs, data = event["event"], float(event["fs"]), fields(event["detail"])
        counts[name] += 1
        if name == "P8_PREDICT":
            assert fs == 1.25 and int(data["matched"]) >= 12 and int(data["depth"]) == 8
        if name == "P8_INHERIT":
            assert fs == 1.275 and float(data["from_fs"]) == 1.25 and int(data["depth"]) == 8
        if name == "P8_CACHE_STORE":
            assert fs not in released and data["sparse"] == "True"
            slot, nz = int(data["slot"]), int(data["nnz"])
            assert 0 <= slot < 5 and slot not in stored.setdefault(fs, set())
            stored[fs].add(slot)
            assert int(data["bytes"]) == 8 * 49136 * 532 + 12 * nz
            size[fs] = size.get(fs, 0) + int(data["bytes"])
        if name == "P7_FACTOR_REUSE":
            assert fs not in released and int(data["iteration"]) in stored[fs]
        if name == "P8_CACHE_RELEASE":
            assert fs not in released and int(event["inc"]) == 1 and int(data["slots"]) == len(stored[fs])
            released.add(fs)
    assert counts["P8_PREDICT"] == counts["P8_INHERIT"] == 1
    assert counts["P8_VERIFY"] == counts["P8_BACKFILL"] == counts["P7_FACTOR_DISABLED"] == 0
    assert released == {1.1, 1.2, 1.25, 1.275} and set(stored) == released | {1.3}
    assert all(slots == {0, 1} for slots in stored.values()), stored
    assert max(size.values()) <= 512 * 2**20
    report["max_cache_bytes"] = max(size.values())
    report["depths"] = {str(k): v for k, v in depths.items()}
    return report


def compare(reference, candidate, backend):
    before = audit(reference, backend, phase8=False)
    after = audit(candidate, backend)
    assert accepted(reference) == accepted(candidate), "accepted path differs"
    assert before["newton"] - after["newton"] == 700
    return dict(before=before, after=after)


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("folder", type=Path)
    parser.add_argument("--backend", choices=("VBA", "AUTO", "STRICT"), required=True)
    parser.add_argument("--reference", type=Path)
    args = parser.parse_args()
    output = (compare(args.reference, args.folder, args.backend) if args.reference
              else audit(args.folder, args.backend))
    print(json.dumps(output, indent=2))
