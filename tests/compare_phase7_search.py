"""Audit a completed, DLL-free, monitored SRM search resumed from gravity.

The expected interval is an optional postcondition. No model or workbook is edited.
"""
import argparse
from itertools import groupby
import json
import math
from pathlib import Path

if __package__:
    from .compare_phase7_progress import fields, read_csv, replay
    from .elapsed_log import elapsed_seconds, unwrap_timer_elapsed
else:
    from compare_phase7_progress import fields, read_csv, replay
    from elapsed_log import elapsed_seconds, unwrap_timer_elapsed


def settings(path):
    return dict(s.split("=", 1) for s in path.read_text(encoding="cp932").splitlines() if "=" in s)


def match(a, b):
    return math.isclose(float(a), float(b), rel_tol=0, abs_tol=1e-10)


def check(folder, expect=None, *, full=False):
    meta = settings(folder / "stg02_SRM/meta.txt")
    info = settings(folder / "perf_summary.txt")
    assert meta["STATUS"] == "SUCCESS" and meta["SRM_REQUEST"].startswith("SRM_REQUEST_V5;")
    policy = fields(meta["SRM_REQUEST"])
    mode = policy["search_progress"]
    assert mode in ("STOP", "OBSERVE") and float(policy["fixed_fs"]) == 0
    assert info["NativeDLL"] == "VBA(OFF_SELECTED);band_fast=VBA(OFF_SELECTED)"
    assert info["NativeMat"] == "VBA(OFF_SELECTED)"
    log = read_csv(folder / "run.log", named=False)
    trials = [r for r in log if len(r) > 10 and r[2] == "SRM試行" and r[9] in {"TRY", "PASS", "FAIL"}]
    perf = read_csv(folder / "perf_summary.csv")
    groups = [list(rows) for _, rows in groupby(read_csv(folder / "increment_summary.csv"), lambda x: x["trial_id"])]
    assert trials
    search_start = trials[0]
    results, passed, failed = [], [], []
    if full:
        if __package__:
            from .compare_phase7_full import prepare_full
        else:
            from compare_phase7_full import prepare_full
        trials, perf, groups, gravity, reuse = prepare_full(folder, log, trials, perf, groups, info)
        results.append(reuse)
        passed.append(1.0)
    else:
        assert any(len(r) > 10 and r[9] == "LOAD" and "STG01_GRAVITY" in r[10].upper() for r in log)
    events = []
    for event in read_csv(folder / "solver_events.csv"):
        name = event["event"]
        assert name not in {"P7_INITIAL_STEP", "P7_EARLY_CUTBACK", "P7_PROBE", "P7_PROBE_NONCONVERGED",
                            "P7_BASELINE_REPLAY", "REUSED_FAILURE", "SRM_NUMERICAL_ABORT"}
        if name == "P7_SEARCH_ACTIVE":
            events.append([])
        if events:
            events[-1].append(event)
    assert len(trials) == 2 * len(perf) and len(groups) == len(perf) == len(events) > 0
    assert len(set(g[0]["trial_id"] for g in groups)) == len(groups)
    for index, (attempts, stream, row) in enumerate(zip(groups, events, perf)):
        start, end = trials[2*index:2*index+2]
        fs = float(attempts[0]["fs"])
        assert all(match(r["fs"], fs) and r["srm_stage"] == "2" for r in attempts)
        assert start[9] == "TRY" and end[9] in ("PASS", "FAIL")
        assert start[5] == end[5] == row["fs"] and abs(float(start[5]) - fs) <= .0005000001
        seconds = elapsed_seconds(start, end)
        assert abs(seconds - unwrap_timer_elapsed(row["elapsed_s"], seconds)) < 2
        plan = fields(stream[0]["detail"])
        names = [e["event"] for e in stream]
        assert match(plan["fs"], fs) and plan["mode"] == mode and names.count("P7_PROGRESS_ACTIVE") == 1
        monitor = fields(stream[names.index("P7_PROGRESS_ACTIVE")]["detail"])
        assert monitor["mode"] == mode and match(monitor["fs"], fs) and monitor["version"] == "1"
        steps, windows = replay(attempts)
        actual = [e for e in stream if e["event"] == "P7_PROGRESS_WINDOW"]
        assert len(actual) == len(windows)
        for event, expected in zip(actual, windows):
            detail = fields(event["detail"])
            assert detail["mode"] == mode and detail["version"] == "1" and int(event["inc"]) == expected["last"]
            for key, value in expected.items():
                if isinstance(value, float):
                    assert math.isclose(float(detail[key].replace(",", ".")), value, rel_tol=1e-7, abs_tol=1e-11)
                else:
                    assert detail[key] == ("NA" if value is None else str(value))
        candidate = next((w["last"] for w in windows if w["event"] == "WOULD_STOP"), None)
        stop = mode == "STOP" and candidate is not None
        deferred = stop and plan["defer"] == "True"
        assert names.count("P7_SEARCH_DEFER") == names.count("P7_PROGRESS_STOP") == int(deferred)
        assert names.count("P7_SEARCH_CONFIRM") == int(stop and not deferred)
        if deferred:
            assert index + 1 < len(groups)
            assert passed and max(passed) < float(groups[index+1][0]["fs"]) < fs
        classification = row["trial_classification"]
        load = steps[-1][0] if steps else 0.
        assert (end[9] == "PASS") == match(load, 1) == (classification == "CONVERGED")
        assert (classification == "LOW_LOAD_PROGRESS") == deferred
        if end[9] == "FAIL":
            assert "class=" + classification in end[10]
        if deferred:
            assert passed and fs > max(passed) and candidate == len(steps)
            assert row["failure_kind"] == "ACCEPTED_PROGRESS_STALL" and attempts[-1]["outcome"] == "ACCEPT"
        elif classification == "CONVERGED":
            passed.append(fs)
        else:
            assert classification == "NONCONVERGENCE_BOUNDARY" and attempts[-1]["outcome"] == "FINAL_FAILURE"
            failed.append(fs)
        newton = sum(int(x["newton"]) for x in attempts)
        factors = sum(int(x["factorizations"]) for x in attempts)
        assert int(row["newton"]) == newton and int(row["inc"]) == len(steps) and int(row["factor"]) == factors
        results.append(dict(fs=fs, classification=classification, seconds=seconds, accepted=len(steps),
                            load_pct=100*load, newton=newton, factorizations=factors, candidate=candidate,
                            deferred=deferred, continued=stop and not deferred,
                            next_fs=float(groups[index+1][0]["fs"]) if index+1 < len(groups) else None,
                            windows=len(windows), relative_residual=float(attempts[-1]["relative_residual"]),
                            cutbacks=sum(x["outcome"] == "CUTBACK" for x in attempts)))
    low, high, mid, width, flag, kind, count = meta["FOS"].split(",")
    assert int(count) == len(results) == int(info["SRMTrialCount"])
    assert kind == info["FOS_INTERPRETATION"] and passed and match(low, max(passed))
    assert match(meta["FSS"], low) and match(info["FOS_PASS_EXACT"], low)
    if kind == "NUMERICAL_BRACKET":
        assert flag == "1" and failed and match(high, min(failed)) and float(high) > float(low)
        assert match(float(high) - float(low), width) and match((float(high) + float(low))/2, mid)
        assert match(info["FOS_FAIL_EXACT"], high) and match(info["FOS_WIDTH_EXACT"], width)
        assert float(width) <= float(policy["tol"]) + 1e-10
    else:
        assert kind == "LOWER_BOUND" and flag == "0" and not failed and match(low, policy["fmax"])
    if expect is not None:
        assert kind == "NUMERICAL_BRACKET" and match(low, expect[0]) and match(high, expect[1]), meta["FOS"]
    report = dict(mode=mode, interpretation=kind, lower=float(low), upper=float(high) if flag == "1" else None,
                  seconds=elapsed_seconds(search_start, trials[-1]), trials=results)
    if full:
        report["gravity"] = gravity
    return report


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("folder", type=Path)
    parser.add_argument("--expect-bracket", type=float, nargs=2, metavar=("PASS", "FAIL"))
    args = parser.parse_args()
    print(json.dumps(check(args.folder, args.expect_bracket), indent=2))
