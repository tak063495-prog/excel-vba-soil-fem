"""Verify both EXSSAS 1m fixed-Fs composite runs against archived baseline logs."""
import argparse
import csv
import json
import math
from pathlib import Path
from statistics import median

if __package__:
    from .compare_phase7_f130 import FILES, compare, digest, read, require
    from .elapsed_log import elapsed_seconds
else:
    from compare_phase7_f130 import FILES, compare, digest, read, require
    from elapsed_log import elapsed_seconds


def fields(detail):
    return dict(item.split("=", 1) for item in detail.split(";") if "=" in item)


def table(folder, name, fs):
    with (folder / name).open(encoding="cp932", newline="") as source:
        return [row for row in csv.DictReader(source) if float(row["fs"]) == float(fs)]


def audit(folder, fs):
    rows = [r for r in read(folder / "run.log") if len(r) >= 11]
    starts = [r for r in rows if r[9] == "TRY"]
    require(len(starts) == 1 and starts[0][5] == fs, "expected one trial at Fs=" + fs)
    require(any(r[9] == "FIXED" and r[10].startswith("Fs=" + fs + " ") for r in rows), "not fixed")
    require(any(r[9:11] == ["NATIVE", "NativeDLL=VBA(OFF_SELECTED);band_fast=VBA(OFF_SELECTED)"]
                for r in rows), "unexpected band solver")
    require(any(r[9:11] == ["NATIVE", "NativeMat=VBA(OFF_SELECTED)"] for r in rows), "unexpected material")
    ends = [r for r in rows if r[2] == starts[0][2] and r[9] in ("PASS", "FAIL")]
    require(len(ends) == 1 and ends[0][5] == fs, "missing or duplicate trial result")
    require(ends[0][9] == ("PASS" if fs == "1.200" else "FAIL"), "unexpected verdict at " + fs)
    stats = [fields(r[10]) for r in rows if r[2] == "PERF" and r[5] == fs and r[9] == ends[0][9]]
    require(len(stats) == 1, "missing performance counters")
    events = [r for r in read(folder / "solver_events.csv") if len(r) >= 7]
    require(not any(r[5] == "P7_BASELINE_REPLAY" for r in events), "duplicate replay")
    require(sum(r[5] == "P7_ACTIVE" and "median=15-19/6-10" in r[6] for r in events) == 1,
            "composite gate not active")
    windows, records, early = [], [], []
    for row in events:
        event, data = row[5], fields(row[6])
        if event == "CUTBACK":
            records = []
        elif event == "INCREMENT_POTENTIAL_DESCENT":
            records.append(float(data["relative_residual"]))
        elif event == "P7_MEDIAN":
            require(row[3] == fs and len(records) == 19 and int(data["retry"]) == len(windows),
                    "wrong sample count or stale median")
            d = median(records[14:19]) / median(records[5:10])
            require(math.isclose(d, float(data["D"]), rel_tol=1e-11), "logged D differs from accepted records")
            windows.append(data)
        elif event == "P7_EARLY_CUTBACK":
            require(len(windows) == 2 and data["D"] == windows[-1]["D"] and float(data["D"]) >= 1
                    and windows[-1]["prefix"] == "1" and int(data["matched"]) >= 12
                    and 20 <= int(data["iteration"]) <= 44 and int(data["since_best"]) >= 6
                    and float(data["rebound"]) >= 2 and float(data["best"]) > 4e-5,
                    "shortcut without composite evidence")
            early.append(data)
    require(len(windows) == 2, "missing first attempt or retry window")
    jumps = [r for r in events if r[5] == "P7_PROBE"]
    if fs == "1.200":
        require(not early and not jumps and float(windows[-1]["D"]) < 1 and windows[-1]["prefix"] == "0",
                "improving control trial was shortened or has unexpected history")
        require(not any(r[5] in ("P7_INITIAL_STEP", "P7_PROBE_NONCONVERGED") for r in events),
                "control did not take the full path")
    else:
        require(len(early) == len(jumps) == 1 and any(r[5] == "P7_PROBE_NONCONVERGED" for r in events),
                "expected single shortened path")
    end_state = dict(accepted_plastic=stats[0]["plastic"], accepted_umax=float(stats[0]["umax"]))
    if fs == "1.300":
        rejected = [fields(r[6]) for r in events if r[5] == "REJECTED_ATTEMPT"]
        require(len(rejected) == 3 and rejected[1]["reason"] == "P7_EARLY_CUTBACK",
                "unexpected rejected attempts")
        end_state["last_rejected_plastic_points"] = int(rejected[-1]["plastic_points"])
        end_state["last_rejected_umax"] = float(rejected[-1]["umax"])
    return dict(fs=fs, verdict=ends[0][9], start=starts[0][0], end=ends[0][0],
                elapsed_s=elapsed_seconds(starts[0], ends[0]),
                medians=windows, early=early, newton=int(stats[0]["newton"]), factor=int(stats[0]["factor"]),
                residual=float(ends[0][8]), **end_state)


def residual_history(folder):
    attempts, values = [], []
    for row in read(folder / "solver_events.csv"):
        if len(row) < 7 or row[2:5] != ["SRM", "1.300", "1"]:
            continue
        if row[5] == "INCREMENT_POTENTIAL_DESCENT":
            values.append(float(fields(row[6])["relative_residual"]))
        elif row[5] == "CUTBACK":
            attempts.append(values)
            values = []
    return attempts


def verify(search, baseline, case120, case130):
    for name in FILES:
        require(digest(case120 / "stg01_GRAVITY" / name) == digest(case130 / "stg01_GRAVITY" / name),
                "different input checkpoint " + name)
    control = audit(case120, "1.200")
    test = audit(case130, "1.300")
    ref, got = [table(folder, "increment_summary.csv", "1.200") for folder in (search, case120)]
    require(len(got) == len(ref) and len(ref) > 1 and float(got[-1]["lambda_target"]) == 1.0
            and got[-1]["accepted"] == "True", "incomplete control")
    for i, (a, b) in enumerate(zip(ref, got)):
        for key in ("lambda_start", "lambda_target", "accepted", "outcome", "iterations"):
            require(a[key] == b[key], f"Fs=1.200 attempt {i+1} mismatch: {key}")
    control["matching_attempts"] = len(got)
    control["baseline_end_residual"] = float(ref[-1]["relative_residual"])
    control["end_residual"] = float(got[-1]["relative_residual"])
    control["max_abs_attempt_residual_delta"] = max(abs(float(a["relative_residual"]) - float(b["relative_residual"]))
                                                    for a, b in zip(ref, got))
    control["baseline_umax"] = float(table(search, "perf_summary.csv", "1.200")[0]["umax"])
    prev = [fields(r[10]) for r in read(search / "run.log")
            if len(r) >= 11 and r[2] == "PERF" and r[5] == "1.200" and r[9] == "PASS"]
    require(len(prev) == 1 and control["accepted_plastic"] == prev[0]["plastic"]
            and control["accepted_umax"] == control["baseline_umax"], "different Fs=1.200 plastic count or peak displacement")
    require(math.isclose(control["baseline_end_residual"], control["end_residual"], rel_tol=1e-6),
            "different final residual at Fs=1.200")
    comparison = compare(baseline, case130)
    full, short = residual_history(baseline), residual_history(case130)
    require(len(full) == 9 and len(short) == 3 and len(short[1]) == 19, "unexpected attempt counts")
    require(short == [full[1], full[2][:19], full[-1]], "different Fs=1.300 residual histories")
    comparison["matching_residuals"] = sum(map(len, short))
    comparison["saving_pct"] = round(100 * (1 - comparison["probe"]["seconds_to_last_cutback"]
                                           / comparison["baseline"]["seconds_to_last_cutback"]), 3)
    return dict(control=control, test=test, comparison=comparison)


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    for key in ("search", "baseline", "case120", "case130"):
        parser.add_argument(key, type=Path)
    args = parser.parse_args()
    print(json.dumps(verify(**vars(args)), indent=2))
