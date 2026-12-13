"""Compare EXSSAS F130 logs without starting Excel or changing either verdict."""
import argparse
import csv
import hashlib
import json
from pathlib import Path

if __package__:
    from .elapsed_log import elapsed_seconds
else:
    from elapsed_log import elapsed_seconds

FILES = ("dof.csv", "gauss.csv", "meta.txt", "node.csv", "plastic_cumulative.csv")
EVENTS = {"INCREMENT_POTENTIAL_DESCENT", "SYMMETRIC_CORRECTION_ACCEPT", "REJECTED_ATTEMPT", "CUTBACK"}


def require(condition, message):
    if not condition:
        raise ValueError(message)


def digest(path):
    return hashlib.sha256(path.read_bytes()).hexdigest()


def read(path):
    with path.open(encoding="cp932", newline="") as src:
        return list(csv.reader(src))[1:]


def trial(folder, probe):
    rows = read(folder / "run.log")
    starts = [row for row in rows if len(row) >= 11 and row[9] == "TRY"]
    require(len(starts) == 1 and starts[0][5] == "1.300", "expected one Fs=1.300 trial")
    require(any(row[9:11] == ["NATIVE", "NativeDLL=VBA(OFF_SELECTED);band_fast=VBA(OFF_SELECTED)"]
                for row in rows), "expected VBA band solver")
    require(any(row[9:11] == ["NATIVE", "NativeMat=VBA(OFF_SELECTED)"] for row in rows), "expected VBA material")
    require(any(row[9] == "FIXED" and row[10].startswith("Fs=1.300 ") for row in rows if len(row) >= 11),
            "fixed Fs required")
    history, current = [], []
    replay = False
    active = False
    for row in read(folder / "solver_events.csv"):
        if len(row) < 7:
            continue
        event = row[5]
        if event == "P7_BASELINE_REPLAY":
            replay = True
            break
        if event == "P7_ACTIVE":
            active = True
        if event in EVENTS:
            require(row[2:5] == ["SRM", "1.300", "1"], "unexpected stage, Fs or accepted increment")
            current.append(row)
            if event == "CUTBACK":
                require(len(current) > 2 and current[-2][5] == "REJECTED_ATTEMPT", "incomplete cutback")
                history.append(current)
                current = []
    require(active == probe and (probe or not replay), "wrong role")
    cuts = [row for row in rows if row[9:10] == ["CUTBACK"] and row[2] == "PERF_TRACE"]
    require(history and len(cuts) >= len(history), "missing trace")
    last = cuts[len(history) - 1]
    require(last[5:8] == ["1.300", "1", "50"] and "lambda_target=0.000390625000;" in history[-1][-2][6],
            "not the final full 50-iteration target")
    require("class=GLOBAL_ITERATION_LIMIT;" in history[-1][-2][6], "not an iteration-limit rejection")
    verdicts = [row for row in rows if len(row) >= 11 and row[2] == starts[0][2] and row[9] in ("PASS", "FAIL")]
    if not probe:
        require(len(history) == 9 and len(cuts) == 9 and len(verdicts) == 1 and verdicts[0][9] == "FAIL"
                and "Fs=1.300 class=NONCONVERGENCE_BOUNDARY cause=GLOBAL_ITERATION_LIMIT" in verdicts[0][10],
                "missing complete baseline failure")
    elif not replay:
        require(len(verdicts) == 1 and verdicts[0][9] == "FAIL" and "class=PROBE_NONCONVERGED " in verdicts[0][10],
                "missing probe-only outcome")
    stats = dict(item.split("=", 1) for item in last[10].split(";") if "=" in item)
    require(stats["inc"] == "0" and float(stats["lambda_now"]) == 0, "load already accepted")
    return history[-1], dict(cutbacks=len(history), iterations=int(stats["newton"]), factors=int(stats["factor"]),
                             seconds_to_last_cutback=elapsed_seconds(starts[0], last),
                             legacy_replay_excluded=replay, relative_residual=last[8])


def compare(baseline, probe):
    for name in FILES:
        require(digest(baseline / "stg01_GRAVITY" / name) == digest(probe / "stg01_GRAVITY" / name),
                "different gravity file: " + name)
    ref, a = trial(baseline, False)
    got, b = trial(probe, True)
    require(ref == got, "different final recorded events")
    return dict(baseline=a, probe=b, identical_final_events=len(ref),
                scope="Recorded final attempt only. No verdict transfer or standalone boundary determination.")


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("baseline", type=Path)
    parser.add_argument("probe", type=Path)
    args = parser.parse_args()
    print(json.dumps(compare(args.baseline, args.probe), indent=2))
