"""Validate a completed fixed-Fs DAVIS/GRAVITY Phase 7 run from exported logs.

Usage: py tests/compare_phase7_progress.py <book_out> --mode STOP --fs 1.275
Works on a single fixed-Fs trial. Supply --mode OFF for the baseline.
"""
import argparse
import csv
import json
import math
from pathlib import Path
from statistics import median

if __package__:
    from .elapsed_log import elapsed_seconds, unwrap_timer_elapsed
else:
    from elapsed_log import elapsed_seconds, unwrap_timer_elapsed


def read_csv(path, *, named=True):
    with path.open(encoding="cp932", newline="") as stream:
        if named:
            return list(csv.DictReader(stream))
        return list(csv.reader(stream))[1:]


def fields(detail):
    return dict(kv.split("=", 1) for kv in detail.split(";") if "=" in kv)


def replay(attempts):
    """Independent window calculation using committed loads and grouped attempt costs."""
    steps = []
    pending = 0
    previous = 0.0
    for pos, row in enumerate(attempts):
        assert int(row["increment"]) == len(steps) + 1
        assert abs(float(row["lambda_start"]) - previous) < 1e-10
        assert int(row["newton"]) >= 0
        pending += int(row["newton"])
        if row["accepted"] != "True":
            assert row["outcome"] != "ACCEPT"
            continue
        target = float(row["lambda_target"])
        assert previous < target <= 1.0 + 1e-12 and row["outcome"] == "ACCEPT"
        steps.append((target, target - previous, pending, float(row["relative_residual"]), pos))
        previous = target
        pending = 0

    windows = []
    streak = []
    candidate = None
    for end in range(9, len(steps) + 1, 8):
        load = steps[end - 1][0]
        if load >= .99:
            break
        block = steps[end - 8:end]
        first = steps[0][1]
        gain = sum(t[1] for t in block)
        work = sum(t[2] for t in block)
        speed = gain / work if work else None
        ratio = median(t[1] for t in block[-4:]) / first
        near = sum(t[3] >= .25 * 1e-5 for t in block)
        recovered = (all(t[1] >= first / 4 for t in block[-2:])
                     or all(t[3] <= .1 * 1e-5 for t in block[-2:]))
        hit = (gain <= .001 and work > 0 and speed <= 1e-5
               and ratio <= .125 and near >= 6 and not recovered)
        if hit:
            streak.append(work)
        else:
            streak.clear()
        recent = sum(streak[-3:])
        if len(streak) >= 3 and recent >= 100:
            if candidate:
                event = "PERSIST"
            else:
                event = "WOULD_STOP" if load <= .01 else "SIGNAL_ONLY"
                candidate = end
        elif len(streak) == 1:
            event = "WATCH"
        else:
            event = "CONFIRM" if hit else "CLEAR"
        windows.append(dict(event=event, first=end-7, last=end, h1=first,
                            gain=gain, newton=work, per_newton=speed, step_ratio=ratio,
                            near=near, recover=recovered, streak=len(streak),
                            recent_newton=recent, **{"lambda": load}))
    return steps, windows


def check(folder, mode, fs):
    attempts = read_csv(folder / "increment_summary.csv")
    events = read_csv(folder / "solver_events.csv")
    perf = read_csv(folder / "perf_summary.csv")
    log = read_csv(folder / "run.log", named=False)
    assert attempts and len(perf) == 1
    assert all(abs(float(r["fs"]) - fs) < 1e-10 and r["srm_stage"] == "2" for r in attempts)
    trial = [x for x in log if len(x) > 10 and x[2] == "SRM試行" and x[9] in ("TRY", "PASS", "FAIL")]
    assert len(trial) == 2 and trial[0][9] == "TRY" and trial[1][9] in ("PASS", "FAIL")
    seconds = elapsed_seconds(trial[0], trial[1])
    summary = perf[0]
    assert abs(seconds - unwrap_timer_elapsed(summary["elapsed_s"], seconds)) < 2.0
    steps, expected = replay(attempts)
    newton = sum(int(r["newton"]) for r in attempts)
    assert int(summary["newton"]) == newton and int(summary["inc"]) == len(steps)
    assert int(summary["factor"]) == sum(int(r["factorizations"]) for r in attempts)

    def selected(name):
        return [x for x in events if x["event"] == name]

    assert not selected("P7_BASELINE_REPLAY")
    assert len(selected("P7_ACTIVE")) == 1
    active = selected("P7_PROGRESS_ACTIVE")
    if mode != "OFF":
        assert len(active) == 1
        setting = fields(active[0]["detail"])
        assert setting["mode"] == mode and setting["version"] == "1"
        assert abs(float(setting["fs"].replace(",", ".")) - fs) < 1e-10
    else:
        assert not any(x["event"].startswith("P7_PROGRESS_") for x in events)

    actual = selected("P7_PROGRESS_WINDOW")
    assert len(actual) == (len(expected) if mode != "OFF" else 0)
    for row, ref in zip(actual, expected):
        got = fields(row["detail"])
        assert int(row["inc"]) == ref["last"] and got["mode"] == mode and got["version"] == "1"
        for key, value in ref.items():
            if isinstance(value, float):
                assert math.isclose(float(got[key].replace(",", ".")), value, rel_tol=1e-7, abs_tol=1e-11), (key, value, got)
            else:
                assert got[key] == ("NA" if value is None else str(value)), (key, value, got)
    would = next((x["last"] for x in expected if x["event"] == "WOULD_STOP"), None)
    stopped = mode == "STOP" and would is not None
    for name in ("P7_PROGRESS_STOP", "FIXED_FS_PROGRESS_STOP"):
        assert len(selected(name)) == int(stopped), name

    classification = summary["trial_classification"]
    passed = trial[1][9] == "PASS"
    load = steps[-1][0] if steps else 0.
    assert passed == (load >= 1. - 1e-12) == (classification == "CONVERGED")
    assert stopped == (classification == "LOW_LOAD_PROGRESS")
    if stopped:
        assert summary["failure_kind"] == "ACCEPTED_PROGRESS_STALL"
        assert not selected("P7_PROBE_NONCONVERGED") and not selected("REUSED_FAILURE")
        assert attempts[-1]["outcome"] == "ACCEPT" and len(steps) == would
        assert not any(x["outcome"] == "FINAL_FAILURE" for x in attempts)
        stage = folder / "stg02_SRM"
        if (stage / "meta.txt").exists():
            meta = dict(x.split("=", 1) for x in (stage / "meta.txt").read_text(encoding="cp932").splitlines() if "=" in x)
            assert meta["STATUS"] == "FAIL" and int(meta["LASTINC"]) == len(steps)
            assert float(meta["FSS"]) == 0 and abs(float(meta["FS"]) - fs) < 1e-10
        assert all(not (stage / filename).exists() for filename in ("node.csv", "gauss.csv", "dof.csv"))
        assert "class=LOW_LOAD_PROGRESS" in trial[-1][10] and "cause=ACCEPTED_PROGRESS_STALL" in trial[-1][10]
    elif not passed:
        assert attempts[-1]["outcome"] == "FINAL_FAILURE"
    else:
        assert "STATUS=SUCCESS" in (folder / "stg02_SRM" / "meta.txt").read_text(encoding="cp932")
        assert would is None, "An eventually converged trial would be interrupted"
    return dict(fs=fs, mode=mode, classification=classification, seconds=seconds,
                newton=newton, accepted=len(steps), load_pct=load * 100, windows=len(actual),
                candidate=would if mode != "OFF" else None,
                first_watch=next((x["last"] for x in expected if x["event"] == "WATCH"), None)
                if mode != "OFF" else None)


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("folder", type=Path)
    parser.add_argument("--mode", choices=("OFF", "OBSERVE", "STOP"), required=True)
    parser.add_argument("--fs", type=float, required=True)
    args = parser.parse_args()
    print(json.dumps(check(args.folder, args.mode, args.fs), indent=2))
