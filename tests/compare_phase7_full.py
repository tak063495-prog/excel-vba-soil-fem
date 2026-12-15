"""Check a fresh gravity stage and the monitored automatic SRM search that follows it."""
import argparse
import json
from pathlib import Path

if __package__:
    from .compare_phase7_progress import replay
    from .compare_phase7_search import check as check_search, match, settings
    from .elapsed_log import elapsed_seconds
else:
    from compare_phase7_progress import replay
    from compare_phase7_search import check as check_search, match, settings
    from elapsed_log import elapsed_seconds


def prepare_full(folder, log, trials, perf, groups, info):
    """Split full-session records into gravity, reuse, and ordinary SRM data."""
    assert not any(len(r) > 9 and r[9] == "LOAD" for r in log), "unexpected checkpoint resume"
    assert len(perf) >= 3 and len(groups) >= 2 and len(trials) >= 4
    meta = settings(folder / "stg01_GRAVITY/meta.txt")
    assert (meta["STAGE"], meta["KIND"], meta["STATUS"], meta["GRAVITY"]) == ("1", "GRAVITY", "SUCCESS", "1")
    stages = [r for r in log if len(r) > 10 and r[9] == "RUN" and r[4] in ("GRAVITY", "SRM")]
    assert [(r[3], r[4]) for r in stages] == [("1", "GRAVITY"), ("2", "SRM")]
    done = [r for r in log if len(r) > 10 and r[2:5] == ["PERF", "1", "GRAVITY"] and r[9] == "PASS"]
    assert len(done) == 1 and log.index(stages[0]) < log.index(done[0]) < log.index(stages[1]) < log.index(trials[0])
    assert all(r["srm_stage"] == "0" and r["kind"] == "GRAVITY" and match(r["fs"], 1) for r in groups[0])
    steps, _ = replay(groups[0])
    assert steps and match(steps[-1][0], 1) and groups[0][-1]["outcome"] == "ACCEPT"
    assert int(meta["LASTINC"]) == len(steps) == int(perf[0]["inc"])
    for row in perf[:2]:
        assert match(row["fs"], 1) and row["numerical_status"] == "CONVERGED"
    for key, col in (("newton", "newton"), ("factor", "factorizations")):
        assert int(perf[0][key]) == sum(int(r[col]) for r in groups[0])
    gravity = dict(seconds=elapsed_seconds(stages[0], done[0]), accepted=len(steps),
                   newton=int(perf[0]["newton"]), factorizations=int(perf[0]["factor"]),
                   relative_residual=steps[-1][3], load_pct=100*steps[-1][0])
    assert int(info["Fs1ReuseCount"]) == 1
    assert all(int(perf[1][k]) == 0 for k in ("inc", "newton", "factor"))
    assert trials[0][9] == "TRY" and trials[1][9] == "PASS" and all(match(r[5], 1) for r in trials[:2])
    assert "REUSE_FROM_GRAVITY" in trials[0][10] and "PASS_REUSED_FROM_GRAVITY" in trials[1][10]
    reuse = dict(fs=1.0, classification="PASS_REUSED", seconds=elapsed_seconds(*trials[:2]),
                 newton=0, factorizations=0, accepted=0, load_pct=100.0)
    return trials[2:], perf[2:], groups[1:], gravity, reuse


def check(folder, expect=None, *, expect_stop=None):
    return check_search(Path(folder), expect, full=True, expect_stop=expect_stop)


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("folder", type=Path)
    expected = parser.add_mutually_exclusive_group()
    expected.add_argument("--expect-bracket", type=float, nargs=2, metavar=("PASS", "FAIL"))
    expected.add_argument("--expect-stop", type=float, nargs=2, metavar=("PASS", "STALLED"))
    args = parser.parse_args()
    print(json.dumps(check(args.folder, args.expect_bracket, expect_stop=args.expect_stop), indent=2))
