"""Regression for #162 using the actual comparison entry points."""
import csv
from pathlib import Path
import tempfile
import unittest

if __package__:
    from .elapsed_log import elapsed_seconds, unwrap_timer_elapsed
    from .compare_phase7_composite import verify
    from .compare_phase7_f130 import FILES
else:
    from elapsed_log import elapsed_seconds, unwrap_timer_elapsed
    from compare_phase7_composite import verify
    from compare_phase7_f130 import FILES


def row(timestamp, timer):
    values = [timestamp, str(timer)]
    values.extend([""] * 9)
    return values


class ElapsedLogTests(unittest.TestCase):
    def test_same_day(self):
        self.assertEqual(elapsed_seconds(row("2026-12-13 08:00:00", 28800),
                                         row("2026-12-13 08:00:12", 28812.345)), 12.345)

    def test_midnight_under_one_day(self):
        self.assertEqual(elapsed_seconds(row("2026-12-13 23:59:59", 99.9),
                                         row("2026-12-14 00:00:01", 101.25)), 1.35)
        self.assertEqual(elapsed_seconds(row("2026-12-13 20:00:00", 100),
                                         row("2026-12-14 04:00:00", 28900)), 28800)

    def test_counter_wrap_within_same_date(self):
        self.assertEqual(elapsed_seconds(row("2026-12-13 08:00:00", 86399.875),
                                         row("2026-12-13 08:00:02", 1.125)), 1.25)

    def test_multiple_days_uses_date(self):
        self.assertEqual(elapsed_seconds(row("2026-12-13 08:00:00", 100),
                                         row("2026-12-15 12:00:00", 14500.125)), 187200.125)

    def test_reversed_is_rejected(self):
        with self.assertRaises(ValueError):
            elapsed_seconds(row("2026-12-13 08:00:01", 1), row("2026-12-13 07:59:59", 2))

    def test_invalid_timestamp_is_rejected(self):
        with self.assertRaises(ValueError):
            elapsed_seconds(row("not-a-date", 1), row("2026-12-13 00:00:02", 2))

    def test_same_second_negative_timer_is_rejected(self):
        with self.assertRaises(ValueError):
            elapsed_seconds(row("2026-12-13 08:00:00", 12),
                            row("2026-12-13 08:00:00", 11))

    def test_performance_timer_wrap_is_repaired(self):
        self.assertEqual(unwrap_timer_elapsed(14400, 100800), 100800)
        self.assertEqual(unwrap_timer_elapsed(12.5, 12.5), 12.5)

    def test_performance_timer_mismatch_is_rejected(self):
        with self.assertRaises(ValueError):
            unwrap_timer_elapsed(12.5, 100.0)

    def test_both_comparators_on_28h_and_8h_trials(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            full, control, probe = (root / n for n in ("full", "control", "probe"))
            make_trial(full, "1.300", 9, "2026-12-14 12:00:00", 14500)
            make_trial(control, "1.200", 2, "2026-12-14 12:00:00", 14500)
            make_trial(probe, "1.300", 3, "2026-12-13 16:00:00", 28900)
            # Reuse the synthetic F120 control as the matching search reference.
            results = verify(control, full, control, probe)
            self.assertEqual(results["control"]["elapsed_s"], 100800)
            self.assertEqual(results["test"]["elapsed_s"], 28800)
            comparison = results["comparison"]
            self.assertEqual(comparison["baseline"]["seconds_to_last_cutback"], 100800)
            self.assertEqual(comparison["probe"]["seconds_to_last_cutback"], 28800)
            self.assertEqual(comparison["saving_pct"], 71.429)


def make_trial(folder, fs, count, end, timer):
    gravity = folder / "stg01_GRAVITY"
    gravity.mkdir(parents=True)
    for name in FILES:
        (gravity / name).write_bytes(b"same input")

    def write(name, rows):
        with (folder / name).open("w", newline="", encoding="cp932") as f:
            csv.writer(f).writerows(rows)

    control, baseline = fs == "1.200", count == 9
    verdict = "PASS" if control else "FAIL"
    result = "NONCONVERGENCE_BOUNDARY" if baseline else "PROBE_NONCONVERGED"
    rows = [["time", "elapsed_s", "place", "stage", "kind", "Fs", "inc", "iter", "relres", "status", "message"]]
    events = [["ver", "stage", "kind", "fs", "inc", "event", "detail"]]

    def log(place, status, detail, final=False):
        stamp = [end, timer] if final else ["2026-12-13 08:00:00", 100]
        rows.append(stamp + [place, 2, "SRM", fs, 1, 50, .001, status, detail])

    def event(kind, detail=""):
        events.append(["v", 2, "SRM", fs, 1, kind, detail])

    log("SOLVER", "NATIVE", "NativeDLL=VBA(OFF_SELECTED);band_fast=VBA(OFF_SELECTED)")
    log("SOLVER", "NATIVE", "NativeMat=VBA(OFF_SELECTED)")
    log("SRM", "FIXED", "Fs=" + fs + " fixed")
    log("SRM", "TRY", "Fs=" + fs)
    if not baseline:
        event("P7_ACTIVE", "median=15-19/6-10")
    for i in range(count):
        for j in range(19):
            r = .5 if control and j >= 14 else 1
            event("INCREMENT_POTENTIAL_DESCENT", f"relative_residual={r}")
        if not baseline and i < 2:
            event("P7_MEDIAN", f"retry={i};D={r};prefix={int(not control)}")
        early = not baseline and not control and i == 1
        if early:
            event("P7_EARLY_CUTBACK", "D=1;matched=19;iteration=22;since_best=7;rebound=2;best=.001")
            event("P7_PROBE")
        reason = "P7_EARLY_CUTBACK" if early else "GLOBAL_ITERATION_LIMIT"
        event("REJECTED_ATTEMPT", "lambda_target=0.000390625000;class=GLOBAL_ITERATION_LIMIT;"
              f"plastic_points=10;umax=1;reason={reason}")
        event("CUTBACK", "retry")
        log("PERF_TRACE", "CUTBACK", "inc=0;lambda_now=0;newton=450;factor=423", i == count-1)
    if not baseline and not control:
        event("P7_PROBE_NONCONVERGED")
    log("SRM", verdict, f"Fs={fs} class={result} cause=GLOBAL_ITERATION_LIMIT", True)
    log("PERF", verdict, "plastic=10;umax=1;newton=450;factor=423", True)
    write("run.log", rows)
    write("solver_events.csv", events)
    if control:
        write("perf_summary.csv", [["fs", "umax"], [fs, 1]])
        write("increment_summary.csv", [
            ["fs", "lambda_start", "lambda_target", "accepted", "outcome", "iterations", "relative_residual"],
            [fs, 0, .5, True, "ACCEPT", 1, .001], [fs, .5, 1, True, "ACCEPT", 1, .001]])


if __name__ == "__main__":
    unittest.main()
