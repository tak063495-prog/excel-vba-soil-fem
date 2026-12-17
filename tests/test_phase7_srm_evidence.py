"""Replay the five anonymized EXSSAS 1 m runs without Excel or a solver DLL."""
import hashlib
import json
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest
from zipfile import ZipFile

if __package__:
    from . import compare_phase7_full as full, compare_phase7_progress as fixed, compare_phase7_search as search
else:
    import compare_phase7_full as full
    import compare_phase7_progress as fixed
    import compare_phase7_search as search


EVIDENCE = Path(__file__).resolve().parents[1] / "docs/verification/phase7_srm_1m_20261216"
FILES = ("run.log", "solver_events.csv", "increment_summary.csv", "perf_summary.csv",
         "perf_summary.txt", "stg01_GRAVITY/meta.txt", "stg02_SRM/meta.txt")
FIXED = {"S12500": ("STOP", 1.25), "S12750": ("STOP", 1.275), "O12750": ("OBSERVE", 1.275)}


class SearchEvidence(unittest.TestCase):
    def test_recorded_searches(self):
        self.assertTrue(__debug__, "Run without -O so that the replay assertions are enabled")
        report = json.loads((EVIDENCE / "results.json").read_text(encoding="utf-8"))
        archive = EVIDENCE / "logs.zip"
        self.assertEqual(hashlib.sha256(archive.read_bytes()).hexdigest(), report["logs_sha256"])
        with TemporaryDirectory() as directory, ZipFile(archive) as logs:
            base = Path(directory)
            cases = ["FULL_V6", "SEARCH", *FIXED]
            self.assertCountEqual(logs.namelist(), [f"{case}/{name}" for case in cases for name in FILES])
            for case in cases:
                folder = base / case
                for name in FILES:
                    target = folder / name
                    target.parent.mkdir(exist_ok=True, parents=True)
                    data = logs.read(f"{case}/{name}")
                    self.assertNotRegex(data.decode("cp932"), r"(?i)[a-z]:[\\/]|\\\\|\.xlsm|@")
                    target.write_bytes(data)
                info = search.settings(folder / "perf_summary.txt")
                self.assertEqual(info["NativeDLL"], "VBA(OFF_SELECTED);band_fast=VBA(OFF_SELECTED)")
                self.assertEqual(info["NativeMat"], "VBA(OFF_SELECTED)")
                self.assertEqual(search.settings(folder / "stg02_SRM/meta.txt")["SIG"], "321638970")

            current = full.check(base / "FULL_V6", expect_stop=(1.25, 1.275))
            prior = search.check(base / "SEARCH", (1.25, 1.275))
            self.assertIsNone(current["upper"])
            self.assertEqual(current["trials"][-1]["candidate"], 25)
            self.assertEqual(current["trials"][-1]["accepted"], 25)
            self.assertTrue(prior["trials"][-1]["continued"])
            self.assertEqual(prior["trials"][-1]["accepted"], 139)
            for run in (current, prior):
                self.assertEqual([t["fs"] for t in run["trials"]], [1, 1.1, 1.2, 1.3, 1.25, 1.275])
                self.assertEqual(run["trials"][-2]["accepted"], 52)
                self.assertEqual(run["trials"][-2]["load_pct"], 100)
            restored = [r for r in fixed.read_csv(base / "FULL_V6/run.log", named=False)
                        if len(r) >= 11 and r[2] == "SRM復元" and r[9] == "PASS"]
            self.assertEqual([(r[5], r[6]) for r in restored], [("1.250", "52")])
            self.assertAlmostEqual(float(restored[0][8]), current["trials"][-2]["relative_residual"], delta=1e-12)

            results = {"FULL_V6": current, "SEARCH": prior}
            for case, args in FIXED.items():
                results[case] = fixed.check(base / case, *args)
            self.assertEqual(results, report["results"])
            self.assertEqual(results["S12500"]["classification"], "CONVERGED")
            self.assertEqual(results["S12750"]["classification"], "LOW_LOAD_PROGRESS")
            self.assertEqual(results["O12750"]["classification"], "NONCONVERGENCE_BOUNDARY")
            accepted = {}
            for case in ("S12750", "O12750"):
                rows = fixed.read_csv(base / case / "increment_summary.csv")
                accepted[case] = [(r["lambda_target"], r["relative_residual"], r["newton"])
                                  for r in rows if r["outcome"] == "ACCEPT"]
            self.assertEqual(len(accepted["S12750"]), 25)
            self.assertEqual(accepted["S12750"], accepted["O12750"][:25])

            timing = report["measurements"]
            for key, old, new in (
                ("last_fs", prior["trials"][-1]["seconds"], current["trials"][-1]["seconds"]),
                ("srm", prior["seconds"], current["seconds"]),
                ("macro", timing["SEARCH"]["macro_seconds"], timing["FULL_V6"]["macro_seconds"]),
            ):
                difference = report["savings_vs_resumed_search"][key]
                self.assertEqual(round(old - new, 3), difference["difference_s"])
                self.assertEqual(round(100 * (1 - new / old), 2), difference["reduction_pct"])


if __name__ == "__main__":
    unittest.main()
