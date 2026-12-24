"""Replay EXSSAS Phase 8 data and check the exact inputs supplied in delivery/."""
import hashlib
from io import BytesIO
import json
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest
from xml.etree import ElementTree
from zipfile import ZipFile

if __package__:
    from .compare_phase8_full import audit, accepted, compare
else:
    from compare_phase8_full import audit, accepted, compare


ROOT = Path(__file__).resolve().parents[1]
EVIDENCE = ROOT / "docs/verification/phase8_srm_1m"
PRIOR = ROOT / "docs/verification/phase7_srm_1m_20261216"
FILES = ["run.log", "perf_summary.txt", "perf_summary.csv", "solver_events.csv",
         "increment_summary.csv", "stg01_GRAVITY/meta.txt", "stg02_SRM/meta.txt"]


def sha(data):
    return hashlib.sha256(data).hexdigest()


def workbook_cells(data):
    """Read the two input sheets directly from the exact distributed XLSM."""
    with ZipFile(BytesIO(data)) as book:
        xml = lambda name: ElementTree.fromstring(book.read("xl/" + name))
        strings = ["".join(item.itertext()) for item in xml("sharedStrings.xml")]
        targets = {row.get("Id"): row.get("Target") for row in xml("_rels/workbook.xml.rels")}
        ns = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
        wanted = {"設定": {f"{col}{row}" for col in "CE" for row in (139, *range(142, 147))},
                  "高速化設定": {"C9", "C10"}}
        result = {}
        for sheet in xml("workbook.xml").findall(".//{*}sheet"):
            name = sheet.get("name")
            if name not in wanted:
                continue
            table = xml(targets[sheet.get(ns + "id")])
            cells = result[name] = {}
            for cell in table.findall(".//{*}c"):
                address = cell.get("r")
                if address in wanted[name]:
                    value = cell.findtext("{*}v")
                    cells[address] = strings[int(value)] if cell.get("t") == "s" else float(value)
        return result


class Phase8Evidence(unittest.TestCase):
    def test_full_runs(self):
        summary = json.loads((EVIDENCE / "results.json").read_text(encoding="utf8"))
        runs = summary["runs"]
        self.assertEqual(set(runs), {"DLL", "V6DLL", "STRICT", "VBA"})
        self.assertEqual(sha((EVIDENCE / "logs.zip").read_bytes()), summary["logs_sha256"])
        with TemporaryDirectory() as tmp:
            base = Path(tmp)
            with ZipFile(EVIDENCE / "logs.zip") as logs, ZipFile(PRIOR / "logs.zip") as old:
                for case in [*runs, "FULL_V6"]:
                    for name in FILES:
                        path = base / case / name
                        path.parent.mkdir(parents=True, exist_ok=True)
                        source = old if case == "FULL_V6" else logs
                        path.write_bytes(source.read(case + "/" + name))
            for case, run in runs.items():
                actual = audit(base / case, run["backend"], phase8=case != "V6DLL")
                self.assertEqual(actual, run["result"])
                self.assertGreater(run["macro_seconds"], actual["seconds"])
                self.assertGreater(run["peak_working_set_mib"], 0)
                saved = run["saved"]
                self.assertEqual((saved["fs"], saved["nodes"], saved["trials"]), (1.25, 24568, 6))
                self.assertTrue(saved["signature_matches"] and saved["refreshed"])
                self.assertLessEqual(saved["max_abs_difference"], 2e-12)
            compare(base / "V6DLL", base / "DLL", "AUTO")
            self.assertEqual(runs["DLL"]["restored_csv_sha256"], runs["V6DLL"]["restored_csv_sha256"])
            compare(base / "FULL_V6", base / "VBA", "VBA")
            self.assertEqual(accepted(base / "STRICT"), accepted(base / "VBA"))
            usage = {runs[case]["result"]["max_cache_bytes"] for case in ("VBA", "STRICT", "DLL")}
            self.assertEqual(len(usage), 1)
            self.assertTrue(0 < usage.pop() <= 512 * 2**20)

    def test_excel2016_packages(self):
        packages = [("SRM", "Excel2016", label) for label in ("VBA", "DLL", "STRICT")]
        packages.append(("Excel2016", "Excel32", "VBA"))
        for parent, variant, label in packages:
            base = ROOT / "delivery" / f"EXSSAS_1m_Phase8_{parent}_{label}.zip"
            revised = ROOT / "delivery" / f"EXSSAS_1m_Phase8_{variant}_{label}.zip"
            with self.subTest(variant=variant, label=label), ZipFile(base) as old, ZipFile(revised) as new:
                self.assertCountEqual(old.namelist(), new.namelist())
                inventory = new.read("SHA256SUMS.txt").decode("ascii").splitlines()
                checksums = {name: digest for digest, name in (line.split("  ", 1) for line in inventory)}
                self.assertEqual(checksums, {n: sha(new.read(n)) for n in new.namelist() if n != "SHA256SUMS.txt"})
                source = json.loads(new.read("source.json"))
                self.assertEqual(source["base_archive_sha256"], sha(base.read_bytes()))
                prior = json.loads(old.read("source.json"))
                for key in prior.keys() - {"files", "modules", "variant", "base_archive_sha256"}:
                    self.assertEqual(source[key], prior[key])
                self.assertEqual(source["modules"].keys(), prior["modules"].keys())
                if variant == "Excel32":
                    changed = [k for k, v in source["modules"].items() if prior["modules"][k] != v]
                    self.assertEqual(changed, ["FEMSolver"])
                self.assertEqual(source["files"], {k: checksums[k] for k in prior["files"]})
                for name in prior["files"]:
                    if name.endswith(".dll"):
                        self.assertEqual(old.read(name), new.read(name))
                        continue
                    with ZipFile(BytesIO(old.read(name))) as a, ZipFile(BytesIO(new.read(name))) as b:
                        self.assertCountEqual(a.namelist(), b.namelist())
                        self.assertEqual([k for k in a.namelist() if a.read(k) != b.read(k)], ["xl/vbaProject.bin"])

    def test_packages(self):
        summary = json.loads((EVIDENCE / "results.json").read_text(encoding="utf8"))
        self.assertEqual(set(summary["packages"]), {"DLL", "STRICT", "VBA"})
        for label, spec in summary["packages"].items():
            candidate = summary["default_dll"] if label == "DLL" else label
            case = summary["runs"][candidate]
            path = ROOT / "delivery" / spec["archive"]
            self.assertEqual(sha(path.read_bytes()), spec["sha256"])
            with ZipFile(path) as package:
                inventory = package.read("SHA256SUMS.txt").decode("ascii").splitlines()
                expected = {name: digest for digest, name in (line.split("  ", 1) for line in inventory)}
                self.assertEqual(set(package.namelist()), set(expected) | {"SHA256SUMS.txt"})
                self.assertEqual({name: sha(package.read(name)) for name in expected}, expected)
                source = json.loads(package.read("source.json"))
                self.assertEqual(source["files"], case["input_files"])
                self.assertEqual(len(source["modules"]), 64)
                for name, digest in source["files"].items():
                    self.assertEqual(expected[name], digest)
                self.assertEqual(sum(name.endswith(".dll") for name in expected), 0 if label == "VBA" else 2)
                self.assertEqual((source["cache_mib"], spec["cache_mib"]), (512, 512))
                self.assertEqual(source["precision"], "OFF" if label == "VBA" else case["backend"])
                self.assertEqual(set(source["settings"].values()), {1})
                self.assertEqual(len(source["settings"]), 5)
                xlsm, = [name for name in expected if name.endswith(".xlsm")]
                self.assertEqual(sha(package.read(xlsm)), spec["input_sha256"])
                sheets = workbook_cells(package.read(xlsm))
                settings = sheets["設定"]
                self.assertEqual((settings["E139"], settings["C139"]), ("SRM_CACHE_MIB", 512))
                self.assertEqual({settings[f"E{i}"]: settings[f"C{i}"] for i in range(142, 147)},
                                 source["settings"])
                self.assertEqual(sheets["高速化設定"], {"C9": "OFF" if label == "VBA" else "AUTO",
                                                      "C10": "STRICT" if label == "STRICT" else "AUTO"})


if __name__ == "__main__":
    unittest.main()
