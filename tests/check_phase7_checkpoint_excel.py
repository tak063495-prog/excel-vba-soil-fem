"""Exercise fixed-Fs gravity checkpoint compatibility in a disposable Excel model."""
import argparse
import csv
import hashlib
import json
from pathlib import Path
import shutil
import subprocess

import win32com.client
from check_exssas_srm_excel import ROOT, fixture


DRIVER = """
Public Function CheckP7Resume(ByVal folder As String, ByVal mode As String, ByVal hint As Double, _
                              ByVal progress As String, ByVal fixed As Double, ByVal psi As String) As Variant
  FEMWriteTextSetting "EXPORT_LOAD", folder
  FEMWriteTextSetting "EXPORT_MODE", "STAGE"
  FEMWriteTextSetting "SRM_CUTBACK_MODE", mode
  FEMWriteNumericSetting "SRM_PREV_ACCEPTED_STEP", hint
  FEMWriteTextSetting "SRM_PROGRESS_MODE", progress
  FEMWriteNumericSetting "SRM_FIXED_FS", fixed
  FEMWriteTextSetting "SRM_PSI_POLICY", psi
  FEMInvalidateInputCache
  P0_RunAnalysis
  CheckP7Resume = Array(ResultStatus, AnalysisMessage, FSS, P3FosInterpretation, _
                        P3SrmTrialCount, P3SuccessfulIncrementCount)
End Function
"""


def request(folder):
    lines = (folder / "meta.txt").read_text(encoding="cp932").splitlines()
    return next(s for s in lines if s.startswith("SRM_REQUEST="))


def run(book, out, native="AUTO"):
    old_hash = hashlib.sha256(book.read_bytes()).digest()
    out.mkdir(parents=True, exist_ok=False)
    model = fixture()
    model.update(name="gravity", loads=[], stages=[
        [1, "GRAVITY", "", 1, 1, "Self weight"], [2, "SRM", "", 1, 1, "Fixed factor"]])
    model["water"].update(mode="NONE", profiles=[], materials=[], boundaries=[])
    model["settings"].update(SRM_FIXED_FS=1.1, SRM_PSI_POLICY="CAP", SRM_CUTBACK_MODE="OFF",
                             SRM_PREV_ACCEPTED_STEP=0, SRM_PROGRESS_MODE="OFF",
                             STATIC_INITIAL_STEPS=0, STATIC_MAX_STEP=.2,
                             SRM_REUSE_STATIC_FS1=0, EXPORT_MODE="STAGE", DEBUG_MODE="STAGE")
    path = out / "input.json"
    path.write_text(json.dumps(model), encoding="utf8")
    src = out / "seed"
    with (out / "fixture.log").open("w", encoding="utf8") as log:
        subprocess.run(["pwsh", "-NoProfile", "-File", str(ROOT / "tests/run_groundwater_fixture.ps1"),
                        "-Book", str(book), "-Fixture", str(path), "-Out", str(src), "-Flow", "DAVIS", "-Native", native],
                       cwd=ROOT, stdout=log, stderr=subprocess.STDOUT, check=True)
    parent = src / "gravity_out/stg01_GRAVITY"
    off = src / "gravity_out/stg02_SRM"
    assert "SRM_REQUEST_V2;" in request(parent) and "cutback=" not in request(parent)
    assert "SRM_REQUEST_V4;" in request(off) and request(off).endswith(";cutback=OFF"), request(off)
    for dll in src.glob("*.dll"):
        shutil.copy2(dll, out / dll.name)
    copy = out / "verify.xlsm"
    shutil.copy2(src / "gravity.xlsm", copy)
    folder = out / "verify_out"
    records = []
    app = win32com.client.DispatchEx("Excel.Application")
    app.DisplayAlerts = False
    app.EnableEvents = False
    wb = None
    try:
        wb = app.Workbooks.Open(str(copy), 0, False)
        wb.VBProject.VBComponents.Add(1).CodeModule.AddFromString(DRIVER)

        def check(name, frame, mode, hint=0., progress="OFF", fs=1.1, psi="CAP", reject=False, solve=False):
            result = list(app.Run("'" + wb.Name + "'!CheckP7Resume", str(frame), mode, float(hint),
                                  progress, float(fs), psi))
            with (folder / "run.log").open(encoding="cp932", newline="") as f:
                tries = [r for r in csv.reader(f) if len(r) >= 11 and r[2] == "SRM試行" and r[9] == "TRY"]
            # A restored FOS includes the historical trial count. Only a
            # new TRY entry proves the solver actually ran in this session.
            assert len(tries) == int(solve), (name, result, tries)
            if reject:
                assert result[0] == "INPUT_ERROR" and "SRM前の親状態" in result[1], (name, result)
                assert result[2] == result[5] == 0, (name, result)
            else:
                assert result[0] == "PASS" and result[3] == "FIXED_FS_VERIFIED", (name, result)
                assert abs(result[2] - fs) < 1e-12 and (result[5] > 0) == solve, (name, result)
            if solve:
                events = (folder / "solver_events.csv").read_text(encoding="cp932")
                assert (",P7_ACTIVE," in events) == (mode == "PROBE")
                assert (",P7_INITIAL_STEP," in events) == (mode == "PROBE" and hint == .05)
                shutil.copy2(folder / "run.log", out / (name + ".log"))
            records.append(dict(name=name, result=result, trials=len(tries)))
            print(name, result[0], len(tries), flush=True)

        check("same_off", off, "OFF")
        check("unused_hint", off, "OFF", .05, "STOP")
        check("off_to_probe", off, "PROBE", reject=True)
        check("from_parent_off", parent, "OFF", solve=True)
        check("from_parent_probe", parent, "PROBE", solve=True)
        probe = out / "probe"
        shutil.copytree(folder / "stg02_SRM", probe)
        assert ";cutback=PROBE;" in request(probe)
        check("auto_changed", "AUTO", "OFF", reject=True)
        check("same_probe", probe, " probe ")
        check("unused_invalid_hint", probe, "PROBE", .1)
        check("probe_to_off", probe, "OFF", reject=True)
        check("add_hint", probe, "PROBE", .05, reject=True)
        check("from_parent_seeded", parent, "PROBE", .05, solve=True)
        seeded = out / "seeded"
        shutil.copytree(folder / "stg02_SRM", seeded)
        assert request(probe) != request(seeded)
        check("same_seeded", seeded, "PROBE", .05)
        check("remove_hint", seeded, "PROBE", reject=True)
        check("changed_monitor", seeded, "PROBE", .05, "STOP", reject=True)
        check("changed_fs", seeded, "PROBE", .05, fs=1.2, reject=True)
        check("changed_psi", seeded, "PROBE", .05, psi="KEEP", reject=True)
        legacy = out / "legacy"
        shutil.copytree(off, legacy)
        meta = legacy / "meta.txt"
        meta.write_text(meta.read_text(encoding="cp932").replace(request(off), request(parent)), encoding="cp932")
        (legacy / "gauss.csv").write_text("UNREADABLE_TEST_PAYLOAD\n", encoding="ascii")
        for mode in ("OFF", "PROBE"):
            check("ambiguous_v2_" + mode, legacy, mode, reject=True)
    finally:
        if wb is not None:
            wb.Close(False)
        app.Quit()
    assert hashlib.sha256(book.read_bytes()).digest() == old_hash
    (out / "verification.json").write_text(json.dumps(records, ensure_ascii=False, indent=2), encoding="utf8")
    print("PASS", len(records), "fixed-Fs checkpoint cases")


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--book", type=Path, required=True)
    parser.add_argument("--out", type=Path, required=True)
    parser.add_argument("--native", choices=("AUTO", "OFF"), default="AUTO")
    args = parser.parse_args()
    run(args.book.resolve(), args.out.resolve(), args.native)
