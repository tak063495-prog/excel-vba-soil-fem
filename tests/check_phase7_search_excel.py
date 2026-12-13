"""Exercise full automatic SRM searches on a small Excel checkpoint, without DLLs.

The first set of tests runs the unchanged model. Only the second set injects
controlled progress samples and solver outcomes into the disposable workbook.
"""
import argparse
import csv
from pathlib import Path
import shutil
import tempfile

import win32com.client
from check_embedded_sources import normalize
from compare_phase7_full import check as audit_full
from compare_phase7_search import check as audit_search

VBA = Path(__file__).resolve().parents[1] / "src/vba"
DRIVER = """
Option Explicit
Public SearchScenario As String
Public Function RunSearch(ByVal folder As String, ByVal mode As String, ByVal scenario As String, _
                          ByVal policy As String, ByVal scan As Double) As Variant
  SearchScenario = scenario
  FEMWriteTextSetting "EXPORT_LOAD", folder
  FEMWriteTextSetting "EXPORT_MODE", "STAGE"
  FEMWriteTextSetting "NATIVE_DLL", "OFF"
  FEMWriteNumericSetting "NATIVE_SPARSE_DIRECT", 0
  FEMWriteNumericSetting "SRM_FIXED_FS", 0
  FEMWriteNumericSetting "SRM_TOL", 0.025
  FEMWriteNumericSetting "SRM_FMAX", 1.3
  FEMWriteNumericSetting "SRM_SCAN_STEP", scan
  FEMWriteNumericSetting "SRM_PREV_ACCEPTED_STEP", 0.05
  FEMWriteTextSetting "SRM_CUTBACK_MODE", policy
  FEMWriteTextSetting "SRM_PROGRESS_MODE", mode
  FEMInvalidateInputCache
  P0_RunAnalysis
  RunSearch = Array(ResultStatus, P3FosInterpretation, P3FosPass, P3FosFail, P3FosWidth, _
                    P3FosBracket, FSS, AnalysisErrorNumber, AnalysisMessage)
End Function
"""

# Supply one low-progress history to the production detector. A reported
# candidate still passes through the normal STOP/OBSERVE and bracket logic.
SAMPLES = """
Private Function TestProgress(ByVal load As Double, ByVal total As Long, ByVal residual As Double) As Boolean
  Dim i As Long, work As Long
  If P3CurrentStrengthFactor <= 1.250001 Or Len(mP7Progress.mode) = 0 Then Exit Function
  work = mP7Progress.previousNewton
  For i = 1 To 25
    TestProgress = P7ProgressAccept(0.0004 + (i - 1) * 0.00001, work + 10 * i, 0.000006)
  Next i
  mP7Progress.mode = vbNullString
End Function
"""
OUTCOME = """
  If mP7SearchActive And P7ReplayFixedTrial Then
    If SearchScenario = "CANCEL" And Abs(P3CurrentStrengthFactor - 1.25) < 0.000001 Then Err.Raise 18
    If SearchScenario = "ERROR" And Abs(P3CurrentStrengthFactor - 1.25) < 0.000001 Then
      SetAnalysisFailure RESULT_RUNTIME_ERROR, "injected", vbObjectError + 3399, -1, -1, 1, 1
      P7ReplayFixedTrial = False
    ElseIf SearchScenario = "BOUNDARY" And P3CurrentStrengthFactor > 1.250001 Then
      SetAnalysisFailure RESULT_NONCONVERGED, "injected", vbObjectError + 3203, -1, -1, 1, 1
      P3FailureKind = "GLOBAL_ITERATION_LIMIT"
      P3FailurePlasticPoints = 1: P3FailureResidual = 0.001: P3FailureLinearResidual = 0#
      P7ReplayFixedTrial = False
    End If
  End If
"""


def run(fixture, folder):
    parent = fixture / "seed/gravity_out/stg01_GRAVITY"
    assert (parent / "meta.txt").is_file()
    path = folder / "search.xlsm"
    shutil.copyfile(fixture / "verify.xlsm", path)
    out = folder / "search_out"
    app = win32com.client.DispatchEx("Excel.Application")
    book = None
    try:
        app.DisplayAlerts = False
        app.EnableEvents = False
        book = app.Workbooks.Open(str(path), UpdateLinks=0, ReadOnly=False)
        for name in ("FEMIo", "FEMEngine"):
            module = book.VBProject.VBComponents(name).CodeModule
            source = (VBA / (name + ".bas")).read_text(encoding="utf-8-sig")
            assert normalize(module.Lines(1, module.CountOfLines)) == normalize(source), name
        book.VBProject.VBComponents.Add(1).CodeModule.AddFromString(DRIVER)

        def trial(mode, scenario="", frame=parent, policy="PROBE", scan=.1):
            r = list(app.Run("'" + book.Name + "'!RunSearch", str(frame), mode, scenario, policy, scan))
            with (out / "solver_events.csv").open(encoding="cp932", newline="") as f:
                events = [x["event"] for x in csv.DictReader(f)]
            with (out / "run.log").open(encoding="cp932", newline="") as f:
                tries = [float(x[5]) for x in csv.reader(f) if len(x) >= 11 and x[2] == "SRM試行" and x[9] == "TRY"]
            print(mode, scenario or frame.name, policy, r[:8], tries, flush=True)
            assert "P7_INITIAL_STEP" not in events and "P7_PROBE" not in events and "P7_EARLY_CUTBACK" not in events
            return r, events, tries

        for mode, policy in [("OFF", "PROBE"), ("STOP", "OFF"), ("OBSERVE", "PROBE"), ("STOP", "PROBE")]:
            r, events, tries = trial(mode, policy=policy)
            assert r[0:2] == ["PASS", "LOWER_BOUND"] and abs(r[2] - 1.3) < 1e-10 and not r[5], r
            active = policy == "PROBE" and mode != "OFF"
            assert events.count("P7_PROGRESS_ACTIVE") == events.count("P7_SEARCH_ACTIVE")
            assert (events.count("P7_PROGRESS_ACTIVE") >= 3) == active
            stage = out / "stg02_SRM"
            request = (stage / "meta.txt").read_text(encoding="cp932")
            assert ("SRM_REQUEST_V5;" if active else "SRM_REQUEST_V3;") in request
            if active:
                assert "search_progress=" + mode in request
                summary = audit_search(out)
                assert summary["mode"] == mode and summary["interpretation"] == "LOWER_BOUND"
                assert summary["upper"] is None and len(summary["trials"]) == len(tries)
                try:
                    audit_search(out, (1.25, 1.275))
                except AssertionError as error:
                    assert "LOWER_BOUND" in str(error)
                else:
                    raise AssertionError("An unbracketed search cannot confirm the target interval")
            if mode == "OFF":
                shutil.copytree(stage, folder / "old")
        saved = folder / "saved"
        shutil.copytree(stage, saved)
        for mode, frame, scan, expected in [
            ("STOP", saved, .1, "PASS"), ("STOP", saved, .2, "INPUT_ERROR"),
            ("OBSERVE", saved, .1, "INPUT_ERROR"), ("OFF", saved, .1, "INPUT_ERROR"),
            ("STOP", folder / "old", .1, "INPUT_ERROR"), ("OFF", folder / "old", .1, "PASS")
        ]:
            r, events, tries = trial(mode, frame=frame, scan=scan)
            assert r[0] == expected and not tries, r

        # Empty EXPORT_LOAD must compute gravity here, even with old output present.
        r, events, tries = trial("STOP", "FRESH", frame="")
        assert r[:2] == ["PASS", "LOWER_BOUND"] and tries == [1., 1.1, 1.2, 1.3], r
        full = audit_full(out)
        assert full["gravity"]["load_pct"] == 100 and full["trials"][0]["classification"] == "PASS_REUSED"
        assert full["mode"] == "STOP" and full["upper"] is None and len(full["trials"]) == len(tries)

        # Replace only the input to the detector and the final solver verdict.
        needle = "  P7ReplayFixedTrial = P3ReplayStages(P3SrmReplayLimit)"
        sample = "If P7ProgressAccept(stageFactor, P6PerfNewtonCount, RelativeResidualFree) Then"
        assert source.count(needle) == source.count(sample) == 1
        test = source.replace(needle, needle + OUTCOME).replace(sample, sample.replace("P7ProgressAccept", "TestProgress"))
        module.DeleteLines(1, module.CountOfLines)
        module.AddFromString("\n".join(x for x in test.splitlines() if not x.startswith("Attribute VB_")) + SAMPLES)
        for mode in ("STOP", "OBSERVE"):
            r, events, tries = trial(mode, "BOUNDARY")
            assert r[:2] == ["PASS", "NUMERICAL_BRACKET"] and r[5] and abs(r[6] - 1.25) < 1e-9, r
            assert all(abs(a - b) < 1e-9 for a, b in zip(r[2:5], (1.25, 1.275, .025)))
            assert tries[-3:] == [1.3, 1.25, 1.275] and tries.count(1.275) == 1
            for event in ("P7_SEARCH_DEFER", "P7_PROGRESS_STOP", "P7_SEARCH_CONFIRM"):
                assert events.count(event) == int(mode == "STOP"), (event, events.count(event))
        r, events, tries = trial("STOP", "RECOVER")
        assert r[:2] == ["PASS", "LOWER_BOUND"] and not r[5] and abs(r[2] - 1.3) < 1e-9, r
        assert "P7_SEARCH_RECHECK" in events and tries[-2:] == [1.275, 1.3]
        for scenario in ("ERROR", "CANCEL"):
            r, events, tries = trial("STOP", scenario)
            assert r[0] != "PASS" and not r[5] and not r[3] and not r[6], r
            assert (r[7] == 18) == (scenario == "CANCEL") and tries[-1] == 1.25
        print("PASS automatic search, checkpoint compatibility, deferral, recovery, fatal exits")
    finally:
        if book is not None:
            book.Close(False)
        app.Quit()


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--fixture", type=Path, required=True, help="Output of check_phase7_checkpoint_excel.py")
    args = parser.parse_args()
    with tempfile.TemporaryDirectory() as tmp:
        run(args.fixture.resolve(), Path(tmp))
