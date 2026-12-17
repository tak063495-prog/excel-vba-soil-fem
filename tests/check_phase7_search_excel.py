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
from compare_phase7_progress import fields, read_csv, replay
from compare_phase7_search import check as audit_search, settings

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
                    P3FosBracket, FSS, AnalysisErrorNumber, AnalysisMessage, P7FosStalledFs, P3SrmNote)
End Function
"""

# Supply one low-progress history to the production detector. A reported
# candidate still passes through the normal STOP/OBSERVE and bracket logic.
SAMPLES = """
Private Function TestProgress(ByVal load As Double, ByVal total As Long, ByVal residual As Double) As Boolean
  Dim i As Long, work As Long
  If Len(mP7Progress.mode) = 0 Then Exit Function
  Select Case SearchScenario
    Case "NO_LOWER"
      If Abs(P3CurrentStrengthFactor - 1#) > 0.000001 Then Exit Function
    Case "SCAN"
      If Abs(P3CurrentStrengthFactor - 1.025) > 0.000001 Then Exit Function
    Case "FINAL", "RESTORE_ERROR"
      If Abs(P3CurrentStrengthFactor - 1.275) > 0.000001 Then Exit Function
    Case "DEFERRED"
      If Abs(P3CurrentStrengthFactor - 1.3) > 0.000001 Then Exit Function
    Case "NORMAL"
      Exit Function
    Case Else
      If P3CurrentStrengthFactor <= 1.250001 Then Exit Function
  End Select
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
    ElseIf ((SearchScenario = "BOUNDARY" Or SearchScenario = "NORMAL") And P3CurrentStrengthFactor > 1.250001) Or _
           ((SearchScenario = "FINAL" Or SearchScenario = "RESTORE_ERROR" Or SearchScenario = "HISTORY") And P3CurrentStrengthFactor > 1.299999) Then
      SetAnalysisFailure RESULT_NONCONVERGED, "injected", vbObjectError + 3203, -1, -1, 1, 1
      P3FailureKind = "GLOBAL_ITERATION_LIMIT"
      P3FailurePlasticPoints = 1: P3FailureResidual = 0.001: P3FailureLinearResidual = 0#
      P7ReplayFixedTrial = False
    End If
  End If
"""


def history_samples(folder):
    """Replay the measured EXSSAS search in the small model, never claim fresh timings."""
    report = audit_search(folder, (1.25, 1.275))
    assert [round(r["fs"], 5) for r in report["trials"]] == [1., 1.1, 1.2, 1.3, 1.25, 1.275]
    assert report["trials"][-1]["candidate"] == 25 and report["trials"][-1]["continued"]
    rows = read_csv(folder / "increment_summary.csv")
    body = ['  If SearchScenario = "HISTORY" Then', '    work = mP7Progress.previousNewton']
    for trial in report["trials"]:
        fs = trial["fs"]
        group = [x for x in rows if abs(float(x["fs"]) - fs) < 1e-9]
        steps, _ = replay(group)
        body.append(f'    If Abs(P3CurrentStrengthFactor - {fs:.12f}) < 0.000001 Then')
        total = 0
        for load, _, count, residual, _ in steps:
            total += count
            body.append(f'      If P7ProgressAccept({load:.15E}, work + {total}, {residual:.15E}) Then TestProgress = True: Exit Function')
        body.append('    End If')
    body.extend(['    mP7Progress.mode = vbNullString', '    Exit Function', '  End If'])
    return SAMPLES.replace("  Select Case SearchScenario", "\n".join(body) + "\n  Select Case SearchScenario")


def run(fixture, folder, history=None):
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
            print(mode or "DEFAULT", scenario or frame.name, policy, r[:8], tries, flush=True)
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
            version = "V6" if active and mode == "STOP" else "V5" if active else "V3"
            assert "SRM_REQUEST_" + version + ";" in request
            assert (";final=STOP" in request) == (version == "V6")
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
        restore = "  P3RestoreSrmSuccessSnapshot = False"
        assert test.count(restore) == 1
        test = test.replace(restore, restore + '\n  If SearchScenario = "RESTORE_ERROR" Then Exit Function')
        samples = history_samples(history) if history else SAMPLES
        module.DeleteLines(1, module.CountOfLines)
        module.AddFromString("\n".join(x for x in test.splitlines() if not x.startswith("Attribute VB_")) + samples)
        # No ordinary nonconvergence may be inferred from the stopped point.
        def stopped(r, events, tries, low, point, source):
            assert r[:2] == ["PASS", "PROGRESS_STOP"] and not r[3] and not r[4] and not r[5] and not r[7], r
            assert abs(r[2]-low) < 1e-9 and abs(r[6]-low) < 1e-9 and abs(r[9]-point) < 1e-9, r
            assert "FOS_FAIL=NA" in r[10] and "荷重停滞" in r[10]
            assert events.count("P7_SEARCH_STOP") == 1 and "SRM_NUMERICAL_ABORT" not in events
            assert "P7_SEARCH_CONFIRM" not in events and "P7_SEARCH_RECHECK" not in events
            assert tries.count(point) == 1
            assert "source=" + source in (out / "solver_events.csv").read_text(encoding="cp932")
            info = settings(out / "perf_summary.txt")
            meta = settings(out / "stg02_SRM/meta.txt")
            assert info["FOS_FAIL"] == info["FOS_FAIL_EXACT"] == info["FOS_MID"] == info["FOS_WIDTH"] == "NA"
            assert info["FOS_STALLED_FS"] == meta["FOS_STALLED_FS"] and abs(float(meta["FOS_STALLED_FS"])-point) < 1e-9
            assert meta["FOS"].split(",")[4:6] == ["0", "PROGRESS_STOP"] and meta["STATUS"] == "SUCCESS"
            assert abs(float(meta["FSS"])-low) < 1e-9 and ";final=STOP" in meta["SRM_REQUEST"]

        if history:
            r, events, tries = trial("STOP", "HISTORY")
            stopped(r, events, tries, 1.25, 1.275, "DIRECT")
            assert tries == [1., 1.1, 1.2, 1.3, 1.25, 1.275]
            assert "P7_SEARCH_DEFER" not in events
            windows = [fields(e["detail"]) for e in read_csv(out / "solver_events.csv")
                       if e["event"] == "P7_PROGRESS_WINDOW" and e["fs"] == "1.275"]
            assert [w["event"] for w in windows] == ["WATCH", "CONFIRM", "WOULD_STOP"]
            assert windows[-1]["last"] == "25" and abs(float(windows[-1]["lambda"]) - .0010455606251955) < 1e-12
            print("PASS EXSSAS measured history replay: stopped at increment 25", flush=True)

        for mode, scenario in [("STOP", "FINAL"), ("", "FINAL"), ("STOP", "BOUNDARY")]:
            r, events, tries = trial(mode, scenario)
            stopped(r, events, tries, 1.25, 1.275, "DIRECT")
            assert tries == [1., 1.1, 1.2, 1.3, 1.25, 1.275]
            assert events.count("P7_SEARCH_DEFER") == int(scenario == "BOUNDARY")
            assert events.count("P7_PROGRESS_STOP") == 1 + int(scenario == "BOUNDARY")

        final = folder / "stopped"
        shutil.copytree(stage, final)
        r, events, tries = trial("STOP", frame=final)
        assert r[:2] == ["PASS", "PROGRESS_STOP"] and not tries and not r[5] and r[6] == 1.25, r
        assert abs(r[9] - 1.275) < 1e-9 and "荷重停滞" in r[10]
        for label, transform in [
            ("wrong_version", lambda text: text.replace("_V6;", "_V5;").replace(";final=STOP", "")),
            ("bad_point", lambda text: text.replace("FOS_STALLED_FS=", "FOS_STALLED_FS=5\nIGNORE=")),
            ("missing_point", lambda text: text.replace("FOS_STALLED_FS=", "MISSING=")),
            ("bad_flag", lambda text: text.replace(",0,PROGRESS_STOP,", ",1,PROGRESS_STOP,")),
        ]:
            invalid = folder / label
            shutil.copytree(final, invalid)
            metadata = invalid / "meta.txt"
            text = metadata.read_text(encoding="cp932")
            assert text != transform(text)
            metadata.write_text(transform(text), encoding="cp932")
            r, _, tries = trial("STOP", frame=invalid)
            assert r[0] == "INPUT_ERROR" and not tries, (label, r)

        # If a deferred point is now close enough, do not solve that Fs twice.
        r, events, tries = trial("STOP", "DEFERRED")
        stopped(r, events, tries, 1.275, 1.3, "DEFERRED")
        assert tries[-3:] == [1.3, 1.25, 1.275] and events.count("P7_SEARCH_DEFER") == 1
        for frame in (parent, ""):
            r, events, tries = trial("STOP", "SCAN", frame=frame, scan=.025)
            stopped(r, events, tries, 1., 1.025, "DIRECT")
            assert tries == [1., 1.025] and "P7_SEARCH_DEFER" not in events

        for mode, scenario in [("OBSERVE", "BOUNDARY"), ("STOP", "NORMAL")]:
            r, events, tries = trial(mode, scenario)
            assert r[:2] == ["PASS", "NUMERICAL_BRACKET"] and r[5] and abs(r[6] - 1.25) < 1e-9, r
            assert all(abs(a - b) < 1e-9 for a, b in zip(r[2:5], (1.25, 1.275, .025)))
            assert tries[-3:] == [1.3, 1.25, 1.275] and tries.count(1.275) == 1
            assert "P7_SEARCH_STOP" not in events and "P7_PROGRESS_STOP" not in events and not r[9]
        for mode, scenario in [("STOP", "NO_LOWER"), ("OBSERVE", "DEFERRED"), ("OFF", "NORMAL")]:
            r, events, tries = trial(mode, scenario)
            assert r[:2] == ["PASS", "LOWER_BOUND"] and not r[5] and abs(r[2] - 1.3) < 1e-9, r
            assert events.count("P7_SEARCH_CONFIRM") == int(scenario == "NO_LOWER") and "P7_SEARCH_STOP" not in events
        r, events, tries = trial("STOP", "RESTORE_ERROR")
        assert r[0] != "PASS" and r[1] == "UNDETERMINED" and not r[6] and "P7_SEARCH_STOP" not in events
        for scenario in ("ERROR", "CANCEL"):
            r, events, tries = trial("STOP", scenario)
            assert r[0] != "PASS" and not r[5] and not r[3] and not r[6], r
            assert (r[7] == 18) == (scenario == "CANCEL") and tries[-1] == 1.25
        print("PASS automatic search, checkpoint compatibility, direct and deferred stops, recovery, fatal exits")
    finally:
        if book is not None:
            book.Close(False)
        app.Quit()


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--fixture", type=Path, required=True, help="Output of check_phase7_checkpoint_excel.py")
    parser.add_argument("--replay-search", type=Path, help="V5 EXSSAS gravity-resume search output")
    args = parser.parse_args()
    with tempfile.TemporaryDirectory() as tmp:
        run(args.fixture.resolve(), Path(tmp), args.replay_search)
