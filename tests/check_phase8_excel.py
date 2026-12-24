"""Run the Phase 8 controls in disposable Excel processes on a tiny gravity fixture.

The baseline and feature-toggle runs solve the actual model. The last cases
supply two controlled failed-attempt histories to the real cutback controller.
"""
import argparse
import csv
import shutil
import tempfile
from pathlib import Path

import win32api
import win32con
import win32event
import win32process
import win32com.client
from check_embedded_sources import normalize
from check_phase7_search_excel import DRIVER, VBA

OPTIONS = ("P8_COMPACT_CACHE", "P8_INHERIT", "P8_PREDICT", "P8_SPARSE_COMPARE", "P8_BAND_LU")
CONTROL = """
Public Function CheckDepths() As String
  Dim h As Double, x As Double
  h = 0.1: x = h / 256#
  CheckDepths = "seed"
  If P8SeedDepth(h, x, 1.25, 1.275) <> 8 Then Exit Function
  If P8SeedDepth(h, x, 1.25, 1.225) <> 0 Then Exit Function
  If P8SeedDepth(h, x, 1.25, 1.25) <> 0 Then Exit Function
  If P8SeedDepth(h, 0.05, 1.2, 1.3) <> 0 Then Exit Function
  If P8SeedDepth(h, 0.000399, 1.25, 1.275) <> 0 Then Exit Function
  If P8SeedDepth(h, x / 2#, 1.25, 1.275) <> 0 Then Exit Function
  CheckDepths = "residual"
  If P8PredictDepth(0.0004, 0.002115664085057, 0.0002, 0.00105783200115, 12, 0.05) <> 8 Then Exit Function
  If P8PredictDepth(0.001, 0.03977656079, 0.0005, 0.01988828253, 50, 0.05) <> 0 Then Exit Function
  If P8PredictDepth(0.0004, 0.002, 0.0002, 0.001, 11, 0.05) <> 0 Then Exit Function
  If P8PredictDepth(0.0004, 0.002, 0.0002, 0.0011, 14, 0.05) <> 0 Then Exit Function
  If P8PredictDepth(0.0004, 0.002, 0.0003, 0.001, 14, 0.05) <> 0 Then Exit Function
  If P8PredictDepth(0.0004, 0.002, 0.0002, 0.001, 14, 0.000002) <> 0 Then Exit Function
  If P8PredictDepth(0.0004, 1E+301, 0.0002, 0.001, 14, 0.05) <> 0 Then Exit Function
  CheckDepths = "PASS"
End Function
"""

CACHE = """
Public Function CheckSparseCache() As String
  Dim i As Long, tol As Double, before As Double
  CheckSparseCache = "setup"
  FEMWriteNumericSetting "P8_COMPACT_CACHE", 1
  FEMWriteNumericSetting "P8_SPARSE_COMPARE", 1
  FEMWriteNumericSetting "SRM_CACHE_MIB", 8192
  P7CacheReset True: P7CacheAttempt True
  If Not mP7Attempt Or mP7Remaining <> 512# * 1048576# Then Exit Function
  FEMWriteNumericSetting "SRM_CACHE_MIB", 0
  P7CacheReset True: P7CacheAttempt True
  If mP7Attempt Or mP7CacheOn Then Exit Function
  FEMWriteNumericSetting "SRM_CACHE_MIB", 128
  P7CacheReset True: P7CacheAttempt True
  If Not mP7Attempt Or mP7Remaining <> 128# * 1048576# Then Exit Function
  FEMWriteNumericSetting "SRM_CACHE_MIB", 512
  P7CacheReset True: P7CacheAttempt True
  If Not mP7Attempt Or mP7Remaining <> 512# * 1048576# Then Exit Function
  ReDim P6FactoredBand(0 To 7, 0 To 3)
  P6EnsurePackStorage 8, 3
  For i = 0 To 7
    P6FactoredBand(i, 0) = i + 1
  Next i
  P6FactoredBand(3, 2) = 0.125: tol = 0.000000000001
  P6Packed(0) = 123#: before = mP7Remaining
  P7StoreFactor 0, 8, 3, tol
  CheckSparseCache = "sparse"
  If Not mP7Cache(0).sparse Or mP7Cache(0).nonzero <> 9 Then Exit Function
  If before - mP7Remaining <> 8 * 32 + 12 * 9 Then Exit Function
  P6Packed(0) = 4#
  If Not P7LoadFactor(0, 8, 3, tol) Or P6Packed(0) <> 123# Then Exit Function
  CheckSparseCache = "changed"
  P6FactoredBand(3, 2) = 0#
  If P7LoadFactor(0, 8, 3, tol) Then Exit Function
  P6FactoredBand(2, 2) = 0.125
  If P7LoadFactor(0, 8, 3, tol) Then Exit Function
  P6FactoredBand(2, 2) = 0#: P6FactoredBand(3, 2) = 0.125000000001
  If P7LoadFactor(0, 8, 3, tol) Then Exit Function
  P6FactoredBand(3, 2) = 0.125: P6FactoredBand(7, 3) = 1E-100
  If P7LoadFactor(0, 8, 3, tol) Then Exit Function
  P6FactoredBand(7, 3) = 0#
  CheckSparseCache = "cap"
  For i = 1 To 6: P7StoreFactor i, 8, 3, tol: Next i
  If mP8Slots <> 5 Or mP7Cache(5).n <> 0 Then Exit Function
  P8ReleaseFirstCache
  If mP7CacheOn Or mP7Attempt Or mP7Cache(0).n <> 0 Or P6Packed(0) <> 123# Then Exit Function
  P7CacheReset True: P7CacheAttempt True
  mP7Remaining = 363
  P7StoreFactor 0, 8, 3, tol
  If mP8Slots <> 0 Then Exit Function
  P7CacheReset False
  CheckSparseCache = "PASS"
End Function
"""

# The injected failures occur after the real Newton loop and before commit.
# No material or displacement state is supplied by the test.
INJECT = """
      If p8Stage And stageFactor = 0# And Len(SearchScenario) > 0 Then
        If (Abs(P3CurrentStrengthFactor - 1.1) < 0.0000001 And _
            (retryCount < 2 Or (SearchScenario = "MISS" And retryCount = 5) Or _
            (SearchScenario = "LADDER" And retryCount <= 5))) Or _
            (Abs(P3CurrentStrengthFactor - 1.2) < 0.0000001 And SearchScenario = "SEED_MISS" And resumeDepth = 0) Then
          converged = False: localIteration = P3_MAX_GLOBAL_ITERATIONS
          boundaryOk = True: matched = 15: attemptBest = stepSize * 0.001
          RelativeResidualFree = stepSize * 0.0025
          mAccelAttemptFailure = "GLOBAL_ITERATION_LIMIT"
          SetAnalysisFailure RESULT_NONCONVERGED, "test", vbObjectError + 3207, -1, -1, CurrentIncrement, CurrentIteration
        End If
      End If
"""


LATE_FAILURE = """
  If SearchScenario = "VERIFY" And mP8ShortcutAccepted And P7ReplayFixedTrial Then
    SetAnalysisFailure RESULT_NONCONVERGED, "late failure", vbObjectError + 3203, -1, -1, 1, 1
    P3FailureKind = "GLOBAL_ITERATION_LIMIT"
    P3FailurePlasticPoints = 1: P3FailureResidual = 0.001: P3FailureLinearResidual = 0#
    P7ReplayFixedTrial = False
  End If
"""


def check(fixture, backend, dll_dir, folder):
    win32 = backend == "WIN32_BRANCH"
    native = "OFF" if backend == "OFF" or win32 else "AUTO"
    path = folder / "test.xlsm"
    shutil.copyfile(fixture / "verify.xlsm", path)
    if native != "OFF":
        for name in ["soilfem_band_fast_x64.dll", "soilfem_native_x64.dll"]:
            shutil.copyfile(dll_dir / name, folder / name)
    app = win32com.client.DispatchEx("Excel.Application")
    pid = win32process.GetWindowThreadProcessId(app.Hwnd)[1]
    owner = win32api.OpenProcess(win32con.SYNCHRONIZE, False, pid)
    book = None
    try:
        app.DisplayAlerts = False
        app.EnableEvents = False
        book = app.Workbooks.Open(str(path), UpdateLinks=0, ReadOnly=False)
        for name in ("FEMEngine", "FEMSolver"):
            module = book.VBProject.VBComponents(name).CodeModule
            source = (VBA / (name + ".bas")).read_text(encoding="utf-8-sig")
            assert normalize(module.Lines(1, module.CountOfLines)) == normalize(source)
        if win32:
            from check_excel2016_startup import use_win32_branches
            use_win32_branches(book)
        run = lambda name, *args: app.Run("'test.xlsm'!" + name, *args)
        driver = DRIVER.replace('"NATIVE_DLL", "OFF"', '"NATIVE_DLL", "' + native + '"')
        app_module = book.VBProject.VBComponents.Add(1)
        app_module.CodeModule.AddFromString(driver)
        engine = book.VBProject.VBComponents("FEMEngine").CodeModule
        solver = book.VBProject.VBComponents("FEMSolver").CodeModule
        engine.AddFromString(CONTROL)
        solver.AddFromString(CACHE)
        run("FEMWriteTextSetting", "NATIVE_DLL", native)
        if native != "OFF":
            run("FEMWriteTextSetting", "NATIVE_PRECISION", backend)
        for func in (("CheckDepths",) if win32 else ("CheckDepths", "CheckSparseCache")):
            result = run(func)
            assert result == "PASS", (func, result, backend)
        print("PASS", backend, "depth" if win32 else "depth, sparse hit/miss, cap, release", flush=True)
        parent = fixture / "seed/gravity_out/stg01_GRAVITY"
        out = folder / "test_out"

        def trial(options, scenario="", frame=parent):
            for key in OPTIONS:
                run("FEMWriteNumericSetting", key, int(key in options))
            result = list(run("RunSearch", str(frame), "STOP", scenario, "PROBE", .1))
            with (out / "solver_events.csv").open(encoding="cp932", newline="") as f:
                events = list(csv.DictReader(f))
            with (out / "increment_summary.csv").open(encoding="cp932", newline="") as f:
                attempts = list(csv.DictReader(f))
            def depths(fs):
                return [int(r["retry_count"]) for r in attempts
                        if abs(float(r["fs"]) - fs) < 1e-10 and int(r["increment"]) == 1]
            return result, [e["event"] for e in events], depths

        reference = None
        for options in [(), *((key,) for key in OPTIONS), OPTIONS]:
            result, events, _ = trial(options)
            assert result[:2] == ["PASS", "LOWER_BOUND"] and abs(result[2] - 1.3) < 1e-10, result
            assert ("P8_CACHE_RELEASE" in events) == (not win32 and "P8_COMPACT_CACHE" in options)
            assert ("P8_PASS_STEP" in events) == ("P8_INHERIT" in options)
            if reference is None:
                reference = result[:8]
            assert result[:8] == reference
        info = (out / "perf_summary.txt").read_text(encoding="cp932")
        if native == "OFF":
            assert "band_fast=VBA(OFF_SELECTED)" in info
        else:
            assert "band_fast=NATIVE(" in info and "fallback=0)" in info, info
            band_count = int(run("FEMBandFastStatus").split("factor=")[1].split(";")[0])
            assert ("precision=STRICT;" in info) == (backend == "STRICT"), info
            assert (band_count > 0) == (backend == "STRICT"), info
        saved = folder / "saved"
        shutil.copytree(out / "stg02_SRM", saved)
        for key in ["P8_INHERIT", "P8_PREDICT"]:
            options = [o for o in OPTIONS if o != key]
            run("FEMWriteNumericSetting", "P8_INHERIT", int("P8_INHERIT" in options))
            run("FEMWriteNumericSetting", "P8_PREDICT", int("P8_PREDICT" in options))
            result = run("RunSearch", str(saved), "STOP", "", "PROBE", .1)
            assert result[0] == "INPUT_ERROR", result
        print("PASS", backend, "baseline, five toggles, combined and checkpoint", flush=True)
        original = engine.Lines(1, engine.CountOfLines)
        needle = "      mP7Collect = False"
        assert original.count(needle) == 1
        engine.DeleteLines(1, engine.CountOfLines)
        replay = "  P7ReplayFixedTrial = P3ReplayStages(P3SrmReplayLimit)"
        assert original.count(replay) == 1
        instrumented = original.replace(needle, INJECT + needle).replace(replay, replay + LATE_FAILURE)
        engine.AddFromString(instrumented)
        for scenario in ("ACCEPT", "MISS", "SEED_MISS", "LADDER"):
            result, events, depths = trial(OPTIONS, scenario)
            assert result[:8] == reference, (scenario, result)
            assert "P8_PREDICT" in events and "P8_INHERIT" in events, (scenario, events)
            want = {"MISS": [0, 1, 5, 2], "LADDER": [0, 1, 5, 2, 3, 4, 6]}
            assert depths(1.1) == want.get(scenario, [0, 1, 5]), depths(1.1)
            assert depths(1.2) == {"SEED_MISS": [5, 0], "MISS": [2], "ACCEPT": [5], "LADDER": [6]}[scenario], depths(1.2)
            assert events.count("P8_BACKFILL") == int(scenario != "ACCEPT")
            print("PASS", backend, scenario, depths(1.1), depths(1.2), flush=True)
        result, events, depths = trial(OPTIONS, "VERIFY")
        assert result[:8] == reference and events.count("P8_VERIFY") == 1, result
        assert depths(1.1) == [0, 1, 5, 0] and depths(1.2) == [0], depths(1.1)
        print("PASS", backend, "late failure verified once", flush=True)
    finally:
        if book is not None:
            book.Close(False)
        app.Quit()
    return owner


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--fixture", type=Path, required=True)
    parser.add_argument("--dll-dir", type=Path, required=True)
    parser.add_argument("--simulate-win32", action="store_true", help="Also exercise Win64=False VBA branches")
    args = parser.parse_args()
    for mode in (["WIN32_BRANCH"] if args.simulate_win32 else []) + ["OFF", "AUTO", "STRICT"]:
        with tempfile.TemporaryDirectory() as tmp:
            owner = check(args.fixture.resolve(), mode, args.dll_dir.resolve(), Path(tmp))
            # Wait until Excel has unloaded the two DLLs before cleaning the directory.
            assert win32event.WaitForSingleObject(owner, 30000) == win32event.WAIT_OBJECT_0
            owner.Close()
