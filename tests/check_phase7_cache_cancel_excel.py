"""Run the fixed-Fs solver with cache faults in a disposable checkpoint fixture."""
import argparse
import csv
from pathlib import Path
import shutil
import tempfile

import win32com.client

from check_embedded_sources import normalize


DRIVER = """
Option Explicit
Public TestSite As String, TestNumber As Long, TestHits As Long
Public TestLaterFactors As Long, TestLaterSolves As Long

Public Function RunCacheFault(ByVal folder As String, ByVal site As String, ByVal number As Long) As Variant
    TestSite = site: TestNumber = number: TestHits = 0
    TestLaterFactors = 0: TestLaterSolves = 0
    FEMWriteTextSetting "EXPORT_LOAD", folder
    FEMWriteTextSetting "NATIVE_DLL", "OFF"
    FEMWriteNumericSetting "NATIVE_SPARSE_DIRECT", 0
    FEMWriteTextSetting "BAND_LU_KERNEL", "NEW"
    FEMWriteTextSetting "SRM_CUTBACK_MODE", "PROBE"
    FEMWriteNumericSetting "SRM_CACHE_MIB", 512
    FEMWriteTextSetting "SRM_PROGRESS_MODE", "OFF"
    FEMWriteNumericSetting "SRM_FIXED_FS", 1.1
    FEMWriteTextSetting "SRM_PSI_POLICY", "CAP"
    FEMInvalidateInputCache
    P0_RunAnalysis
    RunCacheFault = Array(ResultStatus, AnalysisMessage, P3UserCancel, P3SearchFatal, _
        AnalysisErrorNumber, FSS, TestHits, TestLaterFactors, TestLaterSolves, TestCacheEmpty())
End Function
"""


def instrument(source):
    def before(target, statement):
        nonlocal source
        assert source.count(target) == 1, target
        source = source.replace(target, statement + "\n" + target)

    # This elastic fixture only needs one factorization. Seed a matching candidate
    # to enter the real comparison loop on that call. Both load faults occur
    # before a packed array can be consumed.
    before("    p7Hit = P7LoadFactor(CurrentIteration, n2, BandWidth, pivotTolerance)", """
    If TestSite = "LOAD" And TestHits = 0 Then
      With mP7Cache(CurrentIteration)
        .n = n2: .bw = BandWidth: .tolerance = pivotTolerance
        .band = P6FactoredBand
      End With
    End If""")
    before("        If .band(i, j) <> P6FactoredBand(i, j) Then Exit Function", """
        If TestSite = "LOAD" And TestHits = 0 And i = 1 Then
          TestHits = TestHits + 1
          Err.Raise TestNumber
        End If""")
    before("    .packed = P6Packed", """
    If TestSite = "STORE" And TestHits = 0 Then
      TestHits = TestHits + 1
      Err.Raise TestNumber
    End If""")
    before("  nativeRc = FEMNativeBandFactor(P6FactoredBand, P6Packed, P6BandWorkAkj, n2, BandWidth, pivotTolerance, nativeFailK)",
           "  If TestHits > 0 Then TestLaterFactors = TestLaterFactors + 1")
    before("  P6SolveBandRHS = False\n  On Error GoTo SolveFail",
           "  If TestHits > 0 Then TestLaterSolves = TestLaterSolves + 1")
    return source + """
Public Function TestCacheEmpty() As Boolean
    Dim k As Long
    If mP7CacheOn Or mP7Attempt Then Exit Function
    For k = 0 To P3_MAX_GLOBAL_ITERATIONS - 1
        If mP7Cache(k).n <> 0 Then Exit Function
    Next k
    TestCacheEmpty = True
End Function
"""


def run(fixture, folder):
    parent = fixture / "seed/gravity_out/stg01_GRAVITY"
    assert (parent / "meta.txt").is_file(), parent
    path = folder / "verify.xlsm"
    shutil.copyfile(fixture / path.name, path)
    app = win32com.client.DispatchEx("Excel.Application")
    book = None
    try:
        app.DisplayAlerts = False
        app.EnableEvents = False
        book = app.Workbooks.Open(str(path), UpdateLinks=0, ReadOnly=False)
        module = book.VBProject.VBComponents("FEMSolver").CodeModule
        source = (Path(__file__).resolve().parents[1] / "src/vba/FEMSolver.bas").read_text(encoding="utf-8-sig")
        assert normalize(module.Lines(1, module.CountOfLines)) == normalize(source), "Rebuild the checkpoint fixture"
        module.DeleteLines(1, module.CountOfLines)
        module.AddFromString("\n".join(s for s in instrument(source).splitlines() if not s.startswith("Attribute VB_")))
        book.VBProject.VBComponents.Add(1).CodeModule.AddFromString(DRIVER)
        for site, number in [("LOAD", 18), ("", 0), ("STORE", 18), ("", 0), ("LOAD", 7), ("STORE", 7)]:
            r = list(app.Run("'" + book.Name + "'!RunCacheFault", str(parent), site, number))
            with (folder / "verify_out/run.log").open(encoding="cp932", newline="") as f:
                trials = [row[9] for row in csv.reader(f) if len(row) > 9 and row[2] == "SRM試行"]
            assert trials.count("TRY") == 1 and r[6] == int(bool(site)) and r[9], (r, trials)
            if number == 18:
                assert r[:9] == ["NONCONVERGED", "ユーザーが解析を中断しました。", True, True, 18, 0, 1, 0, 0], r
                assert "PASS" not in trials, trials
            else:
                assert r[0] == "PASS" and not r[2] and not r[3] and r[4] != 18 and abs(r[5] - 1.1) < 1e-10, r
                if number == 7:
                    assert r[8] > 0 and (site == "STORE" or r[7] > 0), r
            print("PASS", site or "same-session restart", number, r[0], flush=True)
    finally:
        if book is not None:
            book.Close(False)
        app.Quit()


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--fixture", required=True, type=Path, help="Output of check_phase7_checkpoint_excel.py")
    args = parser.parse_args()
    with tempfile.TemporaryDirectory() as tmp:
        run(args.fixture.resolve(), Path(tmp))
