"""Exercise the packed VBA factor cache in a new, disposable Excel process."""
from pathlib import Path

import win32com.client


root = Path(__file__).resolve().parents[1]


def main():
    source = (root / "src/vba/FEMSolver.bas").read_text(encoding="utf-8-sig")
    core = (root / "src/vba/FEMCore.bas").read_text(encoding="utf-8-sig")
    test = (root / "tests/phase7_factor_test.bas").read_text(encoding="utf-8-sig")

    def block(header, end):
        start = source.index(header)
        return source[start:source.index(end, start) + len(end)]

    load = block("Private Function P7LoadFactor", "End Function")
    store = block("Private Sub P7StoreFactor", "End Sub")
    compare = "        If .band(i, j) <> P6FactoredBand(i, j) Then Exit Function"
    copy = "    .packed = P6Packed"
    assert load.count(compare) == store.count(copy) == 1
    load = load.replace(compare, "        If mInjectLoad <> 0 Then Err.Raise mInjectLoad\n" + compare)
    store = store.replace(copy, "    If mInjectStore <> 0 Then Err.Raise mInjectStore\n" + copy)
    code = "\n".join([
        "Option Explicit",
        next(line for line in core.splitlines() if line.startswith("Public Const P3_MAX_GLOBAL_ITERATIONS ")),
        block("Private Type P7FactorEntry", "mP7Attempt As Boolean"),
        """
Private P6Packed() As Double, P6FactoredBand() As Double, P6PackRowOff() As Long
Private P6PackN As Long, P6PackBw As Long, P6BandSolveFailK As Long, P6BandFactorFailK As Long
Private mInjectLoad As Long, mInjectStore As Long
Public P6FactorReady As Boolean, P3UserCancel As Boolean, P3SearchFatal As Boolean
Private mStartupFactor As Boolean
Private Sub P8StartupLog(ByVal phase As String)
End Sub
Private Function P8CanCache(ByVal bytes As Double) As Boolean
  P8CanCache = True
End Function
Private Function FEMBandFastAvailable() As Boolean
End Function
Private Function P6ReadSetting(k, d)
  P6ReadSetting = d
End Function
Private Function P6ReadTextSetting(k, d)
  P6ReadTextSetting = "OFF"
End Function
Private Sub P6SolverEvent(k, v)
End Sub
""",
        block("Private Sub P6RaiseUserCancel", "End Sub"),
        block("Public Sub P7CacheReset", "End Sub"),
        block("Public Sub P7CacheAttempt", "End Sub"),
        load,
        store,
        block("Private Sub P6EnsurePackStorage", "End Sub"),
        block("Private Sub P6BandBuildRowOff", "End Sub"),
        block("Private Sub P6PackBand", "End Sub"),
        block("Private Function P6BandFactor1D", "End Function"),
        block("Private Function P6BandSolve1D", "End Function"),
        test,
    ])
    excel = win32com.client.DispatchEx("Excel.Application")
    book = None
    try:
        excel.DisplayAlerts = False
        book = excel.Workbooks.Add()
        module = book.VBProject.VBComponents.Add(1)
        module.CodeModule.AddFromString(code)
        result = excel.Run("'" + book.Name + "'!P7CacheSelfTest")
        assert result == "PASS", result
        print("PASS: packed LU, changed matrix/shape/tolerance, reuse, solve, reset, Err 7/18 during load and store")
    finally:
        if book is not None:
            book.Close(False)
        excel.Quit()


if __name__ == "__main__":
    main()
