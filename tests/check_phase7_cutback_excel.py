"""Run production P7 decision and replay functions in a disposable Excel module."""
from pathlib import Path

import win32com.client

VBA = Path(__file__).resolve().parents[1] / "src/vba"
ENGINE = (VBA / "FEMEngine.bas").read_text(encoding="utf-8-sig")
CORE = (VBA / "FEMCore.bas").read_text(encoding="utf-8-sig")


def function(name):
    start = ENGINE.index("Private Function " + name + "(")
    return ENGINE[start:ENGINE.index("End Function", start) + len("End Function")]


# The stage stub simulates a failed probe, successful probe, fatal exit or
# baseline result. Track execution order and prohibit a second probe.
STUB = """
Private mP7ProbeEnabled As Boolean, mP7ProbeUsed As Boolean
Private FSActive As Boolean, P6MixedUP As Boolean, P6ConsolActive As Boolean
Private P3HasJointElements As Boolean, P3SrmReplayStart As Long, P3SrmReplayLimit As Long
Private ResultStatus As String, AnalysisErrorNumber As Long, P3FailureKind As String
Private P3FailureResidual As Double, P3FailureLinearResidual As Double, P3FailurePlasticPoints As Long
Private Const RESULT_NONCONVERGED As String = "NONCONVERGED"
Private mode As String, fixed As Double, calls As String, scenario As String
Private Sub P7CacheReset(ByVal enabled As Boolean)
End Sub
Private Function P2IsFinite(ByVal x As Double) As Boolean
  P2IsFinite = Abs(x) <= 1E+300
End Function
Private Function P6ReadTextSetting(k, d)
  If Len(mode) Then P6ReadTextSetting = mode Else P6ReadTextSetting = d
End Function
Private Function P6ReadSetting(k, d)
  P6ReadSetting = fixed
End Function
Private Function P3FlowPolicyIsDavis()
  P3FlowPolicyIsDavis = scenario <> "INCO"
End Function
Private Function P3StageOn(i)
  P3StageOn = True
End Function
Private Function P3StageKind(i)
  P3StageKind = "GRAVITY"
End Function
Private Function GWNeedsRamp()
  GWNeedsRamp = scenario = "WATER"
End Function
Private Function P3IsFatalFailure()
  P3IsFatalFailure = scenario = "CANCEL"
End Function
Private Function P3ReplayStages(n)
  If mP7ProbeEnabled Then
    calls = calls & "P"
    mP7ProbeUsed = scenario <> "NO_JUMP"
    If scenario = "CANCEL" Then AnalysisErrorNumber = 18
    ResultStatus = RESULT_NONCONVERGED
    If scenario = "ERROR" Then ResultStatus = "RUNTIME"
    P3ReplayStages = scenario = "PASS"
  Else
    calls = calls & "B"
    P3ReplayStages = scenario <> "FAIL"
  End If
End Function
Public Function ReplayCase(ByVal selection As String, ByVal kind As String) As String
  mode = selection: scenario = kind: calls = ""
  fixed = 1.3: If kind = "SEARCH" Then fixed = 0#
  Dim shortened As Boolean
  P3SrmReplayLimit = 1: AnalysisErrorNumber = 0
  P3FailureKind = "GLOBAL_ITERATION_LIMIT": P3FailurePlasticPoints = 1
  If scenario = "NO_PLASTIC" Then P3FailurePlasticPoints = 0
  ResultStatus = RESULT_NONCONVERGED
  If P7ReplayFixedTrial(shortened) Then
    calls = calls & "+"
  Else
    calls = calls & "/" & P3SrmFailureClass(shortened)
  End If
  ReplayCase = calls
End Function
"""


def main():
    constants = [next(line for line in CORE.splitlines() if line.startswith("Public Const " + key + " "))
                 for key in ("P3_MAX_GLOBAL_ITERATIONS", "P3_ENGINEERING_RESIDUAL", "P3_MAX_STEP_RETRIES", "P3_MIN_STEP_FACTOR")]
    src = "\n".join(["Option Explicit", *constants, STUB,
                     function("P7ProbeDepth").replace("Private Function", "Public Function"),
                     function("P7SeedDepth").replace("Private Function", "Public Function"),
                     function("P7EarlyDepth").replace("Private Function", "Public Function"),
                     function("P7ReplayFixedTrial"),
                     ENGINE[ENGINE.index("Public Function P3SrmFailureClass("):].split("End Function", 1)[0] + "End Function"])
    app = win32com.client.DispatchEx("Excel.Application")
    app.DisplayAlerts = False
    book = None
    try:
        book = app.Workbooks.Add()
        module = book.VBProject.VBComponents.Add(1)
        module.CodeModule.AddFromString(src)
        prefix = "'" + book.Name + "'!"
        for best, end, h, expected in [
            (0.000815, 0.01989, 0.05, 7), (0.000815, 0.01989, 0.000004, 2),
            (0.000815, 0.01989, 0.000002, 1), (0.000815, 0.010, 0.05, 1),
            (0.0004, 0.01989, 0.05, 1), (0.0, 0.01989, 0.05, 1),
        ]:
            got = app.Run(prefix + "P7ProbeDepth", 0.00163, 0.03978, best, end, h)
            assert got == expected, (best, end, h, got)
        for hint, exp in [(0.0, 0), (0.05, 1), (0.1, 0), (0.0000001, 0)]:
            assert app.Run(prefix + "P7SeedDepth", 0.1, hint) == exp
        for it, count, best_at, current, prev, expected in [
            (21, 19, 14, 0.004, 0.003, 7), (19, 17, 12, 0.004, 0.003, 0),
            (22, 11, 13, 0.004, 0.003, 0), (23, 19, 19, 0.004, 0.003, 0),
            (25, 22, 16, 0.002, 0.003, 0), (46, 42, 31, 0.004, 0.003, 0),
        ]:
            got = app.Run(prefix + "P7EarlyDepth", it, count, best_at, 0.00163,
                          0.03978, 0.000815, current, prev, 0.05)
            assert got == expected, (it, count, best_at, current, prev, got)
        for selection, kind, expected in [
            ("", "PASS", "B+"), ("OFF", "PASS", "B+"), ("PROBE", "SEARCH", "B+"),
            ("PROBE", "INCO", "B+"), ("PROBE", "WATER", "B+"), ("PROBE", "PASS", "P+"),
            ("OFF", "FAIL", "B/NONCONVERGENCE_BOUNDARY"),
            ("PROBE", "FAIL", "P/PROBE_NONCONVERGED"),
            ("PROBE", "CANCEL", "P/NUMERICAL_FAILURE"),
            ("PROBE", "ERROR", "P/NUMERICAL_FAILURE"),
            ("PROBE", "NO_PLASTIC", "P/NUMERICAL_FAILURE"),
            ("PROBE", "NO_JUMP", "P/NONCONVERGENCE_BOUNDARY"),
        ]:
            got = app.Run(prefix + "ReplayCase", selection, kind)
            assert got == expected, (selection, kind, got)
        print("PASS: 4 seed cases, 6 cutback decisions, 6 early exits/guards, 12 single-pass scenarios", flush=True)
    finally:
        if book is not None:
            book.Close(False)
        app.Quit()


if __name__ == "__main__":
    main()
