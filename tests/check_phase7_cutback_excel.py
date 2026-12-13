"""Run production P7 decision and replay functions in a disposable Excel module."""
from pathlib import Path

import win32com.client

VBA = Path(__file__).resolve().parents[1] / "src/vba"
ENGINE = (VBA / "FEMEngine.bas").read_text(encoding="utf-8-sig")
CORE = (VBA / "FEMCore.bas").read_text(encoding="utf-8-sig")


def function(name):
    start = ENGINE.index("Private Function " + name + "(")
    return ENGINE[start:ENGINE.index("End Function", start) + len("End Function")]


def public_function(name):
    return function(name).replace("Private Function", "Public Function", 1)


# The stage stub simulates a failed probe, successful probe, fatal exit or
# baseline result. Track execution order and prohibit a second probe.
STUB = """
Private mP7SearchMode As String, mP7SearchActive As Boolean, mP7CanDefer As Boolean
Private P3CurrentStrengthFactor As Double
Private mP7ProbeEnabled As Boolean, mP7ProbeUsed As Boolean, mP7Collect As Boolean, mP7FixedEligible As Boolean
Private Const P3StageN As Long = 2
Private FSActive As Boolean, P6MixedUP As Boolean, P6ConsolActive As Boolean
Private P3HasJointElements As Boolean, P3SrmReplayStart As Long, P3SrmReplayLimit As Long
Private ResultStatus As String, AnalysisErrorNumber As Long, P3FailureKind As String
Private P3FailureResidual As Double, P3FailureLinearResidual As Double, P3FailurePlasticPoints As Long
Private Const RESULT_NONCONVERGED As String = "NONCONVERGED"
Private mode As String, fixed As Double, calls As String, scenario As String
Private Sub P6SolverEvent(ByVal tag As String, ByVal detail As String)
End Sub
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
  P3StageKind = IIf(i = 1, "GRAVITY", "SRM")
End Function
Private Function P3StageId(i)
  P3StageId = i
End Function
Private Function FSRequested(i)
  FSRequested = (scenario = "COUPLED")
End Function
Private Function P3HasNonzeroPrescribedDisp()
  P3HasNonzeroPrescribedDisp = (scenario = "PRESCRIBED")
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
    If scenario = "STALL" Or scenario = "CANCEL_STALL" Or scenario = "FALSE_STALL" Then
      P3FailureKind = "ACCEPTED_PROGRESS_STALL"
      If scenario <> "FALSE_STALL" Then AnalysisErrorNumber = vbObjectError + 3288
      If scenario = "CANCEL_STALL" Then AnalysisErrorNumber = 18
    End If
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
  mP7FixedEligible = P7FixedGravityEligible()
  If P7ReplayFixedTrial(shortened) Then
    calls = calls & "+"
  Else
    calls = calls & "/" & P3SrmFailureClass(shortened)
  End If
  ReplayCase = calls
End Function

Public Function MedianCase(ByVal kind As Long) As Double
  Dim a(1 To 19) As Double, i As Long
  For i = 1 To 19: a(i) = i: Next i
  If kind = 1 Then a(19) = 0#
  If kind = 2 Then a(10) = 0#
  If kind = 6 Then
    MedianCase = P7MedianRatio(a, 18)
    Exit Function
  End If
  If kind = 7 Then a(16) = -1#
  If kind = 8 Then a(9) = 1E+301
  If kind = 3 Then
    For i = 15 To 19: a(i) = 7.992: Next i
  End If
  If kind = 4 Then
    For i = 15 To 19: a(i) = 8#: Next i
  End If
  If kind = 5 Then
    For i = 15 To 19: a(i) = 8.008: Next i
  End If
  MedianCase = P7MedianRatio(a, 19)
End Function

Public Function WindowCase() As Double
  Dim a(1 To 19) As Double, i As Long
  For i = 1 To 19: a(i) = i: Next i
  a(6) = 5#: a(7) = 1#: a(8) = 4#: a(9) = 2#: a(10) = 3#
  WindowCase = P7Median5(a, 6)
End Function
"""


def main():
    constants = [next(line for line in CORE.splitlines() if line.startswith("Public Const " + key + " "))
                 for key in ("P3_MAX_GLOBAL_ITERATIONS", "P3_ENGINEERING_RESIDUAL", "P3_MAX_STEP_RETRIES", "P3_MIN_STEP_FACTOR")]
    src = "\n".join(["Option Explicit", *constants, STUB,
                     function("P7ProbeDepth").replace("Private Function", "Public Function"),
                     public_function("P7SeedDepth"),
                     public_function("P7Median5"),
                     public_function("P7MedianRatio"),
                     public_function("P7EarlyDepth"),
                     function("P7GravityPlanEligible"), function("P7FixedGravityEligible"), function("P7ProbeSelected"),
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
        assert app.Run(prefix + "WindowCase") == 3.0
        assert abs(app.Run(prefix + "MedianCase", 0) - 2.125) < 1e-12
        for kind in (1, 2, 6, 7, 8):
            assert app.Run(prefix + "MedianCase", kind) == 0.0
        assert app.Run(prefix + "MedianCase", 3) < 1.0
        assert app.Run(prefix + "MedianCase", 4) == 1.0
        assert app.Run(prefix + "MedianCase", 5) > 1.0
        for it, count, best_at, current, prev, expected in [
            (21, 19, 14, 0.004, 0.003, 7), (19, 17, 12, 0.004, 0.003, 0),
            (22, 11, 13, 0.004, 0.003, 0), (23, 19, 19, 0.004, 0.003, 0),
            (25, 22, 16, 0.002, 0.003, 0), (46, 42, 31, 0.004, 0.003, 0),
        ]:
            got = app.Run(prefix + "P7EarlyDepth", it, count, best_at, 0.00163,
                          0.03978, 0.000815, current, prev, 0.05, 1.0)
            assert got == expected, (it, count, best_at, current, prev, got)
        for median_ratio, expected in ((0, 0), (0.999, 0), (1.0, 7), (1.001, 7), (1e301, 0)):
            got = app.Run(prefix + "P7EarlyDepth", 21, 19, 14, 0.00163,
                          0.03978, 0.000815, 0.004, 0.003, 0.05, median_ratio)
            assert got == expected, (median_ratio, got)
        for selection, kind, expected in [
            ("", "PASS", "B+"), ("OFF", "PASS", "B+"), ("PROBE", "SEARCH", "B+"),
            ("PROBE", "PRESCRIBED", "B+"), ("PROBE", "COUPLED", "B+"),
            ("PROBE", "INCO", "B+"), ("PROBE", "WATER", "B+"), ("PROBE", "PASS", "P+"),
            ("OFF", "FAIL", "B/NONCONVERGENCE_BOUNDARY"),
            ("PROBE", "FAIL", "P/PROBE_NONCONVERGED"),
            ("PROBE", "CANCEL", "P/NUMERICAL_FAILURE"),
            ("PROBE", "ERROR", "P/NUMERICAL_FAILURE"),
            ("PROBE", "STALL", "P/LOW_LOAD_PROGRESS"),
            ("PROBE", "CANCEL_STALL", "P/NUMERICAL_FAILURE"),
            ("PROBE", "FALSE_STALL", "P/NUMERICAL_FAILURE"),
            ("PROBE", "NO_PLASTIC", "P/NUMERICAL_FAILURE"),
            ("PROBE", "NO_JUMP", "P/NONCONVERGENCE_BOUNDARY"),
        ]:
            got = app.Run(prefix + "ReplayCase", selection, kind)
            assert got == expected, (selection, kind, got)
        print("PASS: 4 seed cases, median windows/ratios, 6 cutback decisions, 6 early exits/guards, 17 single-pass scenarios", flush=True)
    finally:
        if book is not None:
            book.Close(False)
        app.Quit()


if __name__ == "__main__":
    main()
