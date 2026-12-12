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
Private P3LastSuccessStepSize As Double, ResultStatus As String, P3SrmTrialFailNote As String
Private Const RESULT_NONCONVERGED As String = "NONCONVERGED"
Private mode As String, fixed As Double, calls As String, scenario As String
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
Private Sub P6SolverEvent(k, v)
  calls = calls & "E"
End Sub
Private Sub P3ClearTransientFailure()
  calls = calls & "C"
End Sub
Private Function P3SetMaterialForStrengthFactor(fs)
  P3SetMaterialForStrengthFactor = fs = 1.3 And P3LastSuccessStepSize = 0.1
End Function
Private Function P3ReplayStages(n)
  If mP7ProbeEnabled Then
    calls = calls & "P"
    mP7ProbeUsed = scenario <> "NO_JUMP"
    P3LastSuccessStepSize = 0.2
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
  P3SrmReplayLimit = 1: P3LastSuccessStepSize = 0.1
  If P7ReplayFixedTrial(1.3) Then calls = calls & "+"
  ReplayCase = calls
End Function
"""


def main():
    constants = [next(line for line in CORE.splitlines() if line.startswith("Public Const " + key + " "))
                 for key in ("P3_ENGINEERING_RESIDUAL", "P3_MAX_STEP_RETRIES", "P3_MIN_STEP_FACTOR")]
    src = "\n".join(["Option Explicit", *constants, STUB,
                     function("P7ProbeDepth").replace("Private Function", "Public Function"),
                     function("P7ReplayFixedTrial")])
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
        for selection, kind, expected in [
            ("", "PASS", "B+"), ("OFF", "PASS", "B+"), ("PROBE", "SEARCH", "B+"),
            ("PROBE", "INCO", "B+"), ("PROBE", "WATER", "B+"), ("PROBE", "PASS", "P+"),
            ("PROBE", "RETRY", "PECB+"), ("PROBE", "FAIL", "PECB"),
            ("PROBE", "CANCEL", "P"), ("PROBE", "ERROR", "P"), ("PROBE", "NO_JUMP", "P"),
        ]:
            got = app.Run(prefix + "ReplayCase", selection, kind)
            assert got == expected, (selection, kind, got)
        print("PASS: 6 cutback decisions, 11 replay scenarios", flush=True)
    finally:
        if book is not None:
            book.Close(False)
        app.Quit()


if __name__ == "__main__":
    main()
