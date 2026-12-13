"""Run the VBA failure-display path and intercept the modal call in a scratch book."""
from pathlib import Path

import win32com.client


VBA = Path(__file__).resolve().parents[1] / "src/vba"


def routine(module, signature, end):
    source = (VBA / (module + ".bas")).read_text(encoding="utf-8-sig")
    start = source.index(signature)
    return source[start:source.index(end, start) + len(end)]


DRIVER = """
Option Explicit
Private Const RESULT_NONCONVERGED As String = "NONCONVERGED"
Private ResultStatus As String, P3SrmTrialClassification As String, AnalysisMessage As String
Private AnalysisErrorNumber As Long, SuppressUserMessages As Boolean
Private P3FailureResidual As Double, P3FailureLinearResidual As Double, P3FailurePlasticPoints As Long
Private P3FailureKind As String, modal As String, finish As String, atDialog As String
Private Function P2IsFinite(ByVal v As Double) As Boolean
  P2IsFinite = Abs(v) < 1E+300
End Function
Private Sub FEMProgressFinish(ByVal ok As Boolean, ByVal detail As String)
  finish = detail
  Application.StatusBar = "restored"
End Sub
Private Sub CaptureDialog(ByVal detail As String, ByVal style As Long)
  modal = detail
  atDialog = CStr(Application.StatusBar)
End Sub
Public Function CheckDisplay(ByVal shortened As Boolean, ByVal status As String, _
                             ByVal code As Long, ByVal silent As Boolean) As Variant
  AnalysisMessage = "反復上限。相対残差=1.554E-04 補正比=1.881E-06"
  AnalysisErrorNumber = code
  ResultStatus = status
  P3FailureKind = "GLOBAL_ITERATION_LIMIT"
  P3FailurePlasticPoints = 1
  P3FailureResidual = 0.0001554
  P3SrmTrialClassification = P3SrmFailureClass(shortened)
  SuppressUserMessages = silent
  modal = "": finish = "": atDialog = ""
  Application.StatusBar = "running"
  P7DescribeProbeFailure
  FinishAnalysisFailure
  CheckDisplay = Array(P3SrmTrialClassification, AnalysisMessage, finish, modal, atDialog, _
                       CStr(Application.StatusBar), AnalysisErrorNumber)
End Function
"""


def main():
    display = routine("CONTROL", "Private Sub FinishAnalysisFailure(", "End Sub")
    assert display.count("MsgBox ") == 1
    src = "\n".join([DRIVER, routine("FEMEngine", "Public Function P3SrmFailureClass(", "End Function"),
                     routine("FEMEngine", "Private Sub P7DescribeProbeFailure(", "End Sub"),
                     display.replace("MsgBox ", "CaptureDialog ")])
    app = win32com.client.DispatchEx("Excel.Application")
    app.DisplayAlerts = False
    wb = None
    try:
        wb = app.Workbooks.Add()
        wb.VBProject.VBComponents.Add(1).CodeModule.AddFromString(src)
        run = "'" + wb.Name + "'!CheckDisplay"
        original = "反復上限。相対残差=1.554E-04 補正比=1.881E-06"
        for shortened, status, code, silent in [
            (False, "NONCONVERGED", 3203, False), (True, "NONCONVERGED", 3203, False),
            (True, "NONCONVERGED", 18, False), (True, "RUNTIME_ERROR", 5, False),
            (True, "NONCONVERGED", 3203, True),
        ]:
            kind, text, finish, modal, visible, restored, error = app.Run(run, shortened, status, code, silent)
            probe = shortened and code == 3203
            assert (kind == "PROBE_NONCONVERGED") == probe
            assert text.endswith(original) and finish == status + "  " + text
            assert error == code and restored == "restored"
            if probe:
                assert "短縮経路で未収束" in text and "通常経路は未判定" in text
                assert "SRM_CUTBACK_MODE=OFF" in text
            else:
                assert text == original
            if silent:
                assert modal == visible == ""
            else:
                assert modal.endswith(text) and "Fs=" not in modal and "Fs=" not in finish
                assert visible == (finish.replace("\r\n", "  ") if probe else "restored")
        print("PASS: 5 display cases including cancellation and silent mode")
    finally:
        if wb is not None:
            wb.Close(False)
        app.Quit()


if __name__ == "__main__":
    main()
