Option Explicit
' Opt-in small-displacement, zero-dilatancy Coulomb spring with signed plastic slip.
' Stmat(12,gp) is unused by the legacy JOINT; mStmat is the committed state.
' No Element_Data layout change: native state copies and rollback include this slot.
Public FEMJointHistoryActive As Boolean

Public Function FEMJointHistoryValidate() As Boolean
  Dim value As String, number As Double
  FEMJointHistoryActive = False
  value = FEMReadTextSetting("JOINT_PLASTIC_HISTORY", "0")
  If Not IsNumeric(value) Then GoTo Invalid
  number = CDbl(value)
  If number <> 0# And number <> 1# Then GoTo Invalid
  If number = 1# Then
    If Not FEMDeformationMode() Then GoTo Invalid
    FEMJointHistoryActive = True
  End If
  FEMJointHistoryValidate = True: Exit Function
Invalid:
  SetAnalysisFailure RESULT_INPUT_ERROR, "JOINT_PLASTIC_HISTORY は変形解析で0または1を指定してください。", vbObjectError + 8270, -1, -1, 0, 0
End Function

Public Function FEMJointHistorySignature() As String
  ' Read raw input afresh, including before a resumed analysis initializes flags.
  If Val(FEMReadTextSetting("JOINT_PLASTIC_HISTORY", "0")) <> 0# Then FEMJointHistorySignature = "JOINT_PLASTIC_V1"
End Function

Public Function FEMJointHistoryWrite(ByVal folder As String, ByVal stageId As Long) As Boolean
  Dim f As Integer, e As Long, g As Long, errNumber As Long
  On Error GoTo Failed
  Err.Clear
  If Not FEMJointHistoryActive Then FEMJointHistoryWrite = True: Exit Function
  f = FreeFile: Open folder & Application.PathSeparator & "joint_history.csv" For Output As #f
  Print #f, "JOINT_PLASTIC_V1," & CStr(stageId) & "," & CStr(NumberOfElement)
  Print #f, "elem,gp,plastic_slip_m"
  For e = 0 To NumberOfElement - 1
    If Elem(e).IsJoint Then
      For g = 0 To 2
        If Not P2IsFinite(Elem(e).mStmat(12, g)) Then GoTo Failed
        Print #f, CStr(e + 1) & "," & CStr(g) & "," & FEMCheckpointNumber(Elem(e).mStmat(12, g))
      Next g
    End If
  Next e
  Close #f: f = 0: FEMJointHistoryWrite = True: Exit Function
Failed:
  errNumber = Err.Number
  On Error Resume Next: If f <> 0 Then Close #f
  On Error GoTo 0
  If errNumber = 18 Then P3UserCancel = True: P3SearchFatal = True: Err.Raise 18
End Function

Public Function FEMJointHistoryRead(ByVal folder As String, ByVal stageId As Long) As Boolean
  Dim f As Integer, e As Long, g As Long, line As String, fields() As String, values() As Double, errNumber As Long
  On Error GoTo Failed
  Err.Clear
  If Not FEMJointHistoryActive Then FEMJointHistoryRead = True: Exit Function
  f = FreeFile: Open folder & Application.PathSeparator & "joint_history.csv" For Input As #f
  Line Input #f, line
  If line <> "JOINT_PLASTIC_V1," & CStr(stageId) & "," & CStr(NumberOfElement) Then GoTo Failed
  Line Input #f, line: If line <> "elem,gp,plastic_slip_m" Then GoTo Failed
  ReDim values(0 To 2, 0 To NumberOfElement - 1)
  For e = 0 To NumberOfElement - 1
    If Elem(e).IsJoint Then
      For g = 0 To 2
        If EOF(f) Then GoTo Failed
        Line Input #f, line: fields = Split(line, ",")
        If UBound(fields) <> 2 Then GoTo Failed
        If fields(0) <> CStr(e + 1) Or fields(1) <> CStr(g) Then GoTo Failed
        If Not FEMCheckpointParseInvariant(fields(2), values(g, e)) Then GoTo Failed
        If Not P2IsFinite(values(g, e)) Then GoTo Failed
      Next g
    End If
  Next e
  If Not EOF(f) Then GoTo Failed
  Close #f: f = 0
  ' All checks precede mutation, including committed state needed by joint rebuild.
  For e = 0 To NumberOfElement - 1
    If Elem(e).IsJoint Then
      For g = 0 To 2
        Elem(e).Stmat(12, g) = values(g, e): Elem(e).mStmat(12, g) = values(g, e)
      Next g
    End If
  Next e
  FEMJointHistoryRead = True: Exit Function
Failed:
  errNumber = Err.Number
  On Error Resume Next: If f <> 0 Then Close #f
  On Error GoTo 0
  If errNumber = 18 Then P3UserCancel = True: P3SearchFatal = True: Err.Raise 18
End Function
