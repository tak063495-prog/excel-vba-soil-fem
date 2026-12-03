Option Explicit
' Opt-in small-displacement, zero-dilatancy Coulomb spring with signed plastic slip.
' Stmat(12,gp) is unused by the legacy JOINT; mStmat is the committed state.
' No Element_Data layout change: native state copies and rollback include this slot.
Public FEMJointHistoryActive As Boolean
Private mReadFailure As String

Public Function FEMJointHistoryReadFailure() As String
  FEMJointHistoryReadFailure = mReadFailure
End Function

' A committed closed spring obeys tau = ks * (s - sp), before any return.
' Use restored coordinates/displacements and gauss.csv traction, not a rebuild
' that would project an inconsistent history back onto the Coulomb cap.
Private Function JointHistoryMatchesTraction(ByVal e As Long, ByVal gp As Long, ByVal plasticSlip As Double) As Boolean
  Dim xi As Double, n(0 To 2) As Double, dn(0 To 2) As Double
  Dim dx As Double, dy As Double, jac As Double, tx As Double, ty As Double
  Dim a As Long, master As Long, slave As Long, ux As Double, uy As Double
  Dim slip As Double, gap As Double, kn As Double, ks As Double, expected As Double, saved As Double, tol As Double
  If gp = 0 Then
    xi = -0.774596669241483
  ElseIf gp = 2 Then
    xi = 0.774596669241483
  End If
  n(0) = 0.5 * xi * (xi - 1#): n(1) = 0.5 * xi * (xi + 1#): n(2) = 1# - xi * xi
  dn(0) = xi - 0.5: dn(1) = xi + 0.5: dn(2) = -2# * xi
  For a = 0 To 2
    master = Elem(e).node(a)
    If master < 0 Or master >= NumberOfFreeNode Then Exit Function
    dx = dx + dn(a) * XXX(2 * master): dy = dy + dn(a) * XXX(2 * master + 1)
  Next a
  jac = Sqr(dx * dx + dy * dy): If jac < 0.000000000001 Then Exit Function
  tx = dx / jac: ty = dy / jac
  For a = 0 To 2
    master = Elem(e).node(a): slave = Elem(e).node(a + 3)
    If slave < 0 Or slave >= NumberOfFreeNode Then Exit Function
    ux = TDisp(2 * slave) - TDisp(2 * master): uy = TDisp(2 * slave + 1) - TDisp(2 * master + 1)
    slip = slip + n(a) * (ux * tx + uy * ty)
    gap = gap + n(a) * (ux * ty - uy * tx)
  Next a
  If Not Material(Elem(e).MatNo).AllowTension And gap > 0.000000000001 Then
    ' Opening freezes sp: zero traction cannot independently determine history.
    JointHistoryMatchesTraction = True: Exit Function
  End If
  kn = Material(Elem(e).MatNo).kn: If kn <= 0# Then kn = Material(Elem(e).MatNo).young
  ks = Material(Elem(e).MatNo).ks: If ks <= 0# Then ks = 0.1 * kn
  expected = ks * (slip - plasticSlip): saved = Elem(e).Stmat(1, gp)
  tol = 0.000000001 * (1# + Abs(saved) + Abs(ks * slip) + Abs(ks * plasticSlip))
  JointHistoryMatchesTraction = P2IsFinite(expected) And P2IsFinite(saved) And Abs(expected - saved) <= tol
  If Not JointHistoryMatchesTraction Then mReadFailure = " 期待せん断応力[kPa]=" & CStr(expected) & " 保存値[kPa]=" & CStr(saved)
End Function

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

Public Function FEMJointHistoryRead(ByVal folder As String, ByVal stageId As Long, Optional ByVal requireTractionMatch As Boolean = False) As Boolean
  Dim f As Integer, e As Long, g As Long, line As String, fields() As String, values() As Double, errNumber As Long
  On Error GoTo Failed
  Err.Clear
  mReadFailure = ""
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
  If requireTractionMatch Then
    ' Validate saved tractions before committing ANY plastic-slip value.
    For e = 0 To NumberOfElement - 1
      If Elem(e).IsJoint And P3IsElementActive(e) Then
        For g = 0 To 2
          If Not JointHistoryMatchesTraction(e, g, values(g, e)) Then
            mReadFailure = "接合面の塑性すべり履歴と保存せん断応力が一致しません。要素ID=" & CStr(e + 1) & " 積分点=" & CStr(g + 1) & mReadFailure
            GoTo Failed
          End If
        Next g
      End If
    Next e
  End If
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
