Option Explicit

' The zero-increment optimization retains the accepted constitutive tangent.
' Preserve it across Excel restart rather than silently replacing it by D_elastic.
' Binary Double storage also preserves small nonsymmetric tangent components.
Public Function FEMRestartNumericsWrite(ByVal folder As String, ByVal stageId As Long) As Boolean
  Dim f As Integer, e As Long, g As Long, i As Long, j As Long, p As Long
  Dim values() As Double, magic As Long, version As Long, count As Long, width As Long, errNumber As Long
  On Error GoTo Failed
  If Not FEMDeformationMode() Then FEMRestartNumericsWrite = True: Exit Function
  count = NumberOfElement: width = 60: magic = &H44464331: version = 1
  If count < 1 Then Exit Function
  ReDim values(0 To count * 4 * width - 1)
  For e = 0 To count - 1
    For g = 0 To 3
      For i = 0 To 2
        For j = 0 To 2: values(p) = Elem(e).Dpmat(i, j, g): p = p + 1: Next j
      Next i
      For i = 0 To 2
        For j = 0 To 15: values(p) = Elem(e).Spmat(i, j, g): p = p + 1: Next j
      Next i
      values(p) = IIf(Elem(e).SpmatValid(g), 1, 0): p = p + 1
      values(p) = Elem(e).P2LastSuccessfulSubsteps(g): p = p + 1
      values(p) = Elem(e).P2EasySubstepStreak(g): p = p + 1
    Next g
  Next e
  For i = 0 To UBound(values): If Not P2IsFinite(values(i)) Then Exit Function
  Next i
  f = FreeFile: Open folder & Application.PathSeparator & "constitutive_tangent.bin" For Binary Access Write As #f
  Put #f, , magic: Put #f, , version: Put #f, , count: Put #f, , stageId: Put #f, , NumberOfFreeNode: Put #f, , width
  Put #f, , values
  Close #f: f = 0: FEMRestartNumericsWrite = True: Exit Function
Failed:
  errNumber = Err.Number
  On Error Resume Next: If f <> 0 Then Close #f
  On Error GoTo 0
  If errNumber = 18 Then P3UserCancel = True: P3SearchFatal = True: Err.Raise 18
End Function

Public Function FEMRestartNumericsRead(ByVal folder As String, ByVal stageId As Long) As Boolean
  Dim f As Integer, e As Long, g As Long, i As Long, j As Long, p As Long
  Dim values() As Double, magic As Long, version As Long, count As Long, savedStage As Long, nodes As Long, width As Long, errNumber As Long
  On Error GoTo Failed
  If Not FEMDeformationMode() Then FEMRestartNumericsRead = True: Exit Function
  If Dir$(folder & Application.PathSeparator & "constitutive_tangent.bin") = "" Then Exit Function
  f = FreeFile: Open folder & Application.PathSeparator & "constitutive_tangent.bin" For Binary Access Read As #f
  If LOF(f) < 24 Then GoTo Failed
  Get #f, , magic: Get #f, , version: Get #f, , count: Get #f, , savedStage: Get #f, , nodes: Get #f, , width
  If magic <> &H44464331 Or version <> 1 Or count <> NumberOfElement Or count < 1 Or savedStage <> stageId Or nodes <> NumberOfFreeNode Or width <> 60 Then GoTo Failed
  If CDbl(LOF(f)) <> 24# + CDbl(count) * 4# * 60# * 8# Then GoTo Failed
  ReDim values(0 To count * 4 * width - 1)
  Get #f, , values: Close #f: f = 0
  For i = 0 To UBound(values): If Not P2IsFinite(values(i)) Then GoTo Failed
  Next i
  For p = 0 To UBound(values) Step 60
    If values(p + 57) <> 0# And values(p + 57) <> 1# Then GoTo Failed
    If values(p + 58) <> Fix(values(p + 58)) Or values(p + 58) < 1# Or values(p + 58) > P2_DEFAULT_MAX_SUBSTEPS Then GoTo Failed
    If values(p + 59) <> Fix(values(p + 59)) Or values(p + 59) < 0# Or values(p + 59) > 8# Then GoTo Failed
  Next p
  ' All fields are checked before altering the accepted material state.
  p = 0
  For e = 0 To count - 1
    For g = 0 To 3
      For i = 0 To 2
        For j = 0 To 2: Elem(e).Dpmat(i, j, g) = values(p): p = p + 1: Next j
      Next i
      For i = 0 To 2
        For j = 0 To 15: Elem(e).Spmat(i, j, g) = values(p): p = p + 1: Next j
      Next i
      Elem(e).SpmatValid(g) = (values(p) = 1#): p = p + 1
      Elem(e).P2LastSuccessfulSubsteps(g) = CLng(values(p)): p = p + 1
      Elem(e).P2EasySubstepStreak(g) = CLng(values(p)): p = p + 1
    Next g
    Elem(e).TangentDirty = True
  Next e
  P6InvalidateTangentGeneration
  FEMRestartNumericsRead = True: Exit Function
Failed:
  errNumber = Err.Number
  On Error Resume Next: If f <> 0 Then Close #f
  On Error GoTo 0
  If errNumber = 18 Then P3UserCancel = True: P3SearchFatal = True: Err.Raise 18
End Function

Public Function FEMCheckpointNumber(ByVal value As Double) As String
  If FEMDeformationMode() Then
    FEMCheckpointNumber = Replace$(Format$(value, "0.0000000000000000E+00"), Application.International(xlDecimalSeparator), ".")
  Else
    FEMCheckpointNumber = Format$(value, "0.000000000000")
  End If
End Function

' Strict locale-independent decimal grammar for new history sidecars.
Public Function FEMCheckpointParseInvariant(ByVal text As String, ByRef value As Double) As Boolean
  Dim cursor As Long, digits As Long, exponentDigits As Long, ch As String, hasDot As Boolean, inExponent As Boolean, errNumber As Long
  On Error GoTo Failed
  value = 0#
  If Len(text) = 0 Then Exit Function
  cursor = 1
  If Left$(text, 1) = "+" Or Left$(text, 1) = "-" Then cursor = 2
  Do While cursor <= Len(text)
    ch = Mid$(text, cursor, 1)
    If ch >= "0" And ch <= "9" Then
      If inExponent Then exponentDigits = exponentDigits + 1 Else digits = digits + 1
    ElseIf ch = "." And Not hasDot And Not inExponent Then
      hasDot = True
    ElseIf (ch = "E" Or ch = "e") And Not inExponent And digits > 0 Then
      inExponent = True
      If cursor < Len(text) Then
        ch = Mid$(text, cursor + 1, 1)
        If ch = "+" Or ch = "-" Then cursor = cursor + 1
      End If
    Else
      Exit Function
    End If
    cursor = cursor + 1
  Loop
  If digits = 0 Or (inExponent And exponentDigits = 0) Then Exit Function
  value = Val(text)
  If Not P2IsFinite(value) Then value = 0#: Exit Function
  FEMCheckpointParseInvariant = True: Exit Function
Failed:
  errNumber = Err.Number
  value = 0#
  If errNumber = 18 Then P3UserCancel = True: P3SearchFatal = True: Err.Raise 18
End Function
