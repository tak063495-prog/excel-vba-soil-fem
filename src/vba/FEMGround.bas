Option Explicit

' Explicit, dry, small-strain pre-failure Duncan-Chang incremental model.
' Constant nu: the stress path during a strain increment is a straight ray.
' Integrate its scalar compliance, split exactly at the historical q peak.
' The default MC path, original UDTs and native ABI are untouched.
Public FEMGroundActive As Boolean
Private Type GroundParameters
  pref As Double
  n As Double
  rf As Double
  urRatio As Double
  m As Double
  scMin As Double
  etMin As Double
End Type
Private mParameters() As GroundParameters
Private mSelected() As Boolean
Private mCommittedPeak() As Double, mTrialPeak() As Double
Private mMapFailure As String

Public Sub FEMGroundReset()
  FEMGroundActive = False
  Erase mParameters: Erase mSelected: Erase mCommittedPeak: Erase mTrialPeak
End Sub

Private Function GroundSheet() As Worksheet
  On Error Resume Next: Set GroundSheet = ThisWorkbook.Worksheets("地盤剛性"): On Error GoTo 0
End Function

Public Sub FEMGroundInstall()
  Dim ws As Worksheet
  Set ws = GroundSheet()
  If Not ws Is Nothing Then Exit Sub
  Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
  ws.Name = "地盤剛性"
  ws.Range("A1").Value2 = "モデル": ws.Range("B1").Value2 = "OFF"
  ws.Range("B1").Validation.Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Formula1:="OFF" & Application.International(xlListSeparator) & "DUNCAN_CHANG"
  ws.Range("A2:I2").Merge
  ws.Range("A2").Value2 = "任意の乾燥・元強度Fs=1・降伏前モデル。E_iは材料データのE。試験による較正は別途必要。"
  ws.Range("A3:I3").Value2 = Array("材料番号", "基準圧力kPa", "載荷指数n", "破壊比Rf", "除荷E/E_i", "除荷指数m", "最小拘束圧kPa", "最小接線E kPa", "根拠・仮定")
  ws.Columns("A").ColumnWidth = 14: ws.Columns("B:H").ColumnWidth = 16: ws.Columns("I").ColumnWidth = 48
  ws.Range("A2:I3").WrapText = True: ws.Rows(2).RowHeight = 36: ws.Rows(3).RowHeight = 32
  ws.Range("A3:I3").Font.Bold = True
End Sub

Public Function FEMGroundSignature() As String
  Dim ws As Worksheet, rowNo As Long, col As Long, lastRow As Long, h As Double, s As String, j As Long, value As Variant
  Set ws = GroundSheet(): If ws Is Nothing Then Exit Function
  If UCase$(Trim$(CStr(ws.Range("B1").Value2))) = "OFF" Then Exit Function
  h = 37#: lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
  If lastRow > 2000 Then Err.Raise vbObjectError + 8260, , "地盤剛性は2000行以内で指定してください。"
  s = UCase$(Trim$(CStr(ws.Range("B1").Value2)))
  For j = 1 To Len(s): h = P6FingerprintStep(h, CDbl(AscW(Mid$(s, j, 1)))): Next j
  For rowNo = 4 To lastRow
    For col = 1 To 8
      value = ws.Cells(rowNo, col).Value2
      If Not IsError(value) And IsNumeric(value) Then
        s = Replace$(Format$(CDbl(value), "0.0000000000000000E+00"), Application.International(xlDecimalSeparator), ".")
      Else
        s = CStr(value)
      End If
      h = P6FingerprintStep(h, CDbl(Len(s)))
      For j = 1 To Len(s): h = P6FingerprintStep(h, CDbl(AscW(Mid$(s, j, 1)))): Next j
    Next col
  Next rowNo
  FEMGroundSignature = "DC_PREF_V1:" & Format$(h, "0")
End Function

Private Function GroundNumber(ByVal value As Variant) As Double
  If IsError(value) Or IsEmpty(value) Then Err.Raise vbObjectError + 8260, , "地盤剛性の数値が未入力です。"
  If Not IsNumeric(value) Then Err.Raise vbObjectError + 8260, , "地盤剛性に数値を入力してください。"
  GroundNumber = CDbl(value)
  If Not P2IsFinite(GroundNumber) Then Err.Raise vbObjectError + 8260, , "地盤剛性の値が有限ではありません。"
End Function

Public Function FEMGroundValidatePlan() As Boolean
  Dim ws As Worksheet, model As String, r As Long, j As Long, mat As Long, id As Double, count As Long
  Dim kind As String
  On Error GoTo Failed
  Err.Clear
  FEMGroundReset
  Set ws = GroundSheet()
  If ws Is Nothing Then FEMGroundValidatePlan = True: Exit Function
  model = UCase$(Trim$(CStr(ws.Range("B1").Value2)))
  If model = "OFF" Then FEMGroundValidatePlan = True: Exit Function
  If model <> "DUNCAN_CHANG" Then Err.Raise vbObjectError + 8260, , "地盤剛性B1はOFFまたはDUNCAN_CHANGです。"
  If Not FEMDeformationMode() Or GWEnabled() Or P6MixedUP Then Err.Raise vbObjectError + 8260, , "Duncan-Changは乾燥・変形解析Fs=1・通常変位法で指定してください。水連成・SRMには適用しません。"
  For j = 1 To P3StageN
    If P3StageOn(j) Then
      kind = P3StageKind(j)
      If kind <> "GRAVITY" And kind <> "K0_INIT" And kind <> "REFERENCE_U" And kind <> "APPLY" And kind <> "LOAD" And kind <> "UNLOAD" Then Err.Raise vbObjectError + 8260, , "Duncan-Changの検証範囲は自重・乾燥K0・基準・載荷・除荷です。"
    End If
  Next j
  ReDim mParameters(0 To NumberOfMaterial - 1): ReDim mSelected(0 To NumberOfMaterial - 1)
  For j = 0 To NumberOfElement - 1
    If Elem(j).IsJoint Then Err.Raise vbObjectError + 8260, , "Duncan-Changと接合要素の同時利用は未検証です。"
  Next j
  r = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
  If r < 4 Or r > 2000 Then Err.Raise vbObjectError + 8260, , "地盤剛性の材料行を4行目以降に指定してください。"
  For j = 4 To r
    id = GroundNumber(ws.Cells(j, 1).Value2)
    If id <> Fix(id) Or id < 1 Or id > NumberOfMaterial Then Err.Raise vbObjectError + 8260, , "地盤剛性の材料番号が不正です。"
    mat = CLng(id) - 1
    If mSelected(mat) Then Err.Raise vbObjectError + 8260, , "地盤剛性の材料番号が重複しています。"
    If Material(mat).kind <> "SOIL" Or Abs(Material(mat).psai) > 0.000000000001 Then Err.Raise vbObjectError + 8260, , "Duncan-Changの対象はSOILかつ膨張角0です。このモデルでMC塑性膨張は表現しません。"
    If Material(mat).cohesion = 0# And Material(mat).fai = 0# Then Err.Raise vbObjectError + 8260, , "Duncan-Changに強度0の材料は指定できません。"
    With mParameters(mat)
      .pref = GroundNumber(ws.Cells(j, 2).Value2): .n = GroundNumber(ws.Cells(j, 3).Value2)
      .rf = GroundNumber(ws.Cells(j, 4).Value2): .urRatio = GroundNumber(ws.Cells(j, 5).Value2)
      .m = GroundNumber(ws.Cells(j, 6).Value2): .scMin = GroundNumber(ws.Cells(j, 7).Value2): .etMin = GroundNumber(ws.Cells(j, 8).Value2)
      If .pref <= 0# Or .n < 0# Or .n > 1# Or .rf <= 0# Or .rf >= 1# Or .urRatio < 1# Or .m < 0# Or .m > 1# Or .scMin <= 0# Or .etMin <= 0# Then Err.Raise vbObjectError + 8260, , "地盤剛性のパラメータ範囲が不正です。Pref,SCmin,Etmin>0、0<=n,m<=1、0<Rf<1、除荷倍率>=1。"
    End With
    mSelected(mat) = True: count = count + 1
  Next j
  If count = 0 Then Err.Raise vbObjectError + 8260, , "Duncan-Changの対象材料がありません。"
  ReDim mCommittedPeak(0 To 3, 0 To NumberOfElement - 1): ReDim mTrialPeak(0 To 3, 0 To NumberOfElement - 1)
  FEMGroundActive = True: FEMGroundValidatePlan = True: Exit Function
Failed:
  FEMGroundActive = False
  SetAnalysisFailure RESULT_INPUT_ERROR, Err.Description, Err.Number, -1, -1, 0, 0
End Function

Public Function FEMGroundHasMaterial(ByVal mat As Long) As Boolean
  If Not FEMGroundActive Then Exit Function
  If mat < 0 Or mat >= NumberOfMaterial Then Exit Function
  FEMGroundHasMaterial = mSelected(mat)
End Function

Private Sub DCPrincipal(ByRef stress() As Double, ByRef s1 As Double, ByRef s2 As Double, ByRef s3 As Double)
  Dim mean As Double, radius As Double
  mean = 0.5 * (stress(0) + stress(1)): radius = Sqr((0.5 * (stress(0) - stress(1))) ^ 2 + stress(2) ^ 2)
  P1SortPrincipal3 mean + radius, mean - radius, stress(3), s1, s2, s3
End Sub

Private Function DCQ(ByRef start() As Double, ByRef direction() As Double, ByVal alpha As Double) As Double
  Dim s(0 To 3) As Double, i As Long, a As Double, b As Double, c As Double
  For i = 0 To 3: s(i) = start(i) + alpha * direction(i): Next i
  DCPrincipal s, a, b, c: DCQ = a - c
End Function

Private Function DCQDirectional(ByRef start() As Double, ByRef direction() As Double) As Double
  Dim value(0 To 2) As Double, rate(0 To 2) As Double, mean As Double, radius As Double, diff As Double
  Dim meanRate As Double, radiusRate As Double, top As Double, bottom As Double, topRate As Double, bottomRate As Double
  Dim stressScale As Double, tol As Double, i As Long
  mean = 0.5 * (start(0) + start(1)): diff = 0.5 * (start(0) - start(1))
  radius = Sqr(diff * diff + start(2) * start(2)): meanRate = 0.5 * (direction(0) + direction(1))
  For i = 0 To 3: If Abs(start(i)) > stressScale Then stressScale = Abs(start(i))
  Next i
  tol = 0.000000000001 * (1# + stressScale)
  If radius > tol Then
    radiusRate = (0.5 * diff * (direction(0) - direction(1)) + start(2) * direction(2)) / radius
  Else
    radiusRate = Sqr((0.5 * (direction(0) - direction(1))) ^ 2 + direction(2) ^ 2)
  End If
  value(0) = mean + radius: value(1) = mean - radius: value(2) = start(3)
  rate(0) = meanRate + radiusRate: rate(1) = meanRate - radiusRate: rate(2) = direction(3)
  top = value(0): bottom = value(0)
  For i = 1 To 2
    If value(i) > top Then top = value(i)
    If value(i) < bottom Then bottom = value(i)
  Next i
  topRate = -1E+300: bottomRate = 1E+300
  For i = 0 To 2
    If top - value(i) <= tol And rate(i) > topRate Then topRate = rate(i)
    If value(i) - bottom <= tol And rate(i) < bottomRate Then bottomRate = rate(i)
  Next i
  DCQDirectional = topRate - bottomRate
End Function

Private Function DCF(ByRef start() As Double, ByRef direction() As Double, ByVal alpha As Double, ByRef inputState As P2_MaterialPointInput) As Double
  Dim s(0 To 3) As Double, i As Long, a As Double, b As Double, c As Double, angle As Double
  For i = 0 To 3: s(i) = start(i) + alpha * direction(i): Next i
  DCPrincipal s, a, b, c: angle = inputState.frictionAngle * 3.14159265358979 / 180#
  DCF = a - c - (a + c) * Sin(angle) - 2# * inputState.cohesion * Cos(angle)
End Function

Private Function DCModulus(ByVal mat As Long, ByRef inputState As P2_MaterialPointInput, ByRef direction() As Double, ByVal alpha As Double, ByVal loading As Boolean, Optional ByVal clampMinimum As Boolean = True) As Double
  Dim s(0 To 3) As Double, a As Double, b As Double, c As Double, i As Long, angle As Double, ratio As Double, value As Double
  For i = 0 To 3: s(i) = inputState.PreviousStress(i) + alpha * direction(i): Next i
  DCPrincipal s, a, b, c
  With mParameters(mat)
    If c < .scMin Then c = .scMin
    If loading Then
      angle = inputState.frictionAngle * 3.14159265358979 / 180#
      ' q uses the actual principal difference; SCMIN regularizes confinement only.
      ratio = .rf * (1# - Sin(angle)) * DCQ(inputState.PreviousStress, direction, alpha) / (2# * inputState.cohesion * Cos(angle) + 2# * c * Sin(angle))
      value = inputState.young * (c / .pref) ^ .n * (1# - ratio) ^ 2
    Else
      value = inputState.young * .urRatio * (c / .pref) ^ .m
    End If
    If clampMinimum And value < .etMin Then value = .etMin
  End With
  If Not P2IsFinite(value) Or value < 0# Or (clampMinimum And value = 0#) Then Err.Raise vbObjectError + 8261, , "Duncan-Changの接線剛性が不正です。"
  DCModulus = value
End Function

Private Function DCIntegrand(ByVal mat As Long, ByRef inputState As P2_MaterialPointInput, ByRef direction() As Double, ByVal alpha As Double, ByVal loading As Boolean) As Double
  DCIntegrand = 1# / DCModulus(mat, inputState, direction, alpha, loading)
End Function

Private Function DCAdaptive(ByVal mat As Long, ByRef inputState As P2_MaterialPointInput, ByRef direction() As Double, ByVal loading As Boolean, ByVal left As Double, ByVal right As Double, ByVal fa As Double, ByVal fm As Double, ByVal fb As Double, ByVal whole As Double, ByVal tolerance As Double, ByVal depth As Long) As Double
  Dim mid As Double, f1 As Double, f2 As Double, part1 As Double, part2 As Double, delta As Double
  mid = 0.5 * (left + right)
  f1 = DCIntegrand(mat, inputState, direction, 0.5 * (left + mid), loading)
  f2 = DCIntegrand(mat, inputState, direction, 0.5 * (mid + right), loading)
  part1 = (mid - left) * (fa + 4# * f1 + fm) / 6#: part2 = (right - mid) * (fm + 4# * f2 + fb) / 6#
  delta = part1 + part2 - whole
  If Abs(delta) <= 15# * tolerance Then DCAdaptive = part1 + part2 + delta / 15#: Exit Function
  If depth >= 24 Then Err.Raise vbObjectError + 8261, , "Duncan-Changの局所積分が収束しません。"
  DCAdaptive = DCAdaptive(mat, inputState, direction, loading, left, mid, fa, f1, fm, part1, tolerance / 2#, depth + 1) + DCAdaptive(mat, inputState, direction, loading, mid, right, fm, f2, fb, part2, tolerance / 2#, depth + 1)
End Function

Private Sub DCPushBreak(ByRef points() As Double, ByRef count As Long, ByVal root As Double, ByVal left As Double, ByVal right As Double)
  Dim i As Long, tol As Double
  If Not P2IsFinite(root) Then Exit Sub
  tol = 0.0000000000001 * (1# + Abs(left) + Abs(right))
  If root <= left + tol Or root >= right - tol Then Exit Sub
  For i = 0 To count - 1: If Abs(points(i) - root) <= tol Then Exit Sub
  Next i
  If count > UBound(points) Then ReDim Preserve points(0 To 2 * UBound(points) + 1)
  points(count) = root: count = count + 1
End Sub

Private Sub DCPolynomialBreaks(ByVal a As Double, ByVal b As Double, ByVal c As Double, ByRef points() As Double, ByRef count As Long, ByVal left As Double, ByVal right As Double)
  Dim discr As Double, term As Double, q As Double
  If a = 0# Then
    If b <> 0# Then DCPushBreak points, count, -c / b, left, right
    Exit Sub
  End If
  discr = b * b - 4# * a * c: term = b * b + Abs(4# * a * c)
  If discr < 0# And Abs(discr) <= 0.0000000000001 * term Then discr = 0#
  If discr < 0# Then Exit Sub
  If b >= 0# Then q = -0.5 * (b + Sqr(discr)) Else q = -0.5 * (b - Sqr(discr))
  If q = 0# Then
    DCPushBreak points, count, -b / (2# * a), left, right
  Else
    DCPushBreak points, count, q / a, left, right
    DCPushBreak points, count, c / q, left, right
  End If
End Sub

Private Sub DCPressureBreaks(ByRef inputState As P2_MaterialPointInput, ByRef v() As Double, ByVal pressure As Double, ByRef points() As Double, ByRef count As Long, ByVal left As Double, ByVal right As Double)
  Dim x As Double, y As Double, t As Double
  x = inputState.PreviousStress(0) - pressure: y = inputState.PreviousStress(1) - pressure: t = inputState.PreviousStress(2)
  DCPolynomialBreaks v(0) * v(1) - v(2) ^ 2, x * v(1) + y * v(0) - 2# * t * v(2), x * y - t * t, points, count, left, right
  If v(3) <> 0# Then DCPushBreak points, count, (pressure - inputState.PreviousStress(3)) / v(3), left, right
End Sub

Private Sub DCSortBreaks(ByRef points() As Double, ByVal count As Long)
  Dim i As Long, j As Long, value As Double
  For i = 0 To count - 2
    For j = i + 1 To count - 1
      If points(j) < points(i) Then value = points(i): points(i) = points(j): points(j) = value
    Next j
  Next i
End Sub

Private Function DCIntegral(ByVal mat As Long, ByRef inputState As P2_MaterialPointInput, ByRef direction() As Double, ByVal left As Double, ByVal right As Double, ByVal loading As Boolean) As Double
  Dim fa As Double, fm As Double, fb As Double, whole As Double, points() As Double, count As Long, initialCount As Long
  Dim i As Long, j As Long, k As Long, x As Double, y As Double, t As Double, vx As Double, vy As Double, clipPressure As Double
  Dim l As Double, r As Double, previous As Double, current As Double, fPrevious As Double, fCurrent As Double, lo As Double, hi As Double, mid As Double, fMid As Double
  If right <= left Then Exit Function
  ReDim points(0 To 31): points(0) = left: points(1) = right: count = 2
  ' Split every nonsmooth spectral/confinement boundary BEFORE quadrature.
  ' Recursive Simpson error allocation must not chase a derivative jump forever.
  DCPressureBreaks inputState, direction, mParameters(mat).scMin, points, count, left, right
  x = inputState.PreviousStress(0) - inputState.PreviousStress(3)
  y = inputState.PreviousStress(1) - inputState.PreviousStress(3): t = inputState.PreviousStress(2)
  vx = direction(0) - direction(3): vy = direction(1) - direction(3)
  DCPolynomialBreaks vx * vy - direction(2) ^ 2, x * vy + y * vx - 2# * t * direction(2), x * y - t * t, points, count, left, right
  If direction(2) <> 0# Then DCPushBreak points, count, -t / direction(2), left, right
  If direction(0) <> direction(1) Then DCPushBreak points, count, (inputState.PreviousStress(1) - inputState.PreviousStress(0)) / (direction(0) - direction(1)), left, right
  If Not loading And mParameters(mat).m > 0# Then
    clipPressure = mParameters(mat).pref * (mParameters(mat).etMin / (inputState.young * mParameters(mat).urRatio)) ^ (1# / mParameters(mat).m)
    If clipPressure > mParameters(mat).scMin Then DCPressureBreaks inputState, direction, clipPressure, points, count, left, right
  End If
  DCSortBreaks points, count: initialCount = count
  If loading Then
    ' Locate crossings of the optional minimum E in each smooth spectral span.
    For i = 0 To initialCount - 2
      previous = points(i): fPrevious = DCModulus(mat, inputState, direction, previous, True, False) - mParameters(mat).etMin
      For j = 1 To 8
        current = points(i) + (points(i + 1) - points(i)) * CDbl(j) / 8#
        fCurrent = DCModulus(mat, inputState, direction, current, True, False) - mParameters(mat).etMin
        If (fPrevious < 0# And fCurrent > 0#) Or (fPrevious > 0# And fCurrent < 0#) Then
          lo = previous: hi = current
          For k = 1 To 52
            mid = 0.5 * (lo + hi): fMid = DCModulus(mat, inputState, direction, mid, True, False) - mParameters(mat).etMin
            If (fMid >= 0# And fPrevious >= 0#) Or (fMid <= 0# And fPrevious <= 0#) Then lo = mid Else hi = mid
          Next k
          DCPushBreak points, count, 0.5 * (lo + hi), left, right
        End If
        previous = current: fPrevious = fCurrent
      Next j
    Next i
    DCSortBreaks points, count
  End If
  For i = 0 To count - 2
    l = points(i): r = points(i + 1)
    fa = DCIntegrand(mat, inputState, direction, l, loading): fm = DCIntegrand(mat, inputState, direction, 0.5 * (l + r), loading): fb = DCIntegrand(mat, inputState, direction, r, loading)
    whole = (r - l) * (fa + 4# * fm + fb) / 6#
    DCIntegral = DCIntegral + DCAdaptive(mat, inputState, direction, loading, l, r, fa, fm, fb, whole, 0.00000000000001 * (1# + Abs(whole)) / CDbl(count - 1), 0)
  Next i
End Function

Private Function DCVirginAtOrigin(ByRef inputState As P2_MaterialPointInput, ByRef direction() As Double, ByVal peak As Double) As Boolean
  Dim i As Long, q0 As Double, stressScale As Double, norm As Double
  q0 = DCQ(inputState.PreviousStress, direction, 0#)
  For i = 0 To 3
    If Abs(inputState.PreviousStress(i)) > stressScale Then stressScale = Abs(inputState.PreviousStress(i))
    If Abs(direction(i)) > norm Then norm = Abs(direction(i))
  Next i
  ' q is convex along this straight stress ray. At its historical maximum,
  ' a nonnegative directional derivative means virgin loading from alpha=0.
  ' Do not locate a fictitious event by subtracting nearly equal q values:
  ' a tiny shear perturbation changes q only to SECOND order at tau=0.
  If peak - q0 <= 0.000000000001 * (1# + stressScale + peak) Then
    If DCQDirectional(inputState.PreviousStress, direction) >= -0.0000000001 * norm Then
      DCVirginAtOrigin = True
    End If
  End If
End Function

Private Function DCCompliance(ByVal mat As Long, ByRef inputState As P2_MaterialPointInput, ByRef direction() As Double, ByVal alpha As Double, ByVal peak As Double) As Double
  Dim lo As Double, hi As Double, mid As Double, i As Long, crossing As Double
  If DCVirginAtOrigin(inputState, direction, peak) Then
    DCCompliance = DCIntegral(mat, inputState, direction, 0#, alpha, True): Exit Function
  End If
  If DCQ(inputState.PreviousStress, direction, alpha) <= peak Then
    DCCompliance = DCIntegral(mat, inputState, direction, 0#, alpha, False): Exit Function
  End If
  hi = alpha
  For i = 1 To 48
    mid = 0.5 * (lo + hi)
    If DCQ(inputState.PreviousStress, direction, mid) > peak Then hi = mid Else lo = mid
  Next i
  crossing = 0.5 * (lo + hi)
  DCCompliance = DCIntegral(mat, inputState, direction, 0#, crossing, False) + DCIntegral(mat, inputState, direction, crossing, alpha, True)
End Function

Private Function DCStressMap(ByVal mat As Long, ByRef inputState As P2_MaterialPointInput, ByVal peak As Double, ByRef stress() As Double) As Boolean
  Dim v(0 To 3) As Double, a As Double, b As Double, c As Double, nu As Double, d As Double
  Dim i As Long, j As Long, lo As Double, hi As Double, mid As Double, value As Double, alpha As Double, nextAlpha As Double
  Dim lowFail As Double, highFail As Double, maxV As Double, strengthTolerance As Double
  mMapFailure = ""
  nu = inputState.Poisson: d = 1# / ((1# + nu) * (1# - 2# * nu))
  v(0) = d * ((1# - nu) * inputState.StrainIncrement(0) + nu * inputState.StrainIncrement(1))
  v(1) = d * (nu * inputState.StrainIncrement(0) + (1# - nu) * inputState.StrainIncrement(1))
  v(2) = inputState.StrainIncrement(2) / (2# * (1# + nu)): v(3) = nu * (v(0) + v(1))
  For i = 0 To 3: If Abs(v(i)) > maxV Then maxV = Abs(v(i))
  Next i
  If maxV = 0# Then
    For i = 0 To 3: stress(i) = inputState.PreviousStress(i): Next i
    DCStressMap = True: Exit Function
  End If
  a = DCQ(inputState.PreviousStress, v, 0#): If peak < a Then peak = a
  ' Reuse the existing material tolerance for floating-point roundoff at the
  ' c=0 cone apex. An exact >0 test rejects a full Newton unload to zero and
  ' leaves a larger engineering residual after repeated line-search cuts.
  strengthTolerance = P2_DEFAULT_TOLERANCE * (1# + Abs(inputState.PreviousStress(0)) + Abs(inputState.PreviousStress(1)) + Abs(inputState.PreviousStress(3)) + 2# * inputState.cohesion)
  If DCF(inputState.PreviousStress, v, 0#, inputState) > strengthTolerance Then mMapFailure = "INITIAL_STRESS_OUTSIDE_MC": Exit Function
  hi = DCModulus(mat, inputState, v, 0#, True)
  For j = 1 To 60
    If DCF(inputState.PreviousStress, v, hi, inputState) > strengthTolerance Then
      lowFail = 0#: highFail = hi
      For i = 1 To 56
        mid = 0.5 * (lowFail + highFail)
        If DCF(inputState.PreviousStress, v, mid, inputState) > strengthTolerance Then highFail = mid Else lowFail = mid
      Next i
      hi = lowFail
      If DCCompliance(mat, inputState, v, hi, peak) < 1# - 0.00000000001 Then mMapFailure = "STRAIN_TARGET_OUTSIDE_MC": Exit Function
      Exit For
    End If
    If DCCompliance(mat, inputState, v, hi, peak) >= 1# Then Exit For
    hi = hi * 2#
  Next j
  If j > 60 Then mMapFailure = "COMPLIANCE_BRACKET_LIMIT": Exit Function
  alpha = 0.5 * hi
  For j = 1 To 64
    value = DCCompliance(mat, inputState, v, alpha, peak)
    If Abs(value - 1#) < 0.0000000000001 Then Exit For
    If value < 1# Then lo = alpha Else hi = alpha
    nextAlpha = alpha - (value - 1#) * DCModulus(mat, inputState, v, alpha, DCVirginAtOrigin(inputState, v, peak) Or DCQ(inputState.PreviousStress, v, alpha) > peak)
    If nextAlpha <= lo Or nextAlpha >= hi Then nextAlpha = 0.5 * (lo + hi)
    alpha = nextAlpha
  Next j
  If j > 64 Then mMapFailure = "COMPLIANCE_ROOT_LIMIT;residual=" & Format$(value - 1#, "0.000E+00"): Exit Function
  For i = 0 To 3: stress(i) = inputState.PreviousStress(i) + alpha * v(i): Next i
  DCStressMap = True
End Function

Public Function FEMGroundPointUpdate(ByVal mat As Long, ByRef inputState As P2_MaterialPointInput, ByRef outputState As P2_MaterialPointOutput, ByRef peak As Double) As Boolean
  Dim probe As P2_MaterialPointInput, plus(0 To 3) As Double, minus(0 To 3) As Double, stress(0 To 3) As Double
  Dim i As Long, j As Long, k As Long, stepSize As Double, norm As Double, oldPeak As Double, v(0 To 3) As Double, errNumber As Long, detail As String
  Dim plusOK As Boolean, minusOK As Boolean, correction As Double, nu As Double, d As Double, boundaryScale As Double, context As String
  On Error GoTo Failed
  Err.Clear
  oldPeak = peak
  P2ResetOutput outputState
  If Not FEMGroundHasMaterial(mat) Or Not P2IsFinite(peak) Or peak < 0# Then GoTo Failed
  If Not P2IsFinite(inputState.young) Or Not P2IsFinite(inputState.Poisson) Or Not P2IsFinite(inputState.cohesion) Or Not P2IsFinite(inputState.frictionAngle) Or Not P2IsFinite(inputState.dilationAngle) Then GoTo Failed
  If inputState.young <= 0# Or inputState.Poisson < 0# Or inputState.Poisson >= 0.5 Or inputState.cohesion < 0# Or inputState.frictionAngle < 0# Or inputState.frictionAngle >= 90# Or Abs(inputState.dilationAngle) > 0.000000000001 Then GoTo Failed
  For i = 0 To 3: If Not P2IsFinite(inputState.PreviousStress(i)) Then GoTo Failed
  Next i
  For i = 0 To 2: If Not P2IsFinite(inputState.StrainIncrement(i)) Then GoTo Failed
  Next i
  norm = DCQ(inputState.PreviousStress, v, 0#): If peak < norm Then peak = norm
  If Not DCStressMap(mat, inputState, peak, stress) Then context = "BASE;peak=" & CStr(peak) & ";" & mMapFailure: GoTo Failed
  For i = 0 To 3
    If Not P2IsFinite(stress(i)) Then GoTo Failed
    outputState.Stress(i) = stress(i): outputState.TrialStress(i) = stress(i)
  Next i
  norm = 0#
  For j = 0 To 2: norm = norm + inputState.StrainIncrement(j) ^ 2: Next j
  norm = Sqr(norm): If norm < 0.001 Then norm = 0.001
  stepSize = 0.000001 * norm
  For j = 0 To 2
    probe = inputState: probe.StrainIncrement(j) = inputState.StrainIncrement(j) + stepSize
    plusOK = DCStressMap(mat, probe, oldPeak, plus)
    If Not plusOK Then context = "FD_PLUS_" & CStr(j) & ";peak=" & CStr(peak) & ";" & mMapFailure
    probe.StrainIncrement(j) = inputState.StrainIncrement(j) - stepSize
    minusOK = DCStressMap(mat, probe, oldPeak, minus)
    If Not minusOK Then context = context & ";FD_MINUS_" & CStr(j) & ";peak=" & CStr(peak) & ";" & mMapFailure
    If Not plusOK Or Not minusOK Then
      ' At the cohesionless zero-stress apex no full two-sided derivative exists.
      ' Retain the accepted force law, explicitly flag an initial correction
      ' operator, and still require the unchanged global force/correction tests.
      For i = 0 To 3: If Abs(stress(i)) > boundaryScale Then boundaryScale = Abs(stress(i))
      Next i
      If Abs(DCF(stress, v, 0#, inputState)) > 0.0000001 * (1# + boundaryScale) Then GoTo Failed
      probe = inputState
      For i = 0 To 3: probe.PreviousStress(i) = stress(i): Next i
      correction = DCModulus(mat, probe, v, 0#, DCQ(stress, v, 0#) >= peak)
      nu = inputState.Poisson: d = correction / ((1# + nu) * (1# - 2# * nu))
      For i = 0 To 2
        For k = 0 To 2: outputState.tangent(i, k) = 0#: Next k
      Next i
      outputState.tangent(0, 0) = d * (1# - nu): outputState.tangent(1, 1) = d * (1# - nu)
      outputState.tangent(0, 1) = d * nu: outputState.tangent(1, 0) = d * nu
      outputState.tangent(2, 2) = correction / (2# * (1# + nu))
      outputState.TangentCorrectionOnly = True
      Exit For
    End If
    For i = 0 To 2
      outputState.tangent(i, j) = (plus(i) - minus(i)) / (2# * stepSize)
      If Not P2IsFinite(outputState.tangent(i, j)) Then GoTo Failed
    Next i
  Next j
  For i = 0 To 2
    For j = 0 To 2: If Not P2IsFinite(outputState.tangent(i, j)) Then GoTo Failed
    Next j
  Next i
  DCPrincipal stress, outputState.PrincipalStress(0), outputState.PrincipalStress(1), outputState.PrincipalStress(2)
  outputState.principalAngle = P1Atan2(2# * stress(2), stress(0) - stress(1)) * 90# / 3.14159265358979
  outputState.YieldFunction = DCF(stress, v, 0#, inputState): outputState.TrialYieldFunction = outputState.YieldFunction
  If peak < outputState.PrincipalStress(0) - outputState.PrincipalStress(2) Then peak = outputState.PrincipalStress(0) - outputState.PrincipalStress(2)
  outputState.converged = True: outputState.AlgorithmicTangentReady = Not outputState.TangentCorrectionOnly: outputState.UsedSubsteps = 1
  FEMGroundPointUpdate = True: Exit Function
Failed:
  errNumber = Err.Number: detail = Err.Description
  If Len(detail) = 0 Then detail = context
  peak = oldPeak
  If errNumber = 18 Then Err.Raise 18
  outputState.converged = False: outputState.failureCode = P2_FAILURE_NOT_CONVERGED
  outputState.failureMessage = "Duncan-Changの降伏前応力更新・接線・局所積分を受理できません。MC強度外へ塑性補正せず停止します。"
  If Len(detail) > 0 Then outputState.failureMessage = outputState.failureMessage & " " & detail
End Function

Public Function FEMGroundEvaluate(ByVal elementId As Long, ByVal gp As Long, ByVal mat As Long, ByRef inputState As P2_MaterialPointInput, ByRef outputState As P2_MaterialPointOutput) As Boolean
  Dim peak As Double
  peak = mCommittedPeak(gp, elementId)
  If Not FEMGroundPointUpdate(mat, inputState, outputState, peak) Then Exit Function
  mTrialPeak(gp, elementId) = peak: FEMGroundEvaluate = True
End Function

Public Sub FEMGroundRestore()
  If FEMGroundActive Then mTrialPeak = mCommittedPeak
End Sub

Public Sub FEMGroundCommit()
  Dim e As Long, g As Long, s(0 To 3) As Double, a As Double, b As Double, c As Double
  If Not FEMGroundActive Then Exit Sub
  For e = 0 To NumberOfElement - 1
    If FEMGroundHasMaterial(Elem(e).MatNo) Then
      For g = 0 To 3
        s(0) = Elem(e).Stmat(0, g): s(1) = Elem(e).Stmat(1, g): s(2) = Elem(e).Stmat(2, g): s(3) = Elem(e).Stmat(16, g)
        DCPrincipal s, a, b, c
        If mTrialPeak(g, e) < a - c Then mTrialPeak(g, e) = a - c
      Next g
    End If
  Next e
  mCommittedPeak = mTrialPeak
End Sub

Public Function FEMGroundWrite(ByVal folder As String, ByVal stageId As Long) As Boolean
  Dim f As Integer, e As Long, g As Long, errNumber As Long
  On Error GoTo Failed
  Err.Clear
  If Not FEMGroundActive Then FEMGroundWrite = True: Exit Function
  f = FreeFile: Open folder & Application.PathSeparator & "ground_history.csv" For Output As #f
  Print #f, "DC_PREF_V1," & CStr(stageId) & "," & CStr(NumberOfElement) & "," & FEMGroundSignature()
  Print #f, "elem,gp,q_peak"
  For e = 0 To NumberOfElement - 1
    For g = 0 To 3
      If Not P2IsFinite(mCommittedPeak(g, e)) Or mCommittedPeak(g, e) < 0# Then GoTo Failed
      Print #f, CStr(e + 1) & "," & CStr(g) & "," & FEMCheckpointNumber(mCommittedPeak(g, e))
    Next g
  Next e
  Close #f: f = 0: FEMGroundWrite = True: Exit Function
Failed:
  errNumber = Err.Number
  On Error Resume Next: If f <> 0 Then Close #f
  On Error GoTo 0
  If errNumber = 18 Then P3UserCancel = True: P3SearchFatal = True: Err.Raise 18
End Function

Public Function FEMGroundRead(ByVal folder As String, ByVal stageId As Long) As Boolean
  Dim f As Integer, e As Long, g As Long, line As String, fields() As String, values() As Double
  Dim stress(0 To 3) As Double, a As Double, b As Double, c As Double, errNumber As Long
  On Error GoTo Failed
  Err.Clear
  If Not FEMGroundActive Then FEMGroundRead = True: Exit Function
  f = FreeFile: Open folder & Application.PathSeparator & "ground_history.csv" For Input As #f
  Line Input #f, line
  If line <> "DC_PREF_V1," & CStr(stageId) & "," & CStr(NumberOfElement) & "," & FEMGroundSignature() Then GoTo Failed
  Line Input #f, line: If line <> "elem,gp,q_peak" Then GoTo Failed
  ReDim values(0 To 3, 0 To NumberOfElement - 1)
  For e = 0 To NumberOfElement - 1
    For g = 0 To 3
      If EOF(f) Then GoTo Failed
      Line Input #f, line: fields = Split(line, ",")
      If UBound(fields) <> 2 Then GoTo Failed
      If fields(0) <> CStr(e + 1) Or fields(1) <> CStr(g) Then GoTo Failed
      If Not FEMCheckpointParseInvariant(fields(2), values(g, e)) Then GoTo Failed
      If Not P2IsFinite(values(g, e)) Or values(g, e) < 0# Then GoTo Failed
      If Not FEMGroundHasMaterial(Elem(e).MatNo) And values(g, e) <> 0# Then GoTo Failed
      If FEMGroundHasMaterial(Elem(e).MatNo) Then
        stress(0) = Elem(e).Stmat(0, g): stress(1) = Elem(e).Stmat(1, g): stress(2) = Elem(e).Stmat(2, g): stress(3) = Elem(e).Stmat(16, g)
        DCPrincipal stress, a, b, c
        If values(g, e) + 0.00000001 * (1# + a - c) < a - c Then GoTo Failed
      End If
    Next g
  Next e
  If Not EOF(f) Then GoTo Failed
  Close #f: f = 0
  mCommittedPeak = values: mTrialPeak = values: FEMGroundRead = True: Exit Function
Failed:
  errNumber = Err.Number
  On Error Resume Next: If f <> 0 Then Close #f
  On Error GoTo 0
  If errNumber = 18 Then P3UserCancel = True: P3SearchFatal = True: Err.Raise 18
End Function
