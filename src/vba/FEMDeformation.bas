Option Explicit

' A measurement reference is an output gauge, never a kinematic/stress reset.
' Store original node IDs so RCM and reopened checkpoints cannot change it.
Private mReference() As Double
Private mReferenceReady As Boolean
Private mReferenceStage As Long
Private mReferenceReadError As String

Public Function FEMReferenceReadFailure() As String
  FEMReferenceReadFailure = mReferenceReadError
End Function

Public Function FEMDeformationMode() As Boolean
  FEMDeformationMode = (P6ReadSetting("DEFORMATION_MODE", 0#) = 1#)
End Function

Public Function FEMDeformationValidatePlan() As Boolean
  Dim i As Long, mode As String, kind As String
  On Error GoTo InvalidPlan
  mode = Trim$(P6ReadTextSetting("DEFORMATION_MODE", "0"))
  If mode <> "0" And mode <> "1" Then Err.Raise vbObjectError + 8250, , "DEFORMATION_MODEは0または1です。"
  If Not FEMDeformationMode() Then FEMDeformationValidatePlan = True: Exit Function
  If UCase$(Trim$(P6ReadTextSetting("FLOW_POLICY", "INCONSISTENT"))) <> "INCONSISTENT" Then _
    Err.Raise vbObjectError + 8250, , "変形解析はFLOW_POLICY=INCONSISTENTで入力c・φ・ψを保持してください。DAVISは強度・流れ則を換算します。"
  If P6ReadSetting("SRM_FIXED_FS", 0#) <> 0# Then Err.Raise vbObjectError + 8250, , "変形解析モードでは固定Fsを指定できません。元強度Fs=1で施工本線を計算します。"
  For i = 1 To P3StageN
    If P3StageOn(i) Then
      kind = P3StageKind(i)
      If kind = "SRM" Then Err.Raise vbObjectError + 8250, , "変形解析モードではSRM工程を無効にしてください。安定照査は別実行で行います。"
      If kind = "RESET_U" Or kind = "RESET_STRESS" Then Err.Raise vbObjectError + 8250, , "変形解析の変位基準にはREFERENCE_Uを使用してください。従来のRESETは応力履歴も消去します。"
    End If
  Next i
  FEMDeformationMaterialReport
  FEMDeformationValidatePlan = True
  Exit Function
InvalidPlan:
  SetAnalysisFailure RESULT_INPUT_ERROR, Err.Description, Err.Number, -1, -1, 0, 0
End Function

Public Sub FEMReferenceClearOutput()
  Dim ws As Worksheet
  On Error Resume Next: Set ws = ThisWorkbook.Worksheets("施工変位"): On Error GoTo 0
  If Not ws Is Nothing Then ws.Unprotect: ws.Cells.ClearContents
End Sub

Public Sub FEMReferenceReset()
  mReferenceReady = False: mReferenceStage = 0: Erase mReference
End Sub

Public Sub FEMReferenceValidateTime(ByVal stageId As Long)
  Dim ws As Worksheet, r As Long, c As Long, text As String
  Dim unit As Double, waterMode As String, loadMode As String, minimum As Double, maximum As Double, saveEvery As Double, series As String
  Set ws = ThisWorkbook.Worksheets("水条件"): r = FSPlanRow(stageId)
  If r > 0 Then
    text = UCase$(Trim$(CStr(ws.Cells(r, 13).Value2)))
    If text <> "" And text <> "INHERIT" Then FSCoupledInputError "REFERENCE_Uは時刻・水圧を保持します。水理モードの指定は施工工程へ移してください。"
    For c = 14 To 19
      text = Trim$(CStr(ws.Cells(r, c).Value2))
      If Len(text) > 0 Then
        If c = 14 Or c = 17 Then FSCoupledInputError "REFERENCE_Uでは水位・排水を変更できません。"
        If FSNumber(ws.Cells(r, c).Value2, "計測基準の時間設定") <> 0# Then FSCoupledInputError "REFERENCE_Uでは時間・反復設定を変更できません。"
      End If
    Next c
  End If
  FSGetOptions stageId, "REFERENCE_U", unit, waterMode, loadMode, minimum, maximum, saveEvery, series
  If waterMode <> "HOLD" Or loadMode <> "INSTANT" Or minimum <> 0# Or maximum <> 0# Or saveEvery <> 0# Or Len(series) > 0 Or Len(FSLoadingSet(stageId)) > 0 Then _
    FSCoupledInputError "REFERENCE_Uの時間詳細は保持・瞬時・刻み0です。時間・載荷・水位の指定は施工工程へ移してください。"
End Sub

Public Sub FEMReferenceCapture(ByVal stageId As Long)
  Dim node As Long, internal As Long
  If Not FEMDeformationMode() Then Err.Raise vbObjectError + 8251, , "REFERENCE_Uは変形解析モード専用です。"
  If P3LastCompletedStage <= 0 Or lastDof < 0 Then Err.Raise vbObjectError + 8251, , "変位基準の前に自重等の初期平衡を完了してください。"
  ReDim mReference(0 To 2 * NumberOfFreeNode - 1)
  For node = 0 To NumberOfFreeNode - 1
    internal = 2 * P6GetInternalFreeNode(node)
    mReference(2 * node) = TDisp(internal)
    mReference(2 * node + 1) = TDisp(internal + 1)
  Next node
  mReferenceStage = stageId: mReferenceReady = True
End Sub

Public Function FEMReferenceStage() As Long
  If mReferenceReady Then FEMReferenceStage = mReferenceStage
End Function

Private Function ReferenceNumber(ByVal value As Double) As String
  ReferenceNumber = Replace$(Format$(value, "0.0000000000000000E+00"), Application.International(xlDecimalSeparator), ".")
End Function

Public Function FEMReferenceWrite(ByVal folder As String) As Boolean
  Dim f As Integer, node As Long, errNumber As Long
  On Error GoTo Failed
  If Not mReferenceReady Then FEMReferenceWrite = True: Exit Function
  f = FreeFile: Open folder & Application.PathSeparator & "displacement_reference.csv" For Output As #f
  Print #f, "node,ux_reference,uy_reference,stage"
  For node = 0 To NumberOfFreeNode - 1
    Print #f, CStr(node + 1) & "," & ReferenceNumber(mReference(2 * node)) & "," & ReferenceNumber(mReference(2 * node + 1)) & "," & CStr(mReferenceStage)
  Next node
  Close #f: f = 0: FEMReferenceWrite = True
  Exit Function
Failed:
  errNumber = Err.Number
  On Error Resume Next: If f <> 0 Then Close #f
  On Error GoTo 0
  If errNumber = 18 Then P3UserCancel = True: P3SearchFatal = True: Err.Raise 18
End Function

Public Function FEMReferenceRead(ByVal folder As String, ByVal prefix As Long) As Boolean
  Dim f As Integer, i As Long, node As Long, stage As Long, expected As Long, count As Long
  Dim path As String, line As String, parts() As String, seen() As Boolean, work() As Double
  Dim x As Double, y As Double, n As Double, s As Double, internal As Long, errNumber As Long
  On Error GoTo Failed
  mReferenceReadError = ""
  For i = 1 To prefix
    If P3StageOn(i) Then
      If P3StageKind(i) = "REFERENCE_U" Then expected = P3StageId(i)
      If P3StageKind(i) = "RESET_U" Or P3StageKind(i) = "RESET_STRESS" Then expected = 0
    End If
  Next i
  path = folder & Application.PathSeparator & "displacement_reference.csv"
  If Dir$(path) = "" Then
    If expected <> 0 Then Exit Function
    Call FEMReferenceReset
    FEMReferenceRead = True: Exit Function
  End If
  If expected = 0 Or NumberOfFreeNode <= 0 Then Exit Function
  ReDim seen(0 To NumberOfFreeNode - 1): ReDim work(0 To 2 * NumberOfFreeNode - 1)
  f = FreeFile: Open path For Input As #f
  If EOF(f) Then GoTo Failed
  Line Input #f, line
  If line <> "node,ux_reference,uy_reference,stage" Then GoTo Failed
  Do While Not EOF(f)
    Line Input #f, line: parts = Split(line, ",")
    If UBound(parts) <> 3 Then GoTo Failed
    For i = 0 To 3
      If Not IsNumeric(Replace$(parts(i), ".", Application.International(xlDecimalSeparator))) Then GoTo Failed
    Next i
    n = CDbl(parts(0)): s = CDbl(parts(3))
    If n <> Fix(n) Or n < 1 Or n > NumberOfFreeNode Or s <> expected Then GoTo Failed
    node = CLng(n) - 1: If seen(node) Then GoTo Failed
    x = CDbl(Replace$(parts(1), ".", Application.International(xlDecimalSeparator)))
    y = CDbl(Replace$(parts(2), ".", Application.International(xlDecimalSeparator)))
    If Not P2IsFinite(x) Or Not P2IsFinite(y) Then GoTo Failed
    seen(node) = True: count = count + 1: work(2 * node) = x: work(2 * node + 1) = y
  Loop
  Close #f: f = 0
  If count <> NumberOfFreeNode Then Exit Function
  ' At the reference-setting checkpoint, both files serialize the SAME TDisp
  ' with the same precision. Later checkpoints legitimately differ from the gauge.
  If prefix > 0 And prefix <= P3StageN Then
    If P3StageOn(prefix) And P3StageKind(prefix) = "REFERENCE_U" And P3StageId(prefix) = expected Then
      For node = 0 To NumberOfFreeNode - 1
        internal = 2 * P6GetInternalFreeNode(node)
        If internal < 0 Or internal + 1 > lastDof Then Exit Function
        If work(2 * node) <> TDisp(internal) Or work(2 * node + 1) <> TDisp(internal + 1) Then
          mReferenceReadError = "変位基準CSVとnode.csvの変位が一致しません。基準工程=" & CStr(expected) & " 節点ID=" & CStr(node + 1)
          Exit Function
        End If
      Next node
    End If
  End If
  mReference = work: mReferenceStage = expected: mReferenceReady = True
  FEMReferenceRead = True: Exit Function
Failed:
  errNumber = Err.Number
  On Error Resume Next: If f <> 0 Then Close #f
  On Error GoTo 0
  If errNumber = 18 Then P3UserCancel = True: P3SearchFatal = True: Err.Raise 18
End Function

Public Sub FEMReferenceOutput(ByVal stageId As Long)
  Dim ws As Worksheet, data() As Variant, node As Long, internal As Long, r As Long, last As Long
  Dim ux As Double, uy As Double, e As Long, j As Long, orig As Long, connected() As Boolean
  On Error Resume Next: Set ws = ThisWorkbook.Worksheets("施工変位"): On Error GoTo 0
  If Not mReferenceReady Then
    If Not ws Is Nothing Then ws.Cells.ClearContents
    Exit Sub
  End If
  If ws Is Nothing Then Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.count)): ws.Name = "施工変位"
  ws.Unprotect
  ws.Range("A1:K1").Value2 = Array("工程ID", "基準工程ID", "節点ID", "X[m]", "Y[m]", "全X変位[m]", "全Y変位[m]", "基準差分X[m]", "基準差分Y[m]", "基準差分変位量[m]", "有効要素に接続(1/0)")
  If UCase$(Trim$(P6ReadTextSetting("OUTPUT_STAGE_MODE", "FINAL"))) = "ALL" Then
    r = ws.Cells(ws.Rows.count, 1).End(xlUp).row + 1
  Else
    last = ws.Cells(ws.Rows.count, 1).End(xlUp).row
    If last > 1 Then ws.Range("A2:K" & CStr(last)).ClearContents
    r = 2
  End If
  ReDim connected(0 To NumberOfFreeNode - 1)
  For e = 0 To NumberOfElement - 1
    If P3IsElementActive(e) Then
      For j = 0 To 7
        orig = P6GetOriginalFreeNode(Elem(e).node(j))
        If orig >= 0 And orig < NumberOfFreeNode Then connected(orig) = True
      Next j
    End If
  Next e
  ReDim data(1 To NumberOfFreeNode, 1 To 11)
  For node = 0 To NumberOfFreeNode - 1
    internal = 2 * P6GetInternalFreeNode(node)
    ux = TDisp(internal) - mReference(2 * node): uy = TDisp(internal + 1) - mReference(2 * node + 1)
    data(node + 1, 1) = stageId: data(node + 1, 2) = mReferenceStage: data(node + 1, 3) = node + 1
    data(node + 1, 4) = XXX(internal): data(node + 1, 5) = XXX(internal + 1)
    data(node + 1, 6) = TDisp(internal): data(node + 1, 7) = TDisp(internal + 1)
    data(node + 1, 8) = ux: data(node + 1, 9) = uy: data(node + 1, 10) = Sqr(ux * ux + uy * uy)
    data(node + 1, 11) = IIf(connected(node), 1, 0)
  Next node
  ws.Cells(r, 1).Resize(NumberOfFreeNode, 11).Value2 = data
  ws.Range("A1:K1").Font.Bold = True: ws.Columns("A:K").AutoFit
End Sub

Public Sub FEMReferenceApplyView(ByRef result As Variant)
  Dim ws As Worksheet, map As Object, r As Long, stage As Long, node As Long, key As String, v As Variant
  If P6ReadSetting("VIEW_DEFORMATION_REFERENCE", 0#) <> 1# Then Exit Sub
  On Error Resume Next: Set ws = ThisWorkbook.Worksheets("施工変位"): On Error GoTo 0
  If ws Is Nothing Then Err.Raise vbObjectError + 8252, , "施工変位がありません。REFERENCE_Uを含む施工解析を実行してください。"
  Set map = CreateObject("Scripting.Dictionary")
  For r = 2 To ws.Cells(ws.Rows.count, 1).End(xlUp).row
    key = CStr(ws.Cells(r, 1).Value2) & ":" & CStr(ws.Cells(r, 3).Value2)
    If map.Exists(key) Then Err.Raise vbObjectError + 8252, , "施工変位の工程・節点IDが重複しています。"
    map.Add key, Array(ws.Cells(r, 6).Value2, ws.Cells(r, 7).Value2, ws.Cells(r, 8).Value2, ws.Cells(r, 9).Value2)
  Next r
  For r = 2 To UBound(result, 1)
    If IsNumeric(result(r, 1)) Then
      stage = CLng(result(r, 1))
    End If
  Next r
  For r = 2 To UBound(result, 1)
    If Val(CStr(result(r, 1))) = stage Then
      key = CStr(result(r, 1)) & ":" & CStr(result(r, 2))
      If Not map.Exists(key) Then Err.Raise vbObjectError + 8252, , "施工変位の対応する工程・節点がありません。"
      v = map(key)
      If Abs(CDbl(v(0)) - CDbl(result(r, 5))) > 0.00000000001 Or Abs(CDbl(v(1)) - CDbl(result(r, 6))) > 0.00000000001 Then Err.Raise vbObjectError + 8252, , "施工変位と全変位の保存状態が一致しません。"
      result(r, 5) = v(2): result(r, 6) = v(3)
    End If
  Next r
End Sub

Public Sub FEMDeformationMaterialReport()
  Dim ws As Worksheet, i As Long, r As Long, note As String
  On Error Resume Next: Set ws = ThisWorkbook.Worksheets("変形物性点検"): On Error GoTo 0
  If ws Is Nothing Then Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.count)): ws.Name = "変形物性点検"
  ws.Unprotect: ws.Cells.ClearContents
  ws.Range("A1:K1").Value2 = Array("材料ID", "種別", "E[kPa]", "ν", "γ[kN/m3]", "c[kPa]", "φ[度]", "ψ[度]", "SRM低減", "点検", "較正状況")
  For i = 0 To NumberOfMaterial - 1
    r = i + 2: note = "定数Eの仮定。試験値・対象ひずみ域を確認"
    If FEMGroundHasMaterial(i) Then note = "Duncan-Chang降伏前・応力依存剛性。Eは基準値。試験較正は未実施"
    If Material(i).kind = "STRUCT_ELASTIC" Then note = "線形弾性構造。ひび割れ・損傷・クリープは対象外"
    If Material(i).kind = "JOINT" Then
      note = "履歴なし接合。降伏後の残留すべりは対象外"
      If FEMReadSetting("JOINT_PLASTIC_HISTORY", 0#) = 1# Then note = "塑性すべり履歴を保持する接合。psi=0・小変位・未較正"
    End If
    If Material(i).kind = "SOIL" And Material(i).fai > 0 And Material(i).fai = Material(i).psai Then note = note & " / ψ=φ：体積膨張の仮定を確認"
    ws.Cells(r, 1).Resize(1, 11).Value2 = Array(i + 1, Material(i).kind, Material(i).young, Material(i).Poisson, Material(i).weight, Material(i).cohesion, Material(i).fai, Material(i).psai, IIf(Material(i).ReduceStrength, 1, 0), note, "未較正：元の材料入力と仮定条件を確認")
  Next i
  ws.Range("A1:K1").Font.Bold = True: ws.Columns("A:I").AutoFit: ws.Columns("J:K").ColumnWidth = 48: ws.Columns("J:K").WrapText = True
End Sub

' Explicit K0 for a horizontal rectangular domain, dry or fitted hydrostatic.
' No slopes, ponding, interfaces, arbitrary seepage or OCR hardening.
Public Function FEMK0Prepare(ByVal parameter As String) As Boolean
  Dim e As Long, g As Long, j As Long, m As Long, i As Long, k As Long
  Dim k0 As Double, xmin As Double, xmax As Double, ymin As Double, ymax As Double, tol As Double
  Dim low() As Double, high() As Double, area() As Double, leftX() As Double, rightX() As Double
  Dim active() As Boolean, prepared() As P2_MaterialPointOutput
  Dim v As Double, yy As Double, volume As Double, stress As Double, depth As Double
  Dim wet As Boolean, head As Double, gammaWater As Double, pressure As Double, satDepth As Double
  Dim pore() As Double
  Dim pointInput As P2_MaterialPointInput, result As P2_MaterialPointOutput
  On Error GoTo InvalidField
  If Not FEMDeformationMode() Then Err.Raise vbObjectError + 8255, , "K0_INITは変形解析モード専用です。"
  If P3LastCompletedStage <> 0 Then Err.Raise vbObjectError + 8255, , "K0_INITは最初の有効工程に指定してください。既存履歴を上書きできません。"
  If FSActive Then Err.Raise vbObjectError + 8255, , "K0_INITは時間連成開始前の初期工程へ指定してください。"
  wet = GWActive
  If Not IsNumeric(parameter) Then Err.Raise vbObjectError + 8255, , "K0_INITのパラメータへK0を明示してください。"
  k0 = CDbl(parameter)
  If Not P2IsFinite(k0) Or k0 < 0# Then Err.Raise vbObjectError + 8255, , "K0は有限の0以上の数です。"
  ReDim low(0 To NumberOfMaterial - 1): ReDim high(0 To NumberOfMaterial - 1)
  ReDim area(0 To NumberOfMaterial - 1): ReDim leftX(0 To NumberOfMaterial - 1): ReDim rightX(0 To NumberOfMaterial - 1)
  ReDim active(0 To NumberOfMaterial - 1): ReDim prepared(0 To 3, 0 To NumberOfElement - 1)
  xmin = 1E+100: ymin = 1E+100: xmax = -1E+100: ymax = -1E+100
  For m = 0 To NumberOfMaterial - 1
    low(m) = 1E+100: high(m) = -1E+100: leftX(m) = 1E+100: rightX(m) = -1E+100
  Next m
  For e = 0 To NumberOfElement - 1
    If P3IsElementActive(e) Then
      m = Elem(e).MatNo
      If Material(m).kind <> "SOIL" Or Elem(e).IsJoint Then Err.Raise vbObjectError + 8255, , "K0_INITの初期有効領域はSOIL連続体のみです。"
      active(m) = True
      For j = 0 To 7
        v = Elem(e).x(j)
        If v < xmin Then xmin = v
        If v > xmax Then xmax = v
        If v < leftX(m) Then leftX(m) = v
        If v > rightX(m) Then rightX(m) = v
        v = Elem(e).y(j)
        If v < ymin Then ymin = v
        If v > ymax Then ymax = v
        If v < low(m) Then low(m) = v
        If v > high(m) Then high(m) = v
      Next j
      For g = 0 To 3: area(m) = area(m) + Elem(e).dj(g) / Material(m).thickness: Next g
    End If
  Next e
  If xmax <= xmin Or ymax <= ymin Then Err.Raise vbObjectError + 8255, , "K0_INITの有効領域がありません。"
  tol = 0.00000001 * Application.Max(1#, xmax - xmin, ymax - ymin)
  ReDim pore(0 To 3, 0 To NumberOfElement - 1)
  If wet Then head = GWK0Level(ymax, tol, gammaWater)
  volume = 0#
  For m = 0 To NumberOfMaterial - 1
    If active(m) Then
      If Abs(leftX(m) - xmin) > tol Or Abs(rightX(m) - xmax) > tol Or Abs(area(m) - (xmax - xmin) * (high(m) - low(m))) > tol * (xmax - xmin) Then _
        Err.Raise vbObjectError + 8255, , "K0_INITは各材料が全幅を覆う水平成層矩形に限定します。斜面はGRAVITYを使用してください。"
      volume = volume + area(m)
      For k = m + 1 To NumberOfMaterial - 1
        If active(k) Then
          If Application.Min(high(m), high(k)) - Application.Max(low(m), low(k)) > tol Then Err.Raise vbObjectError + 8255, , "K0_INITの材料層が鉛直方向で重複しています。"
        End If
      Next k
    End If
  Next m
  If Abs(volume - (xmax - xmin) * (ymax - ymin)) > tol * (xmax - xmin) Then Err.Raise vbObjectError + 8255, , "K0_INITの水平層に空隙があります。"
  For i = 0 To NumberOfFreeNode - 1
    j = 2 * P6GetInternalFreeNode(i)
    If Abs(TDisp(j)) + Abs(TDisp(j + 1)) + Abs(P3BoundaryDisp(j)) + Abs(P3BoundaryDisp(j + 1)) > 0.000000000001 Then Err.Raise vbObjectError + 8255, , "K0_INITの初期変位・指定変位は0としてください。"
    If Abs(XXX(j) - xmin) < tol Or Abs(XXX(j) - xmax) < tol Then
      If NodeCond(j) = 0 Then Err.Raise vbObjectError + 8255, , "K0_INITは側面の水平拘束が必要です。"
    End If
    If Abs(XXX(j + 1) - ymin) < tol And NodeCond(j + 1) = 0 Then Err.Raise vbObjectError + 8255, , "K0_INITは底面の鉛直拘束が必要です。"
  Next i
  For e = 0 To NumberOfElement - 1
    If P3IsElementActive(e) Then
      m = Elem(e).MatNo
      pointInput.young = Material(m).young: pointInput.Poisson = Material(m).Poisson
      pointInput.frictionAngle = Material(m).fai: pointInput.dilationAngle = Material(m).psai: pointInput.cohesion = Material(m).cohesion
      pointInput.tolerance = P2_DEFAULT_TOLERANCE: pointInput.maxIterations = P2_DEFAULT_MAX_ITERATIONS: pointInput.maxSubsteps = 1
      For g = 0 To 3
        yy = 0#: stress = 0#
        For j = 0 To 7: yy = yy + FEMGaussShapeValue(e, g, j) * Elem(e).y(j): Next j
        For k = 0 To NumberOfMaterial - 1
          If active(k) Then
            depth = high(k) - Application.Max(yy, low(k))
            If depth > 0# Then
              stress = stress + Material(k).weight * depth
              If wet Then
                satDepth = Application.Min(head, high(k)) - Application.Max(yy, low(k))
                If satDepth > 0# Then stress = stress + (FEMWeightSaturated(k) - Material(k).weight) * satDepth
              End If
            End If
          End If
        Next k
        pressure = 0#
        If wet Then pressure = FSBiotAlpha(e) * gammaWater * Application.Max(head - yy, 0#)
        pore(g, e) = pressure
        stress = stress - pressure
        If stress < -0.00000001 Then Err.Raise vbObjectError + 8255, , "K0_INITの有効鉛直応力が負です。全重量と水圧を確認してください。"
        pointInput.PreviousStress(0) = k0 * stress: pointInput.PreviousStress(1) = stress
        pointInput.PreviousStress(2) = 0#: pointInput.PreviousStress(3) = k0 * stress
        If Not P2MaterialPointUpdate(pointInput, result) Then Err.Raise vbObjectError + 8255, , "K0初期応力の材料点評価が失敗しました。"
        If result.PlasticOccurred Then Err.Raise vbObjectError + 8255, , "指定K0初期応力が降伏条件の外です。初期応力を塑性修正せず停止します。"
        prepared(g, e) = result
      Next g
    End If
  Next e
  ' All geometry, support and effective material-point checks precede mutation.
  ' Seed old AND current pressure before zero-strain constitutive evaluation.
  If wet Then GWUseFinalPressure
  For e = 0 To NumberOfElement - 1
    If P3IsElementActive(e) Then
      For g = 0 To 3
        For j = 0 To 16: Elem(e).Stmat(j, g) = 0#: Elem(e).mStmat(j, g) = 0#: Next j
        Elem(e).Stmat(0, g) = prepared(g, e).Stress(0) + pore(g, e): Elem(e).Stmat(1, g) = prepared(g, e).Stress(1) + pore(g, e)
        Elem(e).Stmat(2, g) = prepared(g, e).Stress(2): Elem(e).Stmat(16, g) = prepared(g, e).Stress(3) + pore(g, e)
        Elem(e).Stmat(3, g) = prepared(g, e).PrincipalStress(0): Elem(e).Stmat(4, g) = prepared(g, e).PrincipalStress(2)
        Elem(e).Stmat(5, g) = (prepared(g, e).PrincipalStress(0) - prepared(g, e).PrincipalStress(2)) / 2#
        Elem(e).Stmat(6, g) = prepared(g, e).principalAngle
        Elem(e).Stmat(7, g) = P2VonMises3D(prepared(g, e).Stress(0), prepared(g, e).Stress(1), prepared(g, e).Stress(3), prepared(g, e).Stress(2))
        Elem(e).Stmat(8, g) = prepared(g, e).PrincipalStress(0)
        Elem(e).Stmat(9, g) = prepared(g, e).YieldFunction
        Elem(e).P2YieldFunction(g) = prepared(g, e).YieldFunction
        Elem(e).P2Yielded(g) = prepared(g, e).yielded
        For j = 0 To 2: Elem(e).P2PrincipalStress(j, g) = prepared(g, e).PrincipalStress(j): Next j
        For j = 0 To 16: Elem(e).mStmat(j, g) = Elem(e).Stmat(j, g): Next j
      Next g
      Elem(e).TangentDirty = True
    End If
  Next e
  P6InvalidateTangentGeneration
  FEMK0Prepare = True: Exit Function
InvalidField:
  SetAnalysisFailure RESULT_INPUT_ERROR, Err.Description, Err.Number, -1, -1, 0, 0
End Function
