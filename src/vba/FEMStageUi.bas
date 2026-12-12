Option Explicit

' Presentation only. All editable cells write through to the original input tables.
Public Const FEM24_STAMP As String = "20261212_GUI_01"
Public FEM24Error As String
Private mBusy As Boolean
Private mSnapshots As Object
Private mRendered As Object

Public Function FEM24CaptureCells(ByVal area As range) As Variant
  Dim saved(0 To 1) As Variant, formulas As Collection, found As range, c As range
  Set formulas = New Collection
  saved(0) = area.value2
  On Error Resume Next
  Set found = area.SpecialCells(xlCellTypeFormulas)
  Err.Clear
  On Error GoTo 0
  If Not found Is Nothing Then
    For Each c In found.cells
      If Not Intersect(c, area) Is Nothing Then formulas.Add Array(c.row - area.row + 1, c.column - area.column + 1, c.formula)
    Next c
  End If
  Set saved(1) = formulas
  FEM24CaptureCells = saved
End Function

Public Sub FEM24RestoreCells(ByVal area As range, ByVal saved As Variant)
  Dim formulas As Collection, item As Variant
  area.value2 = saved(0)
  Set formulas = saved(1)
  For Each item In formulas
    area.cells(CLng(item(0)), CLng(item(1))).formula = item(2)
  Next item
End Sub

Private Sub CacheReset(ByVal page As String)
  Dim records As Collection
  If mRendered Is Nothing Then Set mRendered = CreateObject("Scripting.Dictionary")
  mRendered(page) = False
  If mSnapshots Is Nothing Then Set mSnapshots = CreateObject("Scripting.Dictionary")
  If mSnapshots.Exists(page) Then mSnapshots.Remove page
  Set records = New Collection
  mSnapshots.Add page, records
End Sub

Private Sub CacheBlock(ByVal page As String, ByVal source As String, ByVal address As String)
  Dim records As Collection
  Set records = mSnapshots(page)
  records.Add Array(source, address, ThisWorkbook.Worksheets(source).range(address).value2)
End Sub

Private Function CacheState(ByVal kind As String) As String
  CacheState = ThisWorkbook.names("_FEMViewerResultsDirty").RefersTo
  If kind = "HOME" Then CacheState = CacheState & "|" & CStr(ThisWorkbook.Worksheets("節点データ").cells(rows.count, 1).End(xlUp).row) & "|" & CStr(ThisWorkbook.Worksheets("要素データ").cells(rows.count, 1).End(xlUp).row)
End Function

Private Sub CacheMeta(ByVal page As String, ByVal kind As String)
  Dim records As Collection
  Set records = mSnapshots(page)
  records.Add Array("#", kind, CacheState(kind))
End Sub

Private Function SameValues(ByVal a As Variant, ByVal b As Variant) As Boolean
  Dim r As Long, c As Long
  If IsArray(a) <> IsArray(b) Then Exit Function
  If Not IsArray(a) Then
    If VarType(a) <> VarType(b) Then Exit Function
    SameValues = (CStr(a) = CStr(b))
    Exit Function
  End If
  If UBound(a, 1) <> UBound(b, 1) Or UBound(a, 2) <> UBound(b, 2) Then Exit Function
  For r = 1 To UBound(a, 1)
    For c = 1 To UBound(a, 2)
      If VarType(a(r, c)) <> VarType(b(r, c)) Then Exit Function
      If IsError(a(r, c)) Then
        If CStr(a(r, c)) <> CStr(b(r, c)) Then Exit Function
      ElseIf a(r, c) <> b(r, c) Then
        Exit Function
      End If
    Next c
  Next r
  SameValues = True
End Function

Public Function FEM24PageCurrent(ByVal page As String) As Boolean
  Dim records As Collection, item As Variant, current As Variant
  On Error GoTo Stale
  If mSnapshots Is Nothing Then Exit Function
  If Not mSnapshots.Exists(page) Then Exit Function
  Set records = mSnapshots(page)
  If records.count = 0 Then Exit Function
  For Each item In records
    If CStr(item(0)) = "#" Then
      current = CacheState(CStr(item(1)))
    Else
      current = ThisWorkbook.Worksheets(CStr(item(0))).range(CStr(item(1))).value2
    End If
    If Not SameValues(item(2), current) Then Exit Function
  Next item
  FEM24PageCurrent = True
Stale:
End Function

Private Sub CacheRenew(ByVal page As String)
  Dim old As Collection, item As Variant
  If mSnapshots Is Nothing Then Exit Sub
  If Not mSnapshots.Exists(page) Then Exit Sub
  Set old = mSnapshots(page)
  CacheReset page
  For Each item In old
    If CStr(item(0)) = "#" Then
      CacheMeta page, CStr(item(1))
    Else
      CacheBlock page, CStr(item(0)), CStr(item(1))
    End If
  Next item
End Sub

Private Function PageNames() As Variant
  PageNames = Array("ホーム", "モデル", "材料・接合", "境界・水条件", "施工工程", "解析・保存", "結果")
End Function

Public Function FEM24Installed() As Boolean
  Dim ws As Worksheet
  On Error Resume Next
  Set ws = ThisWorkbook.Worksheets("ホーム")
  FEM24Installed = Not ws Is Nothing
End Function

Public Function FEM24IsPage(ByVal page As String) As Boolean
  Dim p As Variant
  For Each p In PageNames()
    If CStr(p) = page Then FEM24IsPage = True: Exit Function
  Next p
End Function

Private Function Sections(ByVal page As String) As String
  Select Case page
    Case "ホーム": Sections = "作業の流れ"
    Case "モデル": Sections = "形状の座標,形状の領域,メッシュ生成・支持条件"
    Case "材料・接合": Sections = "材料特性,接合条件,材料の水理特性,圧密材料特性"
    Case "境界・水条件": Sections = "水条件の基本,水位線,水理境界,載荷条件,壁面支持,節点の支持・変位"
    Case "施工工程": Sections = "工程の編集,時間・連成設定,時間の詳細設定,排水条件セット,水位の時系列"
    Case "解析・保存": Sections = "解析・SRM,保存・再開,高速化,詳細設定"
    Case "結果": Sections = "図と概要,表示設定,工程別数値,時間履歴,水量収支,時刻別の図,節点結果,施工変位,要素結果,水圧結果,接合結果,診断"
  End Select
End Function

Private Sub Button(ByVal ws As Worksheet, ByVal id As String, ByVal label As String, ByVal action As String, ByVal x As Double, ByVal y As Double, ByVal w As Double)
  Dim s As shape
  Dim bg As Long, fg As Long
  bg = RGB(224, 236, 244): fg = RGB(23, 53, 78)
  If left$(id, 3) = "Nav" Then
    bg = RGB(38, 64, 86): fg = vbWhite
    If action = PageAction(ws.name) Then bg = RGB(0, 116, 110)
  ElseIf id = "Generate" Or id = "Edit2" Then
    bg = RGB(255, 232, 209): fg = RGB(135, 58, 9)
  ElseIf id = "Run" Or id = "Plot" Or id = "WaterPreview" Or id = "NextStep" Then
    bg = RGB(0, 112, 106): fg = vbWhite
  ElseIf id = "Preview" Or left$(id, 4) = "Jump" Then
    bg = RGB(31, 87, 136): fg = vbWhite
  End If
  Set s = ws.Shapes.AddShape(msoShapeRectangle, x, y, w, 24)
  s.name = "UI24_" & id: s.OnAction = "'" & Replace(ThisWorkbook.name, "'", "''") & "'!" & action
  s.fill.ForeColor.RGB = bg: s.line.Visible = msoFalse: s.Shadow.Visible = msoFalse
  With s.TextFrame2
    .MarginLeft = 1: .MarginRight = 1: .MarginTop = 0: .MarginBottom = 0
    .TextRange.text = label
    .TextRange.Font.name = "Meiryo UI": .TextRange.Font.NameFarEast = "Meiryo UI"
    .TextRange.Font.size = 10: .TextRange.Font.Bold = msoTrue
    .TextRange.Font.fill.ForeColor.RGB = fg
    .VerticalAnchor = msoAnchorMiddle
    .TextRange.ParagraphFormat.Alignment = msoAlignCenter
  End With
  s.Placement = xlFreeFloating
End Sub

Private Function PageAction(ByVal page As String) As String
  Select Case page
    Case "ホーム": PageAction = "FEM24Home"
    Case "モデル": PageAction = "FEM24Model"
    Case "材料・接合": PageAction = "FEM24Materials"
    Case "境界・水条件": PageAction = "FEM24Water"
    Case "施工工程": PageAction = "FEM24Stages"
    Case "解析・保存": PageAction = "FEM24Analysis"
    Case "結果": PageAction = "FEM24Results"
  End Select
End Function

' Each home shortcut opens a specific section, without editing data or running analysis.
Private Function Shortcuts() As Variant
  Shortcuts = Array( _
    Array("モデル", "形状の座標", "メッシュ生成・支持条件", "輪郭と領域を指定し、格子間隔と外周拘束を確認します。"), _
    Array("材料・接合", "材料特性", "接合条件", "材料番号ごとに剛性・強度と強度低減の対象を指定します。"), _
    Array("境界・水条件", "水条件の基本", "載荷条件", "水位・荷重を設定し、生成済み節点の拘束を確認します。"), _
    Array("施工工程", "工程の編集", "時間・連成設定", "上から順に実行します。最後の有効行がSRMならFsを探索します。"), _
    Array("解析・保存", "解析・SRM", "保存・再開", "メッシュを確認してから、解析を開始します。"), _
    Array("結果", "工程別数値", "表示設定", "各工程の成否を確認し、変位・応力図の表示量を選びます。"))
End Function

Public Sub FEM24Shortcut()
  Dim key As String
  If VarType(Application.Caller) <> vbString Then Exit Sub
  key = CStr(Application.Caller)
  OpenShortcut key
End Sub

Private Sub OpenShortcut(ByVal key As String)
  Dim target As Variant
  If Not key Like "UI24_Jump[0-5][12]" Then Exit Sub
  target = Shortcuts()(CLng(mid$(key, 10, 1)))
  GoPage CStr(target(0)), CStr(target(CLng(right$(key, 1))))
End Sub

Private Sub StepSection(ByVal delta As Long)
  Dim ws As Worksheet, items As Variant, i As Long, n As Long
  If AnalysisRunning Then Exit Sub
  Set ws = ThisWorkbook.ActiveSheet
  If Not FEM24IsPage(ws.name) Or ws.name = "ホーム" Then Exit Sub
  items = Split(Sections(ws.name), ","): n = UBound(items) + 1
  For i = 0 To n - 1
    If items(i) = CStr(ws.range("C4").value2) Then
      GoPage ws.name, CStr(items((i + delta + n) Mod n))
      Exit Sub
    End If
  Next i
End Sub

Public Sub FEM24Previous(): StepSection -1: End Sub
Public Sub FEM24Next(): StepSection 1: End Sub

Private Sub HomeLayout(ByVal ws As Worksheet)
  Dim i As Long, r As Long, item As Variant, area As range
  ws.range("A3:D4").Merge: ws.range("E3:H4").Merge: ws.range("I3:M4").Merge
  With ws.range("A3:M4")
    .Font.size = 13: .Font.Bold = True: .HorizontalAlignment = xlCenter
    .Interior.Color = RGB(225, 240, 246)
  End With
  ws.range("E3:H4").Interior.Color = RGB(214, 232, 241)
  ws.range("A5").value2 = "保存済みのメッシュを使うときは「解析前メッシュを確認」へ。形状から作成すると節点・要素が更新されます。" & vbLf & _
    "解析条件を変更したらメッシュを再確認してください。元の入力を残すには、先にブックを複製します。"
  ws.range("A7:C7").Merge: ws.range("D7:J7").Merge: ws.range("K7:M7").Merge
  ws.range("A7").value2 = "基本の入力・確認": ws.range("D7").value2 = "作業の流れ": ws.range("K7").value2 = "関連項目を開く"
  ws.rows("8:19").RowHeight = 19
  For Each item In Shortcuts()
    r = 8 + i * 2
    Set area = ws.cells(r, 1).Resize(2, 13)
    If i Mod 2 = 0 Then area.Interior.Color = RGB(241, 246, 249) Else area.Interior.Color = vbWhite
    Set area = ws.cells(r, 4).Resize(2, 7)
    area.Merge: area.WrapText = True: area.IndentLevel = 1
    area.cells(1, 1).value2 = item(3)
    Set area = ws.cells(r, 1).Resize(2, 3)
    Button ws, "Jump" & i & "1", CStr(i + 2) & "  " & item(0) & "  /  " & item(1), "FEM24Shortcut", area.left + 4, area.Top + 7, area.width - 8
    Set area = ws.cells(r, 11).Resize(2, 3)
    Button ws, "Jump" & i & "2", CStr(item(2)), "FEM24Shortcut", area.left + 4, area.Top + 7, area.width - 8
    i = i + 1
  Next item
  Button ws, "Preview", "解析前メッシュを確認", "FEM24Preview", 4, ws.rows(20).Top + 6, 195
  Button ws, "Detail", "元の入力表・説明を開く", "FEM24Detail", 209, ws.rows(20).Top + 6, 195
End Sub

Private Sub HomeStatus(ByVal ws As Worksheet)
  Dim n As Long, m As Long
  n = ThisWorkbook.Worksheets("節点データ").cells(ws.rows.count, 1).End(xlUp).row - 1
  m = ThisWorkbook.Worksheets("要素データ").cells(ws.rows.count, 1).End(xlUp).row - 1
  ws.range("A3").value2 = "節点    " & Format$(n, "#,##0")
  ws.range("E3").value2 = "要素    " & Format$(m, "#,##0")
  ws.range("I3").value2 = ResultState()
  With ws.range("I3:M4")
    If ThisWorkbook.names("_FEMViewerResultsDirty").RefersTo = "=TRUE" Then
      .Interior.Color = RGB(255, 237, 211): .Font.Color = RGB(133, 62, 7)
    Else
      .Interior.Color = RGB(213, 242, 232): .Font.Color = RGB(0, 92, 81)
    End If
  End With
End Sub

Public Sub FEM24Install()
  Dim p As Variant, ws As Worksheet, oldEvents As Boolean, oldScreen As Boolean
  If AnalysisRunning Then Exit Sub
  oldEvents = Application.EnableEvents: oldScreen = Application.ScreenUpdating
  On Error GoTo Failed
  Application.EnableEvents = False: Application.ScreenUpdating = False: mBusy = True
  With ThisWorkbook.Worksheets("解析設定")
    .Unprotect
    .range("E9").value2 = "TOTAL：入力γによる自重。水圧・外水圧は水条件で別途計算。水中重量へ自動変換しません。"
    .Protect UserInterfaceOnly:=True, DrawingObjects:=False
  End With
  For Each p In PageNames()
    Set ws = Nothing
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(CStr(p))
    On Error GoTo Failed
    If ws Is Nothing Then Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.count)): ws.name = CStr(p)
    Frame ws
    If ws.name <> "ホーム" Then ws.range("C4").value2 = Split(Sections(ws.name), ",")(0)
    Render ws
  Next p
  FEM24ApplyTabs
  mBusy = False: Application.EnableEvents = oldEvents: Application.ScreenUpdating = oldScreen
  Exit Sub
Failed:
  FEM24Error = "画面の準備: " & Err.description
  mBusy = False: Application.EnableEvents = oldEvents: Application.ScreenUpdating = oldScreen
  Err.Raise vbObjectError + 2440, "FEM24Install", FEM24Error
End Sub

Private Sub Frame(ByVal ws As Worksheet)
  Dim i As Long, p As Variant, actions As Variant, stepWidth As Double
  ws.Unprotect
  On Error Resume Next: ws.Shapes("UI24_TimeLoad").Delete: On Error GoTo 0
  For i = ws.Shapes.count To 1 Step -1
    If left$(ws.Shapes(i).name, 5) = "UI24_" Then ws.Shapes(i).Delete
  Next i
  ws.range("A1:M6").UnMerge
  ws.range("A1:M6").Clear
  ws.range("A1:M6").Font.name = "Meiryo UI": ws.range("A1:M6").Font.size = 10
  ws.columns("A:M").ColumnWidth = 12
  ws.columns("N:O").Hidden = True
  ws.rows(1).RowHeight = 30: ws.rows(2).RowHeight = 29: ws.rows(3).RowHeight = 29
  ws.rows(4).RowHeight = 25: ws.rows("5:6").RowHeight = 22
  With ws.range("A1:M6")
    .locked = True: .VerticalAlignment = xlCenter
    .Font.Color = RGB(25, 53, 77): .Interior.Color = RGB(241, 246, 249)
  End With
  ws.range("A1:H1").Merge: ws.range("I1:M1").Merge
  ws.range("A1").value2 = "  2D Soil FEM     /     " & ws.name
  ws.range("A1:M2").Interior.Color = RGB(17, 39, 59): ws.range("A1").Font.Color = vbWhite
  ws.range("A1").Font.size = 16: ws.range("A1").Font.Bold = True
  With ws.range("I1:M1")
    .HorizontalAlignment = xlRight: .Font.Color = RGB(218, 233, 245): .IndentLevel = 1
    If ws.name = "ホーム" Then
      .cells(1, 1).value2 = "左右のボタンから目的の表を開けます"
    Else
      .cells(1, 1).value2 = "淡い青は入力欄　 /　 グレーは参照欄"
    End If
  End With
  stepWidth = ws.range("A1:M1").width / 7
  For Each p In PageNames()
    Button ws, "Nav" & i, CStr(i + 1) & "   " & CStr(p), PageAction(CStr(p)), 2 + i * stepWidth, ws.rows(2).Top + 2, stepWidth - 4
    i = i + 1
  Next p
  ws.range("A5:M6").Merge: ws.range("A5").WrapText = True: ws.range("A5").IndentLevel = 1
  If ws.name = "ホーム" Then Exit Sub
  ws.range("A4:B4").Merge: ws.range("A4").value2 = "表示する項目 →"
  ws.range("C4:F4").Merge: ws.range("C4:F4").Interior.Color = RGB(219, 234, 251)
  ws.range("C4:F4").locked = False
  With ws.range("C4").Validation
    .Delete: .Add xlValidateList, xlValidAlertStop, xlBetween, Sections(ws.name)
    .InCellDropdown = True: .ShowError = True
  End With
  ws.range("A4:B4").HorizontalAlignment = xlCenter
  ws.range("C4:F4").Font.Bold = True: ws.range("C4:F4").IndentLevel = 1
  Button ws, "Previous", "＜  前の項目", "FEM24Previous", ws.range("G4").left + 12, ws.rows(4).Top + 1, 115
  Button ws, "Next", "次の項目  ＞", "FEM24Next", ws.range("I4").left + 2, ws.rows(4).Top + 1, 115
  If ws.name = "結果" Then
    ws.range("K4").value2 = "参照ページ"
    ws.range("L4").value2 = 1: ws.range("L4").locked = False
    ws.range("L4").Interior.Color = RGB(219, 234, 251)
    With ws.range("L4").Validation
      .Delete: .Add xlValidateWholeNumber, xlValidAlertStop, xlBetween, "1", "5000"
      .ShowError = True: .ErrorMessage = "1～5000の整数でページを指定してください。"
    End With
  End If
  Select Case ws.name
    Case "モデル"
      Button ws, "Generate", "形状からメッシュ作成", "FEM24Generate", 5, ws.rows(3).Top + 2, 175
      Button ws, "Preview", "解析前メッシュを確認", "FEM24Preview", 187, ws.rows(3).Top + 2, 175
      Button ws, "Raw", "詳細データを開く", "FEM24Detail", 370, ws.rows(3).Top + 2, 150
    Case "境界・水条件"
      Button ws, "WaterPreview", "水圧を確認（指定・定常）", "FEM24WaterPreview", 5, ws.rows(3).Top + 2, 195
      Button ws, "Preview", "解析前メッシュを確認", "FEM24Preview", 207, ws.rows(3).Top + 2, 175
      Button ws, "Detail", "元の入力表を開く", "FEM24Detail", 390, ws.rows(3).Top + 2, 150
    Case "施工工程"
      actions = Array("FEM24StageAdd", "FEM24StageCopy", "FEM24StageDelete", "FEM24StageUp", "FEM24StageDown", "FEM24StageUndo")
      p = Array("追加", "複製", "削除", "上へ", "下へ", "元に戻す")
      For i = 0 To 5
        Button ws, "Edit" & CStr(i), CStr(p(i)), CStr(actions(i)), 5 + i * 100, ws.rows(3).Top + 2, 94
      Next i
      Button ws, "Detail", "元の工程表", "FEM24Detail", 613, ws.rows(3).Top + 2, 120
    Case "解析・保存"
      Button ws, "Preview", "解析前メッシュを確認", "FEM24Preview", 5, ws.rows(3).Top + 2, 175
      Button ws, "Run", "確認したメッシュで解析", "FEM24Run", 187, ws.rows(3).Top + 2, 185
      Button ws, "Save", "ブックを保存", "FEM24Save", 380, ws.rows(3).Top + 2, 125
    Case "結果"
      Button ws, "Plot", "最終保存状態の変形・応力図", "FEM24Plot", 5, ws.rows(3).Top + 2, 215
      Button ws, "Water", "水位・水頭図（詳細）", "FEM24WaterFigure", 227, ws.rows(3).Top + 2, 170
      Button ws, "Preview", "解析前メッシュを確認", "FEM24Preview", 405, ws.rows(3).Top + 2, 175
      Button ws, "Detail", "元の結果表を開く", "FEM24Detail", 588, ws.rows(3).Top + 2, 150
      Button ws, "NextStep", "6  解析・保存へ", "FEM24Analysis", 746, ws.rows(3).Top + 2, 125
    Case Else
      Button ws, "Detail", "元の入力表・説明を開く", "FEM24Detail", 5, ws.rows(3).Top + 2, 190
  End Select
End Sub

Public Sub FEM24ApplyTabs()
  Dim p As Variant, ws As Worksheet, prev As Worksheet, e As Boolean, screen As Boolean, errorNo As Long, errorText As String
  If Not FEM24Installed() Then Exit Sub
  e = Application.EnableEvents: screen = Application.ScreenUpdating
  On Error GoTo Failed
  Application.EnableEvents = False: Application.ScreenUpdating = False
  For Each p In PageNames()
    Set ws = ThisWorkbook.Worksheets(CStr(p))
    If ws.Visible <> xlSheetVisible Then ws.Visible = xlSheetVisible
    If prev Is Nothing Then
      If ws.Index <> 1 Then ws.Move before:=ThisWorkbook.Worksheets(1)
    Else
      If ws.Index <> prev.Index + 1 Then ws.Move After:=prev
    End If
    Set prev = ws
  Next p
  If Not FEM24IsPage(ThisWorkbook.ActiveSheet.name) Then ThisWorkbook.Worksheets("ホーム").Activate
  For Each ws In ThisWorkbook.Worksheets
    If Not FEM24IsPage(ws.name) And ws.Visible = xlSheetVisible Then
      If ws.name = "設定" Or ws.name = "表示量一覧" Or ws.name = "メッシュ引継" Or ws.name = "再メッシュ候補" Then
        ws.Visible = xlSheetVeryHidden
      Else
        ws.Visible = xlSheetHidden
      End If
    End If
  Next ws
  Application.EnableEvents = e: Application.ScreenUpdating = screen
  Exit Sub
Failed:
  errorNo = Err.number: errorText = Err.description
  Application.EnableEvents = e: Application.ScreenUpdating = screen
  Err.Raise errorNo, "FEM24ApplyTabs", errorText
End Sub

' Copy list and constant numeric rules without overwriting the user's clipboard.
' Row-dependent custom rules remain enforced by the existing analysis preflight.
Private Sub CloneValidation(ByVal src As range, ByVal dest As range)
  Dim t As Long, op As Long, f1 As String, f2 As String
  On Error Resume Next
  t = src.Validation.Type: f1 = src.Validation.Formula1
  op = src.Validation.Operator: f2 = src.Validation.Formula2
  On Error GoTo 0
  If t = xlValidateList Then
    If InStr(f1, "!") > 0 Or InStr(f1, "$") > 0 Or InStr(f1, "(") > 0 Then Exit Sub
  ElseIf t >= xlValidateWholeNumber And t <= xlValidateTextLength And t <> xlValidateList Then
    If Not IsNumeric(f1) Then Exit Sub
    If Len(f2) > 0 Then
      If Not IsNumeric(f2) Then Exit Sub
    End If
  Else
    Exit Sub
  End If
  With dest.Validation
    .Delete
    If t = xlValidateList Then
      .Add Type:=t, AlertStyle:=xlValidAlertStop, Formula1:=f1
    Else
      .Add Type:=t, AlertStyle:=xlValidAlertStop, Operator:=op, Formula1:=f1, Formula2:=f2
    End If
    .IgnoreBlank = src.Validation.IgnoreBlank
    .ShowInput = src.Validation.ShowInput: .ShowError = src.Validation.ShowError
    .InputTitle = src.Validation.InputTitle: .InputMessage = src.Validation.InputMessage
    .ErrorTitle = src.Validation.ErrorTitle: .ErrorMessage = src.Validation.ErrorMessage
    If t = xlValidateList Then .InCellDropdown = True
  End With
End Sub

Private Sub Table(ByVal ws As Worksheet, ByVal source As String, ByVal address As String, ByVal headerRow As Long, ByVal note As String, Optional ByVal editable As Boolean = True)
  Dim src As Worksheet, a As range, dest As range, col As Long, r As Long
  Set src = ThisWorkbook.Worksheets(source): Set a = src.range(address)
  Set dest = ws.cells(8, 1).Resize(a.rows.count, a.columns.count)
  ws.cells(7, 1).Resize(1, a.columns.count).value2 = src.cells(headerRow, a.column).Resize(1, a.columns.count).value2
  dest.value2 = a.value2
  If editable Then
    dest.locked = False: dest.Interior.Color = RGB(235, 245, 255): dest.Font.Color = RGB(0, 66, 130)
    For col = 1 To a.columns.count
      If source = "水条件" And address = "A3:B6" Then
        For r = 1 To a.rows.count
          CloneValidation a.cells(r, col), dest.cells(r, col)
        Next r
      Else
        CloneValidation a.cells(1, col), dest.columns(col)
      End If
    Next col
    ws.range("N1").value2 = source: ws.range("N2").value2 = address
    ws.range("N3").value2 = dest.address
  End If
  If Not editable Then
    dest.Interior.Color = RGB(238, 243, 247)
  End If
  ws.range("A5").value2 = note
  CacheBlock ws.name, source, src.cells(headerRow, a.column).Resize(1, a.columns.count).address
  CacheBlock ws.name, source, address
End Sub

Private Sub Settings(ByVal ws As Worksheet, ByVal source As String, Optional ByVal mode As String = "")
  Dim src As Worksheet, r As Long, d As Long, key As String, include As Boolean
  Set src = ThisWorkbook.Worksheets(source): d = 8
  ws.range("A7:C7").Merge: ws.range("A7").value2 = "項目"
  ws.range("D7:E7").Merge: ws.range("D7").value2 = "現在の設定値（入力）"
  ws.range("F7:M7").Merge: ws.range("F7").value2 = "意味・注意"
  For r = 1 To src.cells(src.rows.count, 6).End(xlUp).row
    key = CStr(src.cells(r, 6).value2): include = (Len(key) > 0)
    If mode = "VIEW" Then include = (left$(key, 5) = "VIEW_")
    If mode = "SAVE" Then include = (Len(key) > 0 And left$(key, 5) <> "VIEW_")
    If mode = "MESH" Then include = (left$(key, 8) = "MESH_BC_" Or key = "MESH_MATERIAL" Or key = "MESH_GEN_COMPARE" Or key = "MESH_T6_FALLBACK" Or left$(key, 8) = "MESH_T6_" Or left$(key, 8) = "MESH_Q8_" Or left$(key, 19) = "MESH_QUALITY_REFINE")
    If include Then
      ws.range(ws.cells(d, 1), ws.cells(d, 3)).Merge: ws.cells(d, 1).value2 = src.cells(r, 2).value2
      ws.range(ws.cells(d, 4), ws.cells(d, 5)).Merge: ws.cells(d, 4).value2 = src.cells(r, 3).value2
      ws.range(ws.cells(d, 4), ws.cells(d, 5)).WrapText = True
      ws.range(ws.cells(d, 6), ws.cells(d, 13)).Merge: ws.cells(d, 6).value2 = src.cells(r, 5).value2
      ws.cells(d, 1).WrapText = True: ws.cells(d, 6).IndentLevel = 1: ws.cells(d, 4).HorizontalAlignment = xlCenter
      ws.cells(d, 1).Resize(1, 3).Interior.Color = RGB(230, 237, 242)
      ws.cells(d, 6).WrapText = True: ws.rows(d).RowHeight = 38
      ws.cells(d, 14).value2 = source: ws.cells(d, 15).value2 = r
      If left$(key, 14) <> "MESH_GEN_LAST_" Then
        ws.range(ws.cells(d, 4), ws.cells(d, 5)).locked = False
        ws.range(ws.cells(d, 4), ws.cells(d, 5)).Interior.Color = RGB(235, 245, 255)
        CloneValidation src.cells(r, 3), ws.cells(d, 4).MergeArea
      End If
      d = d + 1
    End If
  Next r
  Select Case mode
    Case "VIEW": ws.range("A5").value2 = "表示量と変位倍率を選び、上の「最終保存状態の変形・応力図」で描画します。"
    Case "SAVE": ws.range("A5").value2 = "出力先と保存する工程を指定します。新しく解析するときは再開元の指定を空欄にします。"
    Case Else
      ws.range("A5").value2 = "淡い青の欄で設定を変更できます。解析前に「解析前メッシュを確認」で拘束と形状を確認し、この画面に戻って「確認したメッシュで解析」を押します。"
  End Select
  CacheBlock ws.name, source, "B1:J" & CStr(Application.Max(200, r))
End Sub

Private Sub Render(ByVal ws As Worksheet)
  Dim section As String, src As Worksheet, a As range, row0 As Long, name As String, i As Long
  ws.Unprotect
  On Error Resume Next: ws.Shapes("UI24_TimeLoad").Delete: On Error GoTo 0
  CacheReset ws.name
  ws.columns("A:M").ColumnWidth = 12
  For i = ws.CheckBoxes.count To 1 Step -1
    ws.CheckBoxes(i).Delete
  Next i
  If ws.name = "結果" And CStr(ws.range("C4").value2) <> "図と概要" Then
    On Error Resume Next
    ws.Shapes("UI24Plot").Delete
    On Error GoTo 0
  End If
  ws.range("A7:O2007").UnMerge: ws.range("A7:O2007").Clear
  ws.range("A7:O2007").Validation.Delete
  ws.range("N1:N3").ClearContents
  ws.range("A7:M2007").locked = True
  ws.rows("7:2007").RowHeight = 21
  With ws.range("A7:M2007")
    .Font.name = "Meiryo UI": .Font.size = 10: .Font.Color = RGB(30, 55, 76)
    .VerticalAlignment = xlCenter
  End With
  With ws.range("A7:M7")
    .Interior.Color = RGB(38, 64, 86): .Font.Color = vbWhite
    .Font.Bold = True: .HorizontalAlignment = xlCenter
  End With
  section = CStr(ws.range("C4").value2)
  Select Case ws.name
    Case "ホーム"
      HomeLayout ws
      HomeStatus ws
      CacheMeta ws.name, "HOME"
    Case "モデル"
      Select Case section
        Case "形状の座標": Table ws, "形状入力", "B8:D2000", 7, "輪郭点を登録します。点番号は領域の節点順で参照。座標[m]。数式で座標を作る場合は「詳細データを開く」で元の形状入力表を編集します。"
        Case "形状の領域": Table ws, "形状入力", "G8:J2000", 7, "外側・材料領域・穴の節点順を一周順に指定。格子間隔は正の長さ。入力後にメッシュ作成を実行します。"
        Case Else: Settings ws, "メッシュ設定", "MESH": ws.range("A5").value2 = "ここは次回生成時の支持条件です。生成済み節点の実際の拘束は「境界・水条件 → 節点の支持・変位」で確認。再メッシュ前に節点番号依存の荷重・水理境界・接合を見直します。"
      End Select
    Case "材料・接合"
      Select Case section
        Case "材料特性": Table ws, "材料データ", "A2:M2000", 1, "SOIL/STRUCT/STRUCT_ELASTIC/JOINTを材料ごとに指定。SRM対象は強度低減=1。任意の飽和全重量γsatは詳細表N列（静的HYDROSTATICのみ、空欄=E列）。"
        Case "接合条件": Table ws, "接合", "A2:G2000", 1, "材料A/Bの共有辺へ接合を生成。水圧方式SOIL/CONTINUOUS/PRESCRIBED。接合を含む場合はメッシュ生成方式の適用範囲を確認。"
        Case "圧密材料特性": Table ws, "水条件", "V12:AB211", 11, "材料番号ごとにBiot係数α、貯留1/M[1/kPa]、kx・ky[m/s]を指定。EFFECTIVEの排水骨格E・νを使用します。物性は空欄のまま計算できません。"
        Case Else: Table ws, "水条件", "F12:J211", 11, "材料番号に対応させ、TOTAL/EFFECTIVE・透水係数K[m/s]・水位線IDを指定。水頭0は非透水節点では未計算値です。"
      End Select
    Case "境界・水条件"
      Select Case section
        Case "水条件の基本"
          Table ws, "水条件", "A3:B6", 2, "NONE=水なし / HYDROSTATIC=指定水位から静水圧 / STEADY=飽和定常浸透。未知の自由水面・時間圧密は解きません。"
          ws.range("A7").value2 = "項目": ws.range("B7").value2 = "設定値"
          ws.range("A8:A11").locked = True: ws.range("A8:A11").Interior.Color = RGB(230, 237, 242)
          ws.columns("A").ColumnWidth = 30: ws.columns("B").ColumnWidth = 20
          ws.columns("J:M").ColumnWidth = 5.5
        Case "水位線": Table ws, "水条件", "A12:D211", 11, "同じIDで左→右へXと水位標高を複数行登録。折れ点の間は直線補間。地表より高い指定は外水圧の判定にも使います。"
        Case "水理境界": Table ws, "水条件", "A216:F415", 215, "STEADYの水頭・流量・不透水境界等を指定。節点/辺の番号は再メッシュで変わるため再設定が必要です。"
        Case "載荷条件": Table ws, "載荷", "A2:K2000", 1, "A=材料、K=載荷セットID（空欄は従来）。時間詳細の載荷セットで工程別に選択。指定DOFは値を上書き、未指定は継承。DISP[m]/FORCE[kN]/FIX、0も有効。"
        Case "壁面支持"
          FaceSupportInstall
          Table ws, "壁面支持", "A2:G2000", 1, "仮の無質量・圧縮のみ土留め。水平支持力を既存壁へ返し、壁の移動・回転と土の鉛直移動を許す。耐力照査は別途。3節点は同じX座標。"
        Case Else: Table ws, "節点データ", "A2:I2001", 1, "生成済みメッシュの実際の拘束。D/E:0自由・1固定。座標/番号を変える場合は要素との整合が必要です。2000行を超えるモデルは詳細表で編集してください。"
      End Select
    Case "施工工程"
      Select Case section
        Case "時間・連成設定": Table ws, "水条件", "L12:T211", 11, "工程IDに対応。時間・刻みはJ列の単位（詳細設定、未指定は秒）。INHERIT/ONE_WAY/FIXED_STRESS、排水セット・反復上限・許容値を指定。0時間は瞬時載荷。": FEM24TimeUnits ws: GoTo RenderFinished
        Case "時間の詳細設定": Table ws, "水条件", "AC12:AL211", 11, "工程IDに対応。時間単位、保持/開始時変更/線形水位、瞬時/線形載荷、最小・最大刻み、保存間隔・水位時系列ID・載荷セットIDを指定。": GoTo RenderFinished
        Case "排水条件セット": Table ws, "水条件", "V216:AB415", 215, "空欄は継承。セットIDは通常の排水・流束境界を全置換し、未記載面は遮水。JOINT指定水位は保持。HEAD[m]/PRESSURE[kPa]/FLUX[内向m/s]/NOFLOW。": GoTo RenderFinished
        Case "水位の時系列": Table ws, "水条件", "V420:X619", 419, "時系列IDごとに工程内時刻と登録済み水位線IDを昇順で指定。折点時刻で計算を保存します。": GoTo RenderFinished
      End Select
      ws.columns("A:I").ColumnWidth = 14: ws.columns("F").ColumnWidth = 23: ws.columns("J:M").ColumnWidth = 5.25
      FEM24StagesRender ws
      CacheBlock ws.name, "ステージ", "A2:F2000"
      CacheBlock ws.name, "水条件", "L12:T211"
      CacheBlock ws.name, "水条件", "AC12:AL211"
      CacheBlock ws.name, "水条件", "B3:B6"
      ws.range("A8:A2006,I8:I2006").Interior.Color = RGB(230, 237, 242)
      ws.range("B8:H2006").locked = False: ws.range("B8:H2006").Interior.Color = RGB(235, 245, 255)
      With ws.range("B8:B2006").Validation
        .Delete: .Add xlValidateList, xlValidAlertStop, xlBetween, FEMStageInputOptions(True)
        .ShowError = True
      End With
      ws.range("A5").value2 = "上から順に施工。有効1=実行/0=スキップ。D列:倍率・途中SRMの必要Fs・材料変更式。水位線はWATER行のH列で選択（N→従来C→既定）。IDは移動しても維持。"
    Case "解析・保存"
      Select Case section
        Case "保存・再開": Settings ws, "出力・表示", "SAVE"
        Case "高速化": Settings ws, "高速化設定"
        Case "詳細設定": Settings ws, "詳細設定"
        Case Else: Settings ws, "解析設定"
      End Select
    Case "結果"
      Select Case section
        Case "時刻別の図"
          ws.range("A5").value2 = "時間履歴の保存状態IDを選択し「この時刻を表示」。施工本線Cと水圧保持SRM枝Sを区別します。表示する量・倍率は表示設定で選びます。"
          ws.range("A7:F7").value2 = Array("状態ID", "選択値", "", "", "", "")
          ws.range("B8").locked = False: ws.range("B8").NumberFormat = "@": ws.range("B8").Interior.Color = RGB(235, 245, 255)
          Set src = Nothing
          On Error Resume Next: Set src = ThisWorkbook.Worksheets("時間履歴"): On Error GoTo 0
          If Not src Is Nothing Then
            row0 = src.cells(src.rows.count, 1).End(xlUp).row
            If row0 > 1 Then
              src.columns("W").ClearContents
              name = "2"
              For i = 2 To row0
                If Len(CStr(src.cells(i, 11).value2)) > 0 Then
                  src.cells(CLng(name), 23).value2 = src.cells(i, 1).value2
                  name = CStr(CLng(name) + 1)
                End If
              Next i
              If CLng(name) > 2 Then
                ws.range("B8").value2 = src.cells(CLng(name) - 1, 23).value2
                On Error Resume Next: ThisWorkbook.names("_FSTimeStates").Delete: On Error GoTo 0
                ThisWorkbook.names.Add name:="_FSTimeStates", RefersTo:="='時間履歴'!$W$2:$W$" & CStr(CLng(name) - 1), Visible:=False
                ws.range("B8").Validation.Add xlValidateList, xlValidAlertStop, xlBetween, "=_FSTimeStates"
              End If
            End If
          End If
          Button ws, "TimeLoad", "この時刻を表示", "FSShowTimeFrame", ws.range("D8").left, ws.range("D8").Top, 150
          ws.range("A10:F10").value2 = Array("保存状態ID", "工程ID", "累積時刻[s]", "累積時刻[日]", "施工本線/照査枝", "Fs")
          If Not src Is Nothing Then
            row0 = 2 + (PageNumber(ws) - 1) * 200
            For i = row0 To row0 + 199
              If i > src.cells(src.rows.count, 1).End(xlUp).row Then Exit For
              If Len(CStr(src.cells(i, 11).value2)) > 0 Then ws.cells(i - row0 + 11, 1).Resize(1, 6).value2 = Array(src.cells(i, 1).value2, src.cells(i, 2).value2, src.cells(i, 3).value2, CDbl(src.cells(i, 3).value2) / 86400#, src.cells(i, 10).value2, src.cells(i, 13).value2)
            Next i
          End If
        Case "水量収支"
          On Error Resume Next: Set src = ThisWorkbook.Worksheets("時間履歴"): On Error GoTo 0
          If src Is Nothing Then
            ws.range("A8").value2 = "時間連成の結果がありません。"
          Else
            row0 = 2 + (PageNumber(ws) - 1) * 200
            ws.range("A5").value2 = "工程・時刻ごとの水量[m3]。貯留＋骨格体積変化＝指定圧流入＋指定流束流入。施工の持込・持出は境界流量と別集計。"
            ws.range("A7:C7").value2 = Array("状態ID", "工程ID", "累積時刻[s]")
            ws.range("D7:K7").value2 = src.range("N1:U1").value2
            For i = row0 To row0 + 199
              If i > src.cells(src.rows.count, 1).End(xlUp).row Then Exit For
              ws.cells(i - row0 + 8, 1).Resize(1, 3).value2 = src.cells(i, 1).Resize(1, 3).value2
              ws.cells(i - row0 + 8, 4).Resize(1, 8).value2 = src.cells(i, 14).Resize(1, 8).value2
            Next i
          End If
        Case "表示設定": Settings ws, "出力・表示", "VIEW": AddOverlay ws
        Case "図と概要"
          ws.range("A5").value2 = "変形・応力図は最終保存状態です。途中工程の値は「工程別数値」などで確認。ALL保存を指定すると各工程の節点・要素値を残せます。水理図は入力水位と計算水頭を区別します。"
          ws.range("A8:M8").Merge: ws.range("A8").value2 = "上部ボタンで描画します。表示する量・倍率・増分図のON/OFFは「表示設定」で選びます。"
        Case Else
          Select Case section
            Case "工程別数値": name = "ステージ結果"
            Case "時間履歴": name = "時間履歴"
            Case "節点結果": name = "結果節点"
          Case "時間履歴", "水量収支", "時刻別の図": name = "時間履歴"
          Case "施工変位": name = "施工変位"
            Case "要素結果": name = "結果要素"
            Case "水圧結果": name = "水圧結果"
            Case "接合結果": name = "接合結果"
            Case Else: name = "診断"
          End Select
          Set src = Nothing
          On Error Resume Next
          Set src = ThisWorkbook.Worksheets(name)
          On Error GoTo 0
          If src Is Nothing Then
            ws.range("A8").value2 = "この結果表はまだ作成されていません。"
          Else
            row0 = 2 + (PageNumber(ws) - 1) * 200
            Set a = src.cells(row0, 1).Resize(200, 13)
            Table ws, name, a.address, 1, "参照専用。L4のページ番号で200行ずつ表示（元表 " & CStr(row0) & "行～）。14列以降は「元の結果表を開く」で確認。", False
          End If
      End Select
  End Select
RenderFinished:
  If ws.name <> "ホーム" Then
    ws.Shapes("UI24_Previous").left = ws.range("G4").left + 16
    ws.Shapes("UI24_Next").left = ws.range("I4").left + 4
  End If
  If ws.name = "施工工程" Then
    For i = 0 To 5
      ws.Shapes("UI24_Edit" & i).Visible = IIf(section = "工程の編集", msoTrue, msoFalse)
    Next i
  End If
  If ws.name = "結果" Then
    ws.range("A5:M6").Interior.Color = RGB(241, 246, 249)
    If ThisWorkbook.names("_FEMViewerResultsDirty").RefersTo = "=TRUE" Then ws.range("A5:M6").Interior.Color = RGB(255, 237, 211)
    CacheMeta ws.name, "DIRTY"
    If ThisWorkbook.names("_FEMViewerResultsDirty").RefersTo = "=TRUE" Then ws.range("A5").value2 = "【再解析が必要】保存された数値表は現在の入力に対応していません。 " & CStr(ws.range("A5").value2)
  End If
  ws.range("A7:M7").WrapText = True: ws.rows(7).RowHeight = 34
  If ws.name = "ホーム" Then ws.rows(7).RowHeight = 24
  If ws.name <> "ホーム" Then CacheBlock ws.name, ws.name, "C4"
  ws.Protect UserInterfaceOnly:=True, DrawingObjects:=False
  mRendered(ws.name) = True
End Sub

Private Function ResultState() As String
  If ThisWorkbook.names("_FEMViewerResultsDirty").RefersTo = "=TRUE" Then
    ResultState = "未解析または入力変更あり：再解析が必要"
  Else
    ResultState = "保存結果あり"
  End If
End Function

Private Function PageNumber(ByVal ws As Worksheet) As Long
  PageNumber = 1
  If IsNumeric(ws.range("L4").value2) Then
    If CDbl(ws.range("L4").value2) >= 1 And CDbl(ws.range("L4").value2) <= 5000 Then PageNumber = CLng(ws.range("L4").value2)
  End If
End Function

Private Sub AddOverlay(ByVal ws As Worksheet)
  Dim i As Long, c As Object, r As Long, src As Worksheet, anchorRow As Long, modeRow As Long, crossRow As Long
  Set src = ThisWorkbook.Worksheets("出力・表示")
  For i = ws.CheckBoxes.count To 1 Step -1
    ws.CheckBoxes(i).Delete
  Next i
  anchorRow = ws.cells(ws.rows.count, 14).End(xlUp).row + 1
  For i = 0 To 1
    r = 28 + i
    Set c = ws.CheckBoxes.Add(ws.cells(anchorRow + i, 1).left, ws.cells(anchorRow + i, 1).Top, 360, 20)
    c.caption = Choose(i + 1, "最大せん断ひずみ増分を追加描画", "塑性主ひずみ増分クロスを追加描画")
    c.name = "UI24Overlay" & CStr(i): c.value = IIf(CBool(src.cells(r, 10).value2), 1, -4146)
    c.OnAction = "'" & Replace(ThisWorkbook.name, "'", "''") & "'!FEM24Overlay"
  Next i
  modeRow = anchorRow + 2: crossRow = anchorRow + 3
  ws.cells(modeRow, 1).Resize(1, 3).Merge: ws.cells(modeRow, 1).value2 = "増分の描き方 A/B"
  ws.cells(modeRow, 4).Resize(1, 2).Merge: ws.cells(modeRow, 4).value2 = src.range("C27").value2
  With ws.cells(modeRow, 4).Validation
    .Delete: .Add xlValidateList, xlValidAlertStop, xlBetween, "A：選択結果へ等値線を追加,B：増分専用カラー"
    .InCellDropdown = True: .ShowError = True
  End With
  ws.cells(modeRow, 4).WrapText = True: ws.rows(modeRow).RowHeight = 40
  ws.cells(modeRow, 14).value2 = "出力・表示": ws.cells(modeRow, 15).value2 = 27
  ws.cells(crossRow, 1).Resize(1, 3).Merge: ws.cells(crossRow, 1).value2 = "クロス倍率"
  ws.cells(crossRow, 4).Resize(1, 2).Merge: ws.cells(crossRow, 4).value2 = src.range("C30").value2
  ws.cells(crossRow, 14).value2 = "出力・表示": ws.cells(crossRow, 15).value2 = 30
  ws.cells(modeRow, 4).Resize(2, 2).locked = False
  ws.cells(modeRow, 4).Resize(2, 2).Interior.Color = RGB(235, 245, 255)
  ws.cells(modeRow, 6).Resize(1, 8).Merge: ws.cells(modeRow, 6).value2 = "A=等値線を追加 / B=増分カラーへ切替"
End Sub

Public Sub FEM24Overlay()
  Dim ws As Worksheet, i As Long, e As Boolean
  e = Application.EnableEvents: Application.EnableEvents = False
  On Error GoTo Finish
  Set ws = ThisWorkbook.Worksheets("結果")
  For i = 0 To 1
    ThisWorkbook.Worksheets("出力・表示").cells(28 + i, 10).value2 = (ws.CheckBoxes("UI24Overlay" & CStr(i)).value = 1)
  Next i
  FEMInvalidateSettingCache
  CacheRenew "結果"
Finish:
  Application.EnableEvents = e
End Sub

' Reuse only protected, current input pages on navigation. Explicit refreshes
' and results always rebuild (plots and time history have additional state).
Public Sub FEM24Navigate(ByVal sh As Object)
  If mBusy Or AnalysisRunning Or Not FEM24IsPage(sh.name) Then Exit Sub
  If Application.CutCopyMode = False And sh.name <> "結果" And sh.ProtectContents Then
    If Not mRendered Is Nothing Then
      If mRendered(sh.name) And FEM24PageCurrent(sh.name) Then
        FEM24Error = ""
        Exit Sub
      End If
    End If
  End If
  FEM24Refresh sh
End Sub

Public Sub FEM24Refresh(ByVal sh As Object)
  Dim e As Boolean, screen As Boolean
  If mBusy Or AnalysisRunning Or Not FEM24IsPage(sh.name) Then Exit Sub
  If Application.CutCopyMode <> False Then
    If Not FEM24PageCurrent(sh.name) Then
      FEM24Error = "元の入力が更新されています。Escでコピーを解除し、この画面を開き直してください。"
      If Not SuppressUserMessages Then MsgBox FEM24Error, vbInformation
    End If
    Exit Sub
  End If
  e = Application.EnableEvents: screen = Application.ScreenUpdating
  mBusy = True: Application.EnableEvents = False: Application.ScreenUpdating = False
  FEM24Error = ""
  On Error GoTo Failed
  If sh.name = "ホーム" Then
    HomeStatus sh: CacheReset sh.name: CacheMeta sh.name, "HOME": mRendered(sh.name) = True
  Else
    Render sh
  End If
Finish:
  mBusy = False: Application.EnableEvents = e: Application.ScreenUpdating = screen
  Exit Sub
Failed:
  FEM24Error = Err.description
  If Not SuppressUserMessages Then MsgBox "画面を更新できませんでした。" & vbCrLf & FEM24Error, vbExclamation
  Resume Finish
End Sub

Public Sub FEM24RefreshStages()
  FEM24Refresh ThisWorkbook.Worksheets("施工工程")
End Sub

Public Sub FEM24Changed(ByVal sh As Object, ByVal target As range)
  Dim e As Boolean, hit As range, src As Worksheet, a As range, old As Variant, c As range, r As Long, backups As Object, key As Variant, saved As Variant, screen As Boolean
  If mBusy Or AnalysisRunning Then Exit Sub
  e = Application.EnableEvents: screen = Application.ScreenUpdating
  Application.EnableEvents = False: Application.ScreenUpdating = False: mBusy = True: FEM24Error = ""
  On Error GoTo Failed
  If Not Intersect(target, sh.range("C4:F4,L4")) Is Nothing Then
    If sh.name = "結果" And Not Intersect(target, sh.range("C4:F4")) Is Nothing Then sh.range("L4").value2 = 1
    Render sh: GoTo Done
  End If
  If Not FEM24PageCurrent(sh.name) Then Err.Raise vbObjectError + 2447, , "元の入力が更新されたため、画面を更新しました。内容を確認して入力し直してください。"
  If sh.name = "施工工程" And CStr(sh.range("C4").value2) = "工程の編集" Then
    FEM24StagesChanged sh, target
    FEM24Error = FEM24StageError: GoTo Finish
  End If
  If Len(CStr(sh.range("N1").value2)) > 0 Then
    Set a = sh.range(CStr(sh.range("N3").value2))
    Set hit = Intersect(target, a)
    If hit Is Nothing Then GoTo Finish
    Set src = ThisWorkbook.Worksheets(CStr(sh.range("N1").value2))
    Set a = src.range(CStr(sh.range("N2").value2)): old = FEM24CaptureCells(a)
    For Each c In hit.cells
      If c.HasFormula Then Err.Raise vbObjectError + 2441, , "入力には数値または文字を指定してください。計算式は使用できません。"
      src.cells(a.row + c.row - 8, a.column + c.column - 1).value2 = c.value2
    Next c
    FEM24Invalidate
  Else
    Set hit = Intersect(target, sh.range("D8:D2007"))
    If Not hit Is Nothing Then
      Set backups = CreateObject("Scripting.Dictionary")
      For Each c In hit.cells
        r = CLng(val(CStr(sh.cells(c.row, 15).value2)))
        If r > 0 Then
          Set src = ThisWorkbook.Worksheets(CStr(sh.cells(c.row, 14).value2))
          key = src.name & "|" & CStr(r)
          If Not backups.Exists(key) Then backups.Add key, Array(src.name, r, FEM24CaptureCells(src.cells(r, 3)))
          If c.HasFormula Then Err.Raise vbObjectError + 2442, , "設定値に計算式は使用できません。"
          If src.name = "出力・表示" And r = 27 Then
            Select Case CStr(c.value2)
              Case "A", "A：選択結果へ等値線を追加": src.cells(r, 3).value2 = "A：選択結果へ等値線を追加"
              Case "B", "B：増分専用カラー": src.cells(r, 3).value2 = "B：増分専用カラー"
              Case Else: Err.Raise vbObjectError + 2448, , "増分の描き方はAまたはBを選択してください。"
            End Select
          Else
            src.cells(r, 3).value2 = c.value2
          End If
          FEMUiSettingsChanged src, src.cells(r, 3)
        End If
      Next c
      FEMUiCalculateSettings
      FEM24ClearPlot
    End If
  End If
  GoTo Finish
Failed:
  FEM24Error = Err.description
  If Not a Is Nothing Then
    If Not IsEmpty(old) Then Call FEM24RestoreCells(a, old)
  End If
  If Not backups Is Nothing Then
    For Each key In backups.keys
      saved = backups(key)
      Call FEM24RestoreCells(ThisWorkbook.Worksheets(CStr(saved(0))).cells(CLng(saved(1)), 3), saved(2))
    Next key
    FEMUiCalculateSettings
  End If
  Render sh
  If Not SuppressUserMessages Then MsgBox FEM24Error, vbExclamation
Finish:
  CacheRenew sh.name
Done:
  mBusy = False: Application.EnableEvents = e: Application.ScreenUpdating = screen
End Sub

Public Sub FEM24Invalidate()
  Call FEMViewerMarkDirty
  Call FEMUiInvalidateMeshPreview
  AnalysisOK = False: ResultRevision = 0: P1ResultReady = False
  Call FEMInvalidateSettingCache
  FEM24ClearPlot
End Sub

Public Sub FEM24ClearPlot()
  Dim ws As Worksheet
  On Error Resume Next
  Set ws = ThisWorkbook.Worksheets("結果")
  ws.Unprotect: ws.Shapes("UI24Plot").Delete
  ws.Protect UserInterfaceOnly:=True, DrawingObjects:=False
End Sub

Private Sub GoPage(ByVal page As String, Optional ByVal section As String = "")
  Dim e As Boolean, screen As Boolean
  If AnalysisRunning Then Exit Sub
  If Application.CutCopyMode <> False Then
    If Len(section) > 0 Or Not FEM24PageCurrent(page) Then
      FEM24Error = "元の入力が更新されています。Escでコピーを解除し、この画面を開き直してください。"
      If Not SuppressUserMessages Then MsgBox FEM24Error, vbInformation
      Exit Sub
    End If
    If ThisWorkbook.Worksheets(page).Visible <> xlSheetVisible Then ThisWorkbook.Worksheets(page).Visible = xlSheetVisible
    ThisWorkbook.Worksheets(page).Activate
    Exit Sub
  End If
  e = Application.EnableEvents: screen = Application.ScreenUpdating
  On Error GoTo Failed
  Application.EnableEvents = False: Application.ScreenUpdating = False
  FEM24ApplyTabs
  With ThisWorkbook.Worksheets(page)
    .Activate
    If Len(section) > 0 Then
      If CStr(.range("C4").value2) <> section Then .range("C4").value2 = section
      If page = "結果" Then .range("L4").value2 = 1
    End If
    FEM24Navigate ThisWorkbook.Worksheets(page)
    Application.Goto .range("A1"), True
  End With
  ActiveWindow.Zoom = 85: ActiveWindow.DisplayGridlines = False
  ActiveWindow.FreezePanes = False: ActiveWindow.SplitColumn = 0: ActiveWindow.SplitRow = 7: ActiveWindow.FreezePanes = True
  Application.EnableEvents = e: Application.ScreenUpdating = screen
  Exit Sub
Failed:
  FEM24Error = Err.description
  Application.EnableEvents = e: Application.ScreenUpdating = screen
  If Not SuppressUserMessages Then MsgBox FEM24Error, vbExclamation
End Sub
Public Sub FEM24Home(): GoPage "ホーム": End Sub
Public Sub FEM24Model(): GoPage "モデル": End Sub
Public Sub FEM24Materials(): GoPage "材料・接合": End Sub
Public Sub FEM24Water(): GoPage "境界・水条件": End Sub
Public Sub FEM24Stages(): GoPage "施工工程": End Sub
Public Sub FEM24Analysis(): GoPage "解析・保存": End Sub
Public Sub FEM24Results(): GoPage "結果": End Sub
Public Sub FEM24Save(): ThisWorkbook.Save: End Sub

Public Sub FEM24Generate()
  If AnalysisRunning Then Exit Sub
  On Error GoTo Failed
  FEMUiGenerateShape
  If Not FEMShapeGenerationOK Or Len(FEMUiMeshPreviewError) > 0 Then Err.Raise vbObjectError + 2446, , "メッシュを作成できませんでした。" & FEMUiMeshPreviewError
  PlotFront True
  Exit Sub
Failed:
  FEM24Error = Err.description
  If Not SuppressUserMessages Then MsgBox FEM24Error, vbExclamation
End Sub

Private Sub PlotFront(ByVal preview As Boolean)
  Dim ws As Worksheet, s As shape, e As Boolean, screen As Boolean, errorNo As Long, errorText As String
  e = Application.EnableEvents: screen = Application.ScreenUpdating
  On Error GoTo Failed
  Application.EnableEvents = False: Application.ScreenUpdating = False
  If Len(FEMViewerLastError) > 0 Then Err.Raise vbObjectError + 2443, , FEMViewerLastError
  If Len(FEMViewerLastSvg) = 0 Then Err.Raise vbObjectError + 2444, , "描画データがありません。"
  GoPage "結果", "図と概要"
  If Len(FEM24Error) > 0 Then Err.Raise vbObjectError + 2449, , FEM24Error
  Set ws = ThisWorkbook.Worksheets("結果")
  Call FEM24ClearPlot
  ws.Unprotect
  ' Keep the fast mesh path on the front sheet as well as the detailed figure.
  If preview Then Set s = MeshPreviewPicture(ws, FEMViewerLastSvg, FEMViewerCanvasW, FEMViewerCanvasH)
  If s Is Nothing Then Set s = FEMNativeFigureCreate(ws, FEMViewerLastSvg, FEMViewerCanvasW, FEMViewerCanvasH)
  s.name = "UI24Plot": s.LockAspectRatio = msoTrue
  s.Placement = xlFreeFloating
  If s.width > 905 Then s.width = 905
  s.left = 5
  If preview Then
    ws.range("A5:M6").Interior.Color = RGB(219, 241, 236)
    ws.range("A5").value2 = "解析前の確認図です。形状と拘束を確認し、上の「6 解析・保存へ」から「確認したメッシュで解析」を押します。"
    ws.range("A8").value2 = "解析前メッシュ（確認済み）　" & FEMUiMeshQualityNote
    ws.range("A8:M8").WrapText = True: ws.rows(8).RowHeight = 34
  Else
    ws.range("A8").value2 = "最終保存状態の変形・応力図"
  End If
  s.Top = ws.rows(9).Top + 2
  If Not preview And Len(FSStoredCaption()) > 0 Then ws.range("A8").value2 = FSStoredCaption()
  ws.Protect UserInterfaceOnly:=True, DrawingObjects:=False
  ActiveWindow.Zoom = 70
  Application.EnableEvents = e: Application.ScreenUpdating = screen
  Exit Sub
Failed:
  errorNo = Err.number: errorText = Err.description
  On Error Resume Next
  If Not ws Is Nothing Then ws.Protect UserInterfaceOnly:=True, DrawingObjects:=False
  Application.EnableEvents = e: Application.ScreenUpdating = screen
  On Error GoTo 0
  Err.Raise errorNo, "PlotFront", errorText
End Sub

Public Sub FEM24Preview()
  If AnalysisRunning Then Exit Sub
  On Error GoTo Failed
  FEMViewerLastSvg = ""
  FEMUiPreviewMesh
  If Len(FEMUiMeshPreviewError) > 0 Then Err.Raise vbObjectError + 2445, , FEMUiMeshPreviewError
  PlotFront True
  Exit Sub
Failed:
  FEM24Error = Err.description: FEM24ClearPlot
  If Not SuppressUserMessages Then MsgBox FEM24Error, vbExclamation
End Sub
Public Sub FEM24Plot()
  If AnalysisRunning Then Exit Sub
  FEM24Error = ""
  On Error GoTo Failed
  FEMViewResult
  PlotFront False
  Exit Sub
Failed:
  FEM24Error = Err.description: FEM24ClearPlot
  If Not SuppressUserMessages Then MsgBox FEM24Error, vbExclamation
End Sub
Public Sub FEM24Run()
  If AnalysisRunning Then Exit Sub
  On Error GoTo Failed
  FEMViewerLastSvg = ""
  FEMUiStartFromMesh
  If Len(FEMViewerLastSvg) > 0 Then
    PlotFront True
  Else
    GoPage "結果", "図と概要"
    ThisWorkbook.Worksheets("結果").Unprotect
    ThisWorkbook.Worksheets("結果").range("A8").value2 = ResultStatus & "  " & AnalysisMessage
    ThisWorkbook.Worksheets("結果").Protect UserInterfaceOnly:=True, DrawingObjects:=False
  End If
  Exit Sub
Failed:
  FEM24Error = Err.description
  If Not SuppressUserMessages Then MsgBox FEM24Error, vbExclamation
End Sub

Public Sub FEM24WaterPreview()
  If AnalysisRunning Then Exit Sub
  On Error GoTo Failed
  FEMWaterPreview
  FEM24ReturnLink ThisWorkbook.ActiveSheet
  Exit Sub
Failed:
  FEM24Error = Err.description
  If Not SuppressUserMessages Then MsgBox FEM24Error, vbExclamation
End Sub

Public Sub FEM24WaterFigure()
  On Error GoTo Failed
  FEMWaterResults
  FEM24ReturnLink ThisWorkbook.ActiveSheet
  Exit Sub
Failed:
  FEM24Error = Err.description
  If Not SuppressUserMessages Then MsgBox FEM24Error, vbExclamation
End Sub

Private Sub FEM24ReturnLink(ByVal ws As Worksheet)
  Dim wasProtected As Boolean
  On Error Resume Next
  wasProtected = ws.ProtectContents
  ws.Unprotect: ws.Shapes("UI24_Return").Delete
  Button ws, "Return", "7画面へ戻る", "FEM24Home", ws.columns("V").left, 5, 140
  If wasProtected Then ws.Protect UserInterfaceOnly:=True, DrawingObjects:=False
End Sub

Public Sub FEM24Detail()
  Dim ws As Worksheet, name As String, section As String
  Set ws = ThisWorkbook.ActiveSheet: section = CStr(ws.range("C4").value2)
  name = CStr(ws.range("N1").value2)
  If name = "" Then
    Select Case ws.name
      Case "ホーム": name = "操作ガイド"
      Case "モデル": name = "メッシュ設定"
      Case "施工工程": name = "ステージ"
      Case "結果"
        Select Case section
          Case "節点結果": name = "結果節点"
          Case "時間履歴", "水量収支", "時刻別の図": name = "時間履歴"
          Case "施工変位": name = "施工変位"
          Case "要素結果": name = "結果要素"
          Case "工程別数値": name = "ステージ結果"
          Case "水圧結果": name = "水圧結果"
          Case "接合結果": name = "接合結果"
          Case "診断": name = "診断"
          Case Else: name = "図"
        End Select
      Case Else: name = "操作ガイド"
    End Select
  End If
  On Error GoTo Failed
  Set ws = ThisWorkbook.Worksheets(name)
  ws.Visible = xlSheetVisible: ws.Activate: Application.Goto ws.range("A1"), True
  FEM24ReturnLink ws
  Exit Sub
Failed:
  FEM24Error = Err.description
  If Not SuppressUserMessages Then MsgBox "該当する表はまだありません。" & vbCrLf & FEM24Error, vbInformation
End Sub

Private Sub FEM24TimeUnits(ByVal ws As Worksheet)
  Dim row As Long, detail As Long, id As Double, unit As String
  ws.range("J7").value2 = "時間単位（詳細設定）"
  For row = 8 To 207
    If IsNumeric(ws.cells(row, 1).value2) And Len(CStr(ws.cells(row, 1).value2)) > 0 Then
      id = CDbl(ws.cells(row, 1).value2): detail = FSDetailRow(CLng(id)): unit = "秒"
      If detail > 0 Then
        If Len(Trim$(CStr(ThisWorkbook.Worksheets("水条件").cells(detail, 30).value2))) > 0 Then unit = CStr(ThisWorkbook.Worksheets("水条件").cells(detail, 30).value2)
      End If
      ws.cells(row, 10).value2 = unit
    End If
  Next row
End Sub
