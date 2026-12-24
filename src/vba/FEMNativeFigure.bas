Option Explicit
' GDI is part of Windows. Use one embedded EMF when the native fallback
' would create a large group of Office freeforms. All handles are local.
Private Declare PtrSafe Function FigCreate Lib "gdi32" Alias "CreateEnhMetaFileW" (ByVal refDC As LongPtr, ByVal filePtr As LongPtr, ByVal bounds As LongPtr, ByVal info As LongPtr) As LongPtr
Private Declare PtrSafe Function FigClose Lib "gdi32" Alias "CloseEnhMetaFile" (ByVal dc As LongPtr) As LongPtr
Private Declare PtrSafe Function FigRelease Lib "gdi32" Alias "DeleteEnhMetaFile" (ByVal emf As LongPtr) As Long
Private Declare PtrSafe Function FigPen Lib "gdi32" Alias "CreatePen" (ByVal style As Long, ByVal width As Long, ByVal color As Long) As LongPtr
Private Declare PtrSafe Function FigBrush Lib "gdi32" Alias "CreateSolidBrush" (ByVal color As Long) As LongPtr
Private Declare PtrSafe Function FigStock Lib "gdi32" Alias "GetStockObject" (ByVal id As Long) As LongPtr
Private Declare PtrSafe Function FigSelect Lib "gdi32" Alias "SelectObject" (ByVal dc As LongPtr, ByVal obj As LongPtr) As LongPtr
Private Declare PtrSafe Function FigDelete Lib "gdi32" Alias "DeleteObject" (ByVal obj As LongPtr) As Long
Private Declare PtrSafe Function FigPolygon Lib "gdi32" Alias "Polygon" (ByVal dc As LongPtr, ByRef firstX As Long, ByVal count As Long) As Long
Private Declare PtrSafe Function FigLine Lib "gdi32" Alias "Polyline" (ByVal dc As LongPtr, ByRef firstX As Long, ByVal count As Long) As Long
Private Declare PtrSafe Function FigRect Lib "gdi32" Alias "Rectangle" (ByVal dc As LongPtr, ByVal x1 As Long, ByVal y1 As Long, ByVal x2 As Long, ByVal y2 As Long) As Long
Private Declare PtrSafe Function FigFont Lib "gdi32" Alias "CreateFontW" (ByVal height As Long, ByVal width As Long, ByVal esc As Long, ByVal orient As Long, ByVal weight As Long, ByVal italic As Long, ByVal underline As Long, ByVal strike As Long, ByVal charset As Long, ByVal outPrecision As Long, ByVal clip As Long, ByVal quality As Long, ByVal pitch As Long, ByVal face As LongPtr) As LongPtr
Private Declare PtrSafe Function FigText Lib "gdi32" Alias "TextOutW" (ByVal dc As LongPtr, ByVal x As Long, ByVal y As Long, ByVal txt As LongPtr, ByVal count As Long) As Long
Private Declare PtrSafe Function FigTextColor Lib "gdi32" Alias "SetTextColor" (ByVal dc As LongPtr, ByVal color As Long) As Long
Private Declare PtrSafe Function FigBackground Lib "gdi32" Alias "SetBkMode" (ByVal dc As LongPtr, ByVal mode As Long) As Long
Private Declare PtrSafe Function FigAlign Lib "gdi32" Alias "SetTextAlign" (ByVal dc As LongPtr, ByVal align As Long) As Long
Private Declare PtrSafe Function FigMeasure Lib "gdi32" Alias "GetTextExtentPoint32W" (ByVal dc As LongPtr, ByVal txt As LongPtr, ByVal count As Long, ByRef extentX As Long) As Long
Private Const FigScale As Long = 4

' Render the small SVG dialect emitted by FEMViewer as native Excel shapes.
' Large fallbacks use an embedded EMF instead of a large Office group.
Public Function FEMNativeFigureCreate(ByVal ws As Worksheet, ByVal svg As String, _
    ByVal canvasW As Double, ByVal canvasH As Double) As shape
    Dim doc As Object, Root As Object, names As Collection
    Dim shp As shape, nm As String, i As Long, errNo As Long, errSource As String, errText As String
    If ws Is Nothing Then Err.Raise vbObjectError + 3810, "FEMNativeFigure", "図シートがありません。"
    If canvasW <= 0# Or canvasH <= 0# Then Err.Raise vbObjectError + 3811, "FEMNativeFigure", "図の大きさが不正です。"
    Set names = New Collection
    On Error GoTo Failed
    Set doc = CreateObject("MSXML2.DOMDocument.6.0")
    doc.async = False
    doc.validateOnParse = False
    doc.resolveExternals = False
    If Not doc.LoadXML(svg) Then Err.Raise vbObjectError + 3812, "FEMNativeFigure", "SVGの解析に失敗しました。"
    Set Root = doc.DocumentElement
    If Root Is Nothing Then Err.Raise vbObjectError + 3812, "FEMNativeFigure", "SVGのルートがありません。"
    If LCase$(FEMNativeLocalName(Root)) <> "svg" Then Err.Raise vbObjectError + 3812, "FEMNativeFigure", "SVGのルートが不正です。"
    ' Grouping thousands of freeforms and deleting that group can terminate Excel 2016.
    If Root.getElementsByTagName("*").Length > 1000 Then
        Set FEMNativeFigureCreate = LargeFigure(ws, Root, canvasW, canvasH)
        Exit Function
    End If
    Set shp = ws.Shapes.AddShape(1, 10#, 10#, CSng(canvasW), CSng(canvasH))
    nm = FEMNativeName(): shp.name = nm: names.Add nm
    shp.fill.ForeColor.RGB = RGB(255, 255, 255): shp.line.Visible = 0
    FEMNativeRenderChildren ws, Root, names, 10#, 10#, canvasW, canvasH
    If names.count = 1 Then Set FEMNativeFigureCreate = shp: Exit Function
    Set FEMNativeFigureCreate = ws.Shapes.range(FEMNativeNamesArray(names)).Group
    Exit Function
Failed:
    errNo = Err.number: errSource = Err.source: errText = Err.description
    On Error Resume Next
    For i = names.count To 1 Step -1
        ws.Shapes(CStr(names(i))).Delete
    Next i
    On Error GoTo 0
    Err.Raise errNo, errSource, errText
End Function

Private Sub FEMNativeRenderChildren(ByVal ws As Worksheet, ByVal parent As Object, ByVal names As Collection, ByVal ox As Double, ByVal oy As Double, ByVal canvasW As Double, ByVal canvasH As Double)
    Dim n As Object, tag As String, st As Object
    For Each n In parent.ChildNodes
        If n.NodeType = 1 Then
            tag = LCase$(FEMNativeLocalName(n))
            Select Case tag
                Case "g": Set st = FEMNativeStyle(n, Nothing): FEMNativeRenderGroup ws, n, names, ox, oy, st, canvasW, canvasH
                Case "rect", "polygon", "polyline", "line", "text", "path"
                    FEMNativeRenderElement ws, n, names, ox, oy, FEMNativeStyle(n, Nothing), canvasW, canvasH
                Case "title", "desc", "metadata": ' ignored metadata
                Case Else: Err.Raise vbObjectError + 3813, "FEMNativeFigure", "未対応のSVG要素: " & tag
            End Select
        End If
    Next n
End Sub

Private Sub FEMNativeRenderGroup(ByVal ws As Worksheet, ByVal parent As Object, ByVal names As Collection, ByVal ox As Double, ByVal oy As Double, ByVal inherited As Object, ByVal canvasW As Double, ByVal canvasH As Double)
    Dim n As Object, tag As String
    For Each n In parent.ChildNodes
        If n.NodeType = 1 Then
            tag = LCase$(FEMNativeLocalName(n))
            Select Case tag
                Case "g": FEMNativeRenderGroup ws, n, names, ox, oy, FEMNativeStyle(n, inherited), canvasW, canvasH
                Case "rect", "polygon", "polyline", "line", "text", "path"
                    FEMNativeRenderElement ws, n, names, ox, oy, FEMNativeStyle(n, inherited), canvasW, canvasH
                Case "title", "desc", "metadata"
                Case Else: Err.Raise vbObjectError + 3813, "FEMNativeFigure", "未対応のSVG要素: " & tag
            End Select
        End If
    Next n
End Sub

Private Sub FEMNativeRenderElement(ByVal ws As Worksheet, ByVal n As Object, ByVal names As Collection, ByVal ox As Double, ByVal oy As Double, ByVal st As Object, ByVal canvasW As Double, ByVal canvasH As Double)
    Dim tag As String, sh As shape, nm As String, x As Double, y As Double, x2 As Double, y2 As Double
    Dim pts As Variant, i As Long, txt As String, boxWidth As Double
    Dim errNo As Long, errText As String, phase As String, registered As Boolean
    On Error GoTo Failed
    tag = LCase$(FEMNativeLocalName(n))
    phase = "create"
    Select Case tag
        Case "rect"
            If LCase$(FEMNativeAttr(n, "width")) = "100%" And LCase$(FEMNativeAttr(n, "height")) = "100%" Then Exit Sub
            Set sh = ws.Shapes.AddShape(1, ox + FEMNativeNum(n, "x", 0#), oy + FEMNativeNum(n, "y", 0#), CSng(FEMNativeNum(n, "width", 0#)), CSng(FEMNativeNum(n, "height", 0#)))
        Case "line"
            x = ox + FEMNativeNum(n, "x1", 0#): y = oy + FEMNativeNum(n, "y1", 0#)
            x2 = ox + FEMNativeNum(n, "x2", 0#): y2 = oy + FEMNativeNum(n, "y2", 0#)
            Set sh = ws.Shapes.AddLine(CSng(x), CSng(y), CSng(x2), CSng(y2))
        Case "polygon", "polyline"
            pts = FEMNativePoints(FEMNativeAttr(n, "points"), tag = "polygon", ox, oy)
            Set sh = FEMNativePolyline(ws, pts)
        Case "path"
            pts = FEMNativePathPoints(FEMNativeAttr(n, "d"), ox, oy)
            Set sh = FEMNativePolyline(ws, pts)
        Case "text"
            x = ox + FEMNativeNum(n, "x", 0#): y = oy + FEMNativeNum(n, "y", 0#)
            boxWidth = canvasW - x + 10#: If boxWidth < 1# Then boxWidth = 1#
            Set sh = ws.Shapes.AddTextbox(1, CSng(x), CSng(y - FEMNativeNum(st, "font-size", 12#)), CSng(boxWidth), CSng(FEMNativeNum(st, "font-size", 12#) * 1.25))
            nm = FEMNativeName(): sh.name = nm: names.Add nm: registered = True
            txt = FEMNativeText(n): sh.TextFrame2.TextRange.text = txt
            sh.TextFrame2.WordWrap = 0: sh.TextFrame2.AutoSize = 0
            sh.TextFrame2.MarginLeft = 0: sh.TextFrame2.MarginRight = 0: sh.TextFrame2.MarginTop = 0: sh.TextFrame2.MarginBottom = 0
            sh.TextFrame2.TextRange.Font.name = FEMNativeFirstFont(FEMNativeAttrOr(st, "font-family", "Meiryo"))
            sh.TextFrame2.TextRange.Font.size = CSng(FEMNativeNum(st, "font-size", 12#))
    End Select
    If tag <> "text" Then
        nm = FEMNativeName(): sh.name = nm: names.Add nm: registered = True
    End If
    phase = "metadata/style"
    sh.AlternativeText = n.text
    FEMNativeApplyStyle sh, st, tag = "text"
    Exit Sub
Failed:
    errNo = Err.number: errText = Err.description
    On Error Resume Next
    If Not sh Is Nothing Then sh.Delete
    If registered Then names.REMOVE names.count
    On Error GoTo 0
    Err.Raise errNo, "FEMNativeFigure", tag & " (" & phase & "): " & errText & " / " & left$(n.Xml, 240)
End Sub

Private Function FEMNativePolyline(ByVal ws As Worksheet, ByRef pts As Variant) As shape
    Dim builder As FreeformBuilder, i As Long
    Set builder = ws.Shapes.BuildFreeform(msoEditingCorner, CSng(pts(1, 1)), CSng(pts(1, 2)))
    For i = 2 To UBound(pts, 1)
        builder.AddNodes msoSegmentLine, msoEditingCorner, CSng(pts(i, 1)), CSng(pts(i, 2))
    Next i
    Set FEMNativePolyline = builder.ConvertToShape
End Function

Private Sub FEMNativeApplyStyle(ByVal sh As shape, ByVal st As Object, ByVal isText As Boolean)
    Dim c As Long, sw As Double, fill As String, stroke As String
    fill = LCase$(FEMNativeAttrOr(st, "fill", "black")): stroke = LCase$(FEMNativeAttrOr(st, "stroke", "none"))
    If isText Then
        c = FEMNativeColor(fill): sh.TextFrame2.TextRange.Font.fill.ForeColor.RGB = c
        sh.fill.Visible = 0: sh.line.Visible = 0
    Else
        If sh.Type <> msoLine Then
            If fill = "none" Then
                sh.fill.Visible = msoFalse
            Else
                sh.fill.ForeColor.RGB = FEMNativeColor(fill): sh.fill.Visible = msoTrue
            End If
        End If
        If stroke = "none" Then sh.line.Visible = 0 Else sh.line.ForeColor.RGB = FEMNativeColor(stroke): sh.line.Visible = -1
        sw = FEMNativeNum(st, "stroke-width", 1#): If sw > 0# Then sh.line.weight = CSng(sw)
        If Len(Trim$(FEMNativeAttrOr(st, "stroke-dasharray", ""))) > 0 And LCase$(Trim$(FEMNativeAttrOr(st, "stroke-dasharray", ""))) <> "none" Then sh.line.DashStyle = 4
    End If
End Sub

Private Function FEMNativeStyle(ByVal n As Object, ByVal parent As Object) As Object
    Dim d As Object, k As Variant, v As String, p As Object
    Set d = CreateObject("Scripting.Dictionary")
    If Not parent Is Nothing Then
        For Each k In parent.keys
            d(k) = parent(k)
        Next k
    End If
    For Each k In Array("fill", "stroke", "stroke-width", "stroke-dasharray", "font-family", "font-size")
        v = FEMNativeAttr(n, CStr(k)): If Len(v) > 0 Then d(CStr(k)) = v
    Next k
    v = FEMNativeAttr(n, "style")
    If Len(v) > 0 Then FEMNativeParseStyle d, v
    Set FEMNativeStyle = d
End Function

Private Sub FEMNativeParseStyle(ByVal d As Object, ByVal s As String)
    Dim a As Variant, q As Variant, i As Long
    For Each a In Split(s, ";")
        q = Split(CStr(a), ":"): If UBound(q) >= 1 Then d(LCase$(Trim$(q(0)))) = Trim$(q(1))
    Next a
End Sub

Private Function FEMNativePoints(ByVal s As String, ByVal closed As Boolean, ByVal ox As Double, ByVal oy As Double) As Variant
    Dim q As Variant, a As Variant, out() As Single, n As Long, i As Long, x As String
    s = Replace$(Replace$(s, ",", " "), vbTab, " "): q = Split(Application.Trim(s), " ")
    ReDim out(1 To (UBound(q) + 1) \ 2 + IIf(closed, 1, 0), 1 To 2)
    For i = 0 To UBound(q) Step 2: out(n + 1, 1) = CSng(ox + val(q(i))): out(n + 1, 2) = CSng(oy + val(q(i + 1))): n = n + 1: Next i
    If closed Then out(n + 1, 1) = out(1, 1): out(n + 1, 2) = out(1, 2)
    FEMNativePoints = out
End Function

Private Function FEMNativePathPoints(ByVal s As String, ByVal ox As Double, ByVal oy As Double) As Variant
    Dim t As Variant, out() As Single, n As Long, i As Long, closed As Boolean
    Dim numericToken As Object, last As Long
    s = Replace$(Replace$(Replace$(s, "M", " M "), "L", " L "), "Z", " Z ")
    t = Split(Application.Trim(s), " "): last = UBound(t)
    If last < 5 Then GoTo InvalidPath
    If t(0) <> "M" Then GoTo InvalidPath
    closed = (t(last) = "Z")
    If closed Then last = last - 1
    If (last + 1) Mod 3 <> 0 Then GoTo InvalidPath
    Set numericToken = CreateObject("VBScript.RegExp")
    numericToken.Pattern = "^[+-]?([0-9]+([.][0-9]*)?|[.][0-9]+)([eE][+-]?[0-9]+)?$"
    ReDim out(1 To (last + 1) \ 3 + IIf(closed, 1, 0), 1 To 2)
    For i = 0 To last Step 3
        If i > 0 And t(i) <> "L" Then GoTo InvalidPath
        If Not numericToken.Test(t(i + 1)) Or Not numericToken.Test(t(i + 2)) Then GoTo InvalidPath
        n = n + 1
        out(n, 1) = CSng(ox + val(t(i + 1))): out(n, 2) = CSng(oy + val(t(i + 2)))
    Next i
    If closed Then out(n + 1, 1) = out(1, 1): out(n + 1, 2) = out(1, 2)
    FEMNativePathPoints = out
    Exit Function
InvalidPath:
    Err.Raise vbObjectError + 3814, "FEMNativeFigure", "pathはM/L座標と末尾Zだけに対応しています。"
End Function

Private Function FEMNativeNamesArray(ByVal c As Collection) As Variant
    Dim a() As Variant, i As Long: ReDim a(1 To c.count)
    For i = 1 To c.count: a(i) = CStr(c(i)): Next i: FEMNativeNamesArray = a
End Function
Private Function FEMNativeName() As String
    Static n As Long
    n = n + 1
    FEMNativeName = "FEMNative_" & CStr(n) & "_" & CStr(CLng(Timer * 100#))
End Function
Private Function FEMNativeLocalName(ByVal n As Object) As String
    FEMNativeLocalName = n.baseName
    If Len(FEMNativeLocalName) = 0 Then FEMNativeLocalName = n.nodeName
End Function
Private Function FEMNativeAttr(ByVal n As Object, ByVal k As String) As String
    On Error Resume Next
    FEMNativeAttr = CStr(n.getAttribute(k))
    On Error GoTo 0
End Function
Private Function FEMNativeAttrOr(ByVal d As Object, ByVal k As String, ByVal fallback As String) As String
    If d.Exists(k) Then FEMNativeAttrOr = CStr(d(k)) Else FEMNativeAttrOr = fallback
End Function
Private Function FEMNativeNum(ByVal n As Variant, ByVal k As String, ByVal fallback As Double) As Double
    Dim s As String
    If IsObject(n) Then
        If TypeName(n) = "Dictionary" Then
            If n.Exists(k) Then s = CStr(n(k))
        Else
            s = FEMNativeAttr(n, k)
        End If
    End If
    If Len(s) = 0 Then FEMNativeNum = fallback Else FEMNativeNum = val(s)
End Function
Private Function FEMNativeText(ByVal n As Object) As String
    Dim q As Object
    For Each q In n.ChildNodes
        If q.NodeType = 3 Then FEMNativeText = FEMNativeText & q.NodeValue
    Next q
End Function
Private Function FEMNativeFirstFont(ByVal s As String) As String
    Dim a As Variant
    a = Split(s, ",")
    FEMNativeFirstFont = Trim$(CStr(a(0)))
    If Len(FEMNativeFirstFont) = 0 Then FEMNativeFirstFont = "Meiryo"
End Function
Private Function FEMNativeColor(ByVal s As String) As Long
    s = LCase$(Trim$(s))
    If s = "white" Then
        FEMNativeColor = RGB(255, 255, 255)
    ElseIf s = "black" Or s = "none" Or Len(s) = 0 Then
        FEMNativeColor = RGB(0, 0, 0)
    ElseIf left$(s, 1) = "#" And Len(s) >= 7 Then
        FEMNativeColor = RGB(val("&H" & mid$(s, 2, 2)), val("&H" & mid$(s, 4, 2)), val("&H" & mid$(s, 6, 2)))
    Else
        Err.Raise vbObjectError + 3815, "FEMNativeFigure", "色指定が不正です: " & s
    End If
End Function


Private Function LargeFigure(ByVal ws As Worksheet, ByVal root As Object, ByVal w As Double, ByVal h As Double) As Shape
    Dim dc As LongPtr, emf As LongPtr, path As String, files As Object
    Dim out As Shape, code As Long, msg As String, owned As Boolean
    On Error GoTo Failed
    Set files = CreateObject("Scripting.FileSystemObject")
    path = files.BuildPath(files.GetSpecialFolder(2).Path, files.GetTempName & ".emf")
    If files.FileExists(path) Then Err.Raise 58
    dc = FigCreate(0, StrPtr(path), 0, 0)
    If dc = 0 Then Err.Raise 75
    owned = True
    If FigBackground(dc, 1) = 0 Or FigAlign(dc, 24) = -1 Then Err.Raise 5
    If FigSelect(dc, FigStock(8)) = 0 Then Err.Raise 5
    If FigRect(dc, 0, 0, CLng(w * FigScale), CLng(h * FigScale)) = 0 Then Err.Raise 5
    PaintGroup dc, root, Nothing, w
    emf = FigClose(dc): dc = 0
    If emf = 0 Then Err.Raise 5
    Set out = ws.Shapes.AddPicture(path, msoFalse, msoTrue, 10, 10, CSng(w), CSng(h))
    Set LargeFigure = out
Finish:
    On Error Resume Next
    If dc <> 0 Then emf = FigClose(dc)
    If emf <> 0 Then FigRelease emf
    If owned Then files.DeleteFile path
    On Error GoTo 0
    If code <> 0 Then Err.Raise code, "LargeFigure", "大規模図を作成できません。" & msg & " 解析のみの場合は P0_RunAnalysis を使用できます。"
    Exit Function
Failed:
    code = Err.Number: msg = Err.Description
    Resume Finish
End Function

Private Sub PaintGroup(ByVal dc As LongPtr, ByVal parent As Object, ByVal inherited As Object, ByVal w As Double)
    Dim n As Object, tag As String
    For Each n In parent.ChildNodes
        If n.NodeType = 1 Then
            tag = LCase$(FEMNativeLocalName(n))
            Select Case tag
                Case "g": PaintGroup dc, n, FEMNativeStyle(n, inherited), w
                Case "title", "desc", "metadata"
                Case "rect", "line", "path", "polygon", "polyline", "text"
                    PaintItem dc, n, tag, FEMNativeStyle(n, inherited), w
                Case Else: Err.Raise 5, , "未対応のSVG要素 " & tag
            End Select
        End If
    Next n
End Sub

Private Sub PaintItem(ByVal dc As LongPtr, ByVal n As Object, ByVal tag As String, ByVal st As Object, ByVal w As Double)
    Dim extent(0 To 1) As Long, fontHeight As Long, available As Long
    Dim pen As LongPtr, brush As LongPtr, font As LongPtr, prevPen As LongPtr, prevBrush As LongPtr, prevFont As LongPtr
    Dim stroke As String, fill As String, face As String, txt As String, pts As Variant
    Dim xy() As Long, x As Long, y As Long, i As Long, size As Long, ok As Long, code As Long, msg As String
    On Error GoTo Failed
    If tag = "rect" And FEMNativeAttr(n, "width") = "100%" Then Exit Sub
    fill = LCase$(FEMNativeAttrOr(st, "fill", "black"))
    If tag = "text" Or tag = "rect" Then
        x = CLng(FigScale * FEMNativeNum(n, "x", 0#)): y = CLng(FigScale * FEMNativeNum(n, "y", 0#))
    End If
    If tag = "text" Then
        face = FEMNativeFirstFont(FEMNativeAttrOr(st, "font-family", "Meiryo"))
        fontHeight = CLng(FigScale * FEMNativeNum(st, "font-size", 12#))
        font = FigFont(-fontHeight, 0, 0, 0, 400, 0, 0, 0, 1, 0, 0, 0, 0, StrPtr(face))
        If font = 0 Then Err.Raise 7
        prevFont = FigSelect(dc, font)
        If prevFont = 0 Or FigTextColor(dc, FEMNativeColor(fill)) = -1 Then Err.Raise 5
        txt = FEMNativeText(n)
        ' Avoid expanding EMF bounds with a long mesh quality caption.
        available = CLng(FigScale * (w - 6#)) - x
        If Len(txt) > 10 And available > 0 Then
            If FigMeasure(dc, StrPtr(txt), Len(txt), extent(0)) = 0 Then Err.Raise 5
            If extent(0) > available Then
                FigSelect dc, prevFont: FigDelete font
                fontHeight = Fix(fontHeight * CDbl(available) / extent(0))
                If fontHeight < 1 Then fontHeight = 1
                font = FigFont(-fontHeight, 0, 0, 0, 400, 0, 0, 0, 1, 0, 0, 0, 0, StrPtr(face))
                If font = 0 Then Err.Raise 7
                If FigSelect(dc, font) = 0 Then Err.Raise 5
            End If
        End If
        ok = FigText(dc, x, y, StrPtr(txt), Len(txt))
    Else
        stroke = LCase$(FEMNativeAttrOr(st, "stroke", "none"))
        If stroke = "none" Then
            prevPen = FigSelect(dc, FigStock(8))
        Else
            If FEMNativeAttrOr(st, "stroke-dasharray", "none") <> "none" Then
                pen = FigPen(1, 1, FEMNativeColor(stroke))
            Else
                pen = FigPen(0, CLng(FigScale * FEMNativeNum(st, "stroke-width", 1#)), FEMNativeColor(stroke))
            End If
            If pen = 0 Then Err.Raise 7
            prevPen = FigSelect(dc, pen)
        End If
        If fill = "none" Then
            prevBrush = FigSelect(dc, FigStock(5))
        Else
            brush = FigBrush(FEMNativeColor(fill))
            If brush = 0 Then Err.Raise 7
            prevBrush = FigSelect(dc, brush)
        End If
        If prevPen = 0 Or prevBrush = 0 Then Err.Raise 5
        Select Case tag
            Case "rect"
                ok = FigRect(dc, x, y, x + CLng(FigScale * FEMNativeNum(n, "width", 0#)), y + CLng(FigScale * FEMNativeNum(n, "height", 0#)))
            Case "line"
                ReDim xy(0 To 3)
                xy(0) = CLng(FigScale * FEMNativeNum(n, "x1", 0#)): xy(1) = CLng(FigScale * FEMNativeNum(n, "y1", 0#))
                xy(2) = CLng(FigScale * FEMNativeNum(n, "x2", 0#)): xy(3) = CLng(FigScale * FEMNativeNum(n, "y2", 0#))
                ok = FigLine(dc, xy(0), 2)
            Case Else
                If tag = "path" Then
                    pts = FEMNativePathPoints(FEMNativeAttr(n, "d"), 0#, 0#)
                Else
                    pts = FEMNativePoints(FEMNativeAttr(n, "points"), False, 0#, 0#)
                End If
                size = UBound(pts, 1)
                ReDim xy(0 To 2 * size - 1)
                For i = 1 To size
                    xy(2 * i - 2) = CLng(FigScale * pts(i, 1)): xy(2 * i - 1) = CLng(FigScale * pts(i, 2))
                Next i
                If tag = "polygon" Or (tag = "path" And fill <> "none") Then
                    ok = FigPolygon(dc, xy(0), size)
                Else
                    ok = FigLine(dc, xy(0), size)
                End If
        End Select
    End If
    If ok = 0 Then Err.Raise 5
Finish:
    On Error Resume Next
    If prevFont <> 0 Then FigSelect dc, prevFont
    If prevPen <> 0 Then FigSelect dc, prevPen
    If prevBrush <> 0 Then FigSelect dc, prevBrush
    If pen <> 0 Then FigDelete pen
    If brush <> 0 Then FigDelete brush
    If font <> 0 Then FigDelete font
    On Error GoTo 0
    If code <> 0 Then Err.Raise code, "PaintItem", msg
    Exit Sub
Failed:
    code = Err.Number: msg = Err.Description
    Resume Finish
End Sub
