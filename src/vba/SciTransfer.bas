Attribute VB_Name = "SciTransfer"
Option Explicit

Private positionX() As Double, positionY() As Double, positionCount As Long, positionAnchor As Long
Private relX() As Double, relY() As Double, relSources As Collection, relAnchor As Long, relOrder As Long
Private swapAnchor As Long, initialized As Boolean
Private copiedWidth As Double, copiedHeight As Double
Private cropValues(0 To 3) As Single, cropHeight As Single, cropOriginalHeight As Single
Private shapeMode As String, textMode As String, hasShape As Boolean, hasText As Boolean
Private fillEnabled As Long, fillColor As Long, fillAlpha As Single
Private lineEnabled As Long, lineColor As Long, lineAlpha As Single, lineWeight As Single, lineDash As Long
Private fontName As String, eastName As String, fontSize As Single, fontColor As Long
Private fontBold As Long, fontItalic As Long, fontUnderline As Long, fontShadow As Long, fontBase As Single
Private groupSources As Collection
Private styleDeck As Presentation
Private fullStyle As Shape

Public Sub SciCloseStyleCache()
    On Error Resume Next
    Set fullStyle = Nothing
    If Not styleDeck Is Nothing Then
        styleDeck.Saved = msoTrue
        styleDeck.Close
    End If
    Set styleDeck = Nothing
End Sub

Private Sub CopyFullStyle(ByVal source As Shape)
    Dim cachePage As Slide
    If styleDeck Is Nothing Then Set styleDeck = Presentations.Add(msoFalse)
    If fullStyle Is Nothing Then
        Set cachePage = styleDeck.Slides.Add(1, ppLayoutBlank)
        Set fullStyle = cachePage.Shapes.AddShape(msoShapeRectangle, 0, 0, 24, 24)
        fullStyle.TextFrame.TextRange.Text = "A"
    End If
    source.PickUp
    fullStyle.Apply
    styleDeck.Saved = msoTrue
End Sub

Private Function AnchorIndex(ByVal key As String, ByVal prefix As String, ByVal fallback As Long) As Long
    Dim names As Variant, i As Long, tail As String
    names = Split("TopLeft TopCenter TopRight MiddleLeft Center MiddleRight BottomLeft BottomCenter BottomRight")
    tail = Mid$(key, Len(prefix) + 1)
    AnchorIndex = fallback
    For i = 0 To 8
        If names(i) = tail Then AnchorIndex = i: Exit Function
    Next
End Function

Private Function XAt(ByVal item As Shape, ByVal a As Long) As Double
    XAt = item.Left + item.Width * (a Mod 3) / 2
End Function

Private Function YAt(ByVal item As Shape, ByVal a As Long) As Double
    YAt = item.Top + item.Height * (a \ 3) / 2
End Function

Private Sub MoveTo(ByVal item As Shape, ByVal a As Long, ByVal x As Double, ByVal y As Double)
    item.Left = x - item.Width * (a Mod 3) / 2
    item.Top = y - item.Height * (a \ 3) / 2
End Sub

Public Sub SciTransferAction(ByVal key As String)
    If Not initialized Then positionAnchor = 4: initialized = True
    Dim items As Collection, item As Shape, ref As Shape, i As Long
    Set items = SciShapes(): Set ref = items(1)
    Select Case True
        Case key Like "copyPos*"
            positionAnchor = AnchorIndex(key, "copyPos", positionAnchor)
            positionCount = items.Count
            ReDim positionX(1 To positionCount): ReDim positionY(1 To positionCount)
            For i = 1 To positionCount
                positionX(i) = XAt(items(i), positionAnchor): positionY(i) = YAt(items(i), positionAnchor)
            Next
        Case key = "pastePosition"
            If positionCount = 0 Then SciFail "请先复制位置。"
            For i = 1 To SciMin(positionCount, items.Count)
                MoveTo items(i), positionAnchor, positionX(i), positionY(i)
            Next
        Case key Like "swapPos*"
            If items.Count <> 2 Then SciFail "请选择两个对象以交换位置。"
            Dim x As Double, y As Double
            swapAnchor = AnchorIndex(key, "swapPos", swapAnchor)
            x = XAt(ref, swapAnchor): y = YAt(ref, swapAnchor)
            MoveTo ref, swapAnchor, XAt(items(2), swapAnchor), YAt(items(2), swapAnchor)
            MoveTo items(2), swapAnchor, x, y
        Case key Like "copyRelativePos*"
            If items.Count < 2 Then SciFail "请选择参考图和至少一个标注。"
            relAnchor = AnchorIndex(key, "copyRelativePos", relAnchor)
            relOrder = CLng(SciSetting("relativePositionOrderDropDown"))
            Set items = RelativeItems(items): Set ref = items(1): Set relSources = New Collection
            ReDim relX(1 To items.Count - 1): ReDim relY(1 To items.Count - 1)
            For i = 2 To items.Count
                relX(i - 1) = XAt(items(i), relAnchor) - XAt(ref, relAnchor)
                relY(i - 1) = YAt(items(i), relAnchor) - YAt(ref, relAnchor)
                relSources.Add items(i)
            Next
        Case key = "pasteRelativePosition": PasteRelative RelativeItems(items)
        Case key = "copyImgWidth": copiedWidth = ref.Width
        Case key = "copyImgHeight": copiedHeight = ref.Height
        Case key = "pasteImgWidth", key = "pasteImgHeight"
            If key = "pasteImgWidth" And copiedWidth <= 0 Then SciFail "请先复制宽度。"
            If key = "pasteImgHeight" And copiedHeight <= 0 Then SciFail "请先复制高度。"
            For Each item In items
                item.LockAspectRatio = msoTrue
                If key = "pasteImgWidth" Then item.Width = copiedWidth Else item.Height = copiedHeight
            Next
        Case key = "copyCrop"
            With ref.PictureFormat
                cropValues(0) = .CropLeft: cropValues(1) = .CropRight
                cropValues(2) = .CropTop: cropValues(3) = .CropBottom
            End With
            cropHeight = ref.Height: cropOriginalHeight = cropHeight + cropValues(2) + cropValues(3)
        Case key = "pasteCrop"
            If cropHeight <= 0 Then SciFail "请先复制图片裁剪。"
            For Each item In items
                If Not SciIsPicture(item) Then SciFail "粘贴裁剪需要选中图片。"
            Next
            For Each item In items
                x = item.Left: y = item.Top
                With item.PictureFormat
                    .CropLeft = 0: .CropRight = 0: .CropTop = 0: .CropBottom = 0
                    item.Height = cropOriginalHeight
                    .CropLeft = cropValues(0): .CropRight = cropValues(1): .CropTop = cropValues(2): .CropBottom = cropValues(3)
                End With
                item.Height = cropHeight: item.Left = x: item.Top = y
            Next
        Case key Like "copyShapeStyle*", key = "pasteShapeStyle": ShapeStyle key, items
        Case key Like "copyTextStyle*", key = "pasteTextStyle": TextStyle key, items
        Case key = "copyGroupStyle": Set groupSources = items
        Case key = "pasteGroupStyle": PasteGroup items
        Case Else: SciFail "无法识别功能区命令：" & key
    End Select
End Sub

Private Function RelativeItems(ByVal items As Collection) As Collection
    If relOrder = 2 Then Set RelativeItems = SciOrdered(items) Else Set RelativeItems = SciSort(items, relOrder = 1)
End Function

Private Sub PasteRelative(ByVal items As Collection)
    Dim added As New Collection, i As Long, item As Shape, page As Slide, detail As String
    If relSources Is Nothing Then SciFail "请先复制相对位置。"
    If items.Count - 1 > relSources.Count Then SciFail "所选标注数超过复制的数量。"
    Set page = SciSlide()
    On Error GoTo Failed
    For i = items.Count To relSources.Count
        relSources(i).Copy
        Set item = page.Shapes.Paste.Item(1)
        added.Add item: items.Add item
    Next
    On Error GoTo 0
    For i = 1 To relSources.Count
        MoveTo items(i + 1), relAnchor, XAt(items(1), relAnchor) + relX(i), YAt(items(1), relAnchor) + relY(i)
    Next
    Exit Sub
Failed:
    detail = Err.Description
    For Each item In added
        item.Delete
    Next
    SciFail "无法复制原标注，请检查源文稿是否仍打开。" & vbCr & detail
End Sub

Public Function SciIsPicture(ByVal item As Shape) As Boolean
    SciIsPicture = item.Type = msoPicture Or item.Type = msoLinkedPicture Or item.Type = msoGraphic
    If item.Type = msoPlaceholder Then SciIsPicture = (item.PlaceholderFormat.ContainedType = msoPicture Or item.PlaceholderFormat.ContainedType = msoLinkedPicture)
End Function

Private Sub ShapeStyle(ByVal key As String, ByVal items As Collection)
    Dim item As Shape
    If key <> "pasteShapeStyle" Then
        If Len(key) > Len("copyShapeStyle") Then shapeMode = Mid$(key, Len("copyShapeStyle") + 1)
        Set item = items(1)
        If shapeMode = "" Or shapeMode = "All" Then
            CopyFullStyle item
            hasShape = True
            Exit Sub
        End If
        With item.Fill
            fillEnabled = .Visible
            If fillEnabled Then fillColor = .ForeColor.RGB: fillAlpha = .Transparency
        End With
        With item.Line
            lineEnabled = .Visible
            If lineEnabled Then lineColor = .ForeColor.RGB: lineAlpha = .Transparency: lineWeight = .Weight: lineDash = .DashStyle
        End With
        hasShape = True: Exit Sub
    End If
    If Not hasShape Then SciFail "请先复制形状格式。"
    If shapeMode = "" Or shapeMode = "All" Then
        fullStyle.PickUp
        For Each item In items
            item.Apply
        Next
        Exit Sub
    End If
    For Each item In items
        If shapeMode <> "Line" Then
            With item.Fill
                If fillEnabled Then .Solid: .ForeColor.RGB = fillColor: .Transparency = fillAlpha
                .Visible = fillEnabled
            End With
        End If
        If shapeMode <> "Fill" Then
            With item.Line
                If lineEnabled Then .ForeColor.RGB = lineColor: .Transparency = lineAlpha: .Weight = lineWeight: .DashStyle = lineDash
                .Visible = lineEnabled
            End With
        End If
    Next
End Sub

Private Sub TextStyle(ByVal key As String, ByVal items As Collection)
    Dim ranges As New Collection, tr As TextRange, item As Shape
    If ActiveWindow.Selection.Type = ppSelectionText Then
        ranges.Add ActiveWindow.Selection.TextRange
    Else
        For Each item In items
            If item.HasTextFrame = msoTrue Then ranges.Add item.TextFrame.TextRange
        Next
    End If
    If ranges.Count = 0 Then SciFail "请选择文字或文本框。"
    If key <> "pasteTextStyle" Then
        If Len(key) > Len("copyTextStyle") Then textMode = Mid$(key, Len("copyTextStyle") + 1)
        Set tr = ranges(1)
        With tr.Characters(1, 1).Font
            fontName = .Name: eastName = .NameFarEast: fontSize = .Size: fontColor = .Color.RGB
            fontBold = .Bold: fontItalic = .Italic: fontUnderline = .Underline: fontBase = .BaselineOffset
        End With
        fontShadow = tr.Parent.Parent.TextFrame2.TextRange.Characters(tr.Start, 1).Font.Shadow.Visible
        hasText = True: Exit Sub
    End If
    If Not hasText Then SciFail "请先复制文字格式。"
    Dim allFontProperties As Boolean
    allFontProperties = textMode = "" Or textMode = "All"
    For Each tr In ranges
        With tr.Font
            If allFontProperties Or textMode = "Name" Then .Name = fontName: .NameFarEast = eastName
            If allFontProperties Or textMode = "Color" Then .Color.RGB = fontColor
            If allFontProperties Or textMode = "Size" Then .Size = fontSize
            If allFontProperties Or textMode = "Effect" Then .Bold = fontBold: .Italic = fontItalic: .Underline = fontUnderline: .BaselineOffset = fontBase
        End With
        If allFontProperties Or textMode = "Effect" Then tr.Parent.Parent.TextFrame2.TextRange.Characters(tr.Start, tr.Length).Font.Shadow.Visible = fontShadow
    Next
End Sub

Private Sub TextShapes(ByVal item As Shape, ByVal result As Collection)
    Dim child As Shape
    If item.Type = msoGroup Then
        For Each child In item.GroupItems
            TextShapes child, result
        Next
    ElseIf item.HasTextFrame = msoTrue Then
        If item.TextFrame.HasText Then result.Add item
    End If
End Sub

Private Sub PasteGroup(ByVal targets As Collection)
    If groupSources Is Nothing Then SciFail "请先复制组格式。"
    Dim page As Slide, source As Shape, copy As Shape, target As Shape, created As New Collection
    Dim oldText As New Collection, newText As New Collection, lines As New Collection, part As Variant, i As Long
    Dim x As Double, y As Double, sx As Double, sy As Double, detail As String
    Set page = SciSlide(): x = targets(1).Left: y = targets(1).Top
    For Each target In targets
        x = SciMin(x, target.Left): y = SciMin(y, target.Top)
        TextShapes target, oldText
    Next
    Set oldText = SciSort(oldText, True)
    For Each target In oldText
        For Each part In Split(target.TextFrame.TextRange.Text, vbCr)
            lines.Add CStr(part)
        Next
    Next
    On Error GoTo Failed
    sx = groupSources(1).Left: sy = groupSources(1).Top
    For Each source In groupSources
        sx = SciMin(sx, source.Left): sy = SciMin(sy, source.Top)
    Next
    For Each source In groupSources
        source.Copy: Set copy = page.Shapes.Paste.Item(1): created.Add copy
        copy.Left = x + source.Left - sx: copy.Top = y + source.Top - sy
        TextShapes copy, newText
    Next
    Set newText = SciSort(newText, True)
    If lines.Count > 0 And newText.Count = 0 Then SciFail "复制的组内没有可承接文字的文本框。"
    For i = 1 To newText.Count
        Dim value As String, j As Long
        value = ""
        If i <= lines.Count Then value = lines(i)
        If i = newText.Count Then
            For j = i + 1 To lines.Count
                value = value & vbCr & lines(j)
            Next
        End If
        newText(i).TextFrame.TextRange.Text = value
    Next
    On Error GoTo 0
    For Each target In targets
        target.Delete
    Next
    SciSelect created
    Exit Sub
Failed:
    detail = Err.Description
    For Each copy In created
        copy.Delete
    Next
    SciFail detail
End Sub
