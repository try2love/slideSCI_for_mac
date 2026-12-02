Attribute VB_Name = "SciImaging"
Option Explicit

Private Function ContentPicture(ByVal item As Shape) As Shape
    Dim child As Shape
    If SciIsPicture(item) Then
        Set ContentPicture = item
    ElseIf item.Type = msoGroup And item.Tags("SLIDESCI_SCALE_GROUP") = "1" Then
        For Each child In item.GroupItems
            If SciIsPicture(child) Then Set ContentPicture = child: Exit Function
        Next
    End If
    If ContentPicture Is Nothing Then SciFail "请选择图片或 SlideSCI 的比例尺组合。"
End Function

Private Function ExportView(ByVal pic As Shape) As String
    Dim dup As Shape, path As String, detail As String, exportScale As Double
    On Error GoTo Failed
    If pic.Child = msoTrue Then
        pic.Copy
        Set dup = SciSlide.Shapes.Paste.Item(1)
    Else
        Set dup = pic.Duplicate.Item(1)
    End If
    dup.Rotation = 0
    path = SciTemp() & "/view-" & pic.Id & ".png"
    exportScale = SciMin(3, 3072 / SciMax(pic.Width, pic.Height))
    dup.Export path, ppShapeFormatPNG, CLng(ActivePresentation.PageSetup.SlideWidth * exportScale), CLng(ActivePresentation.PageSetup.SlideHeight * exportScale)
    dup.Delete: ExportView = path
    Exit Function
Failed:
    detail = Err.Description
    On Error Resume Next
    If Not dup Is Nothing Then dup.Delete
    On Error GoTo 0
    SciFail detail
End Function

Public Sub SciImagingAction(ByVal action As String)
    Dim selected As Collection, item As Shape, pic As Shape, page As Slide, pics As New Collection
    Set selected = SciShapes(): Set page = SciSlide()
    If action = "createZoomImageButton" Then ZoomPicture selected, page: Exit Sub
    For Each item In selected
        Set pic = ContentPicture(item): pics.Add pic
    Next
    Select Case action
        Case "scaleBarButton"
            For Each item In selected
                DrawScaleBar page, item
            Next
        Case "pseudoColorButton": ApplyColors page, pics, selected
        Case "mergeChannelsButton": MergePictures page, pics
    End Select
End Sub

Private Function FieldOfView(ByVal pic As Shape, ByVal visible As Boolean) As Variant
    Dim w As Double, h As Double, a As Variant, pw As Double, ph As Double
    w = Val(pic.Tags("SLIDESCI_FOV_WIDTH")): h = Val(pic.Tags("SLIDESCI_FOV_HEIGHT"))
    If w = 0 And h = 0 And InStr(pic.AlternativeText, "FOV（SlideSCI）：") > 0 Then
        a = Split(SciNative("readFov", pic.AlternativeText), vbTab): w = Val(a(0)): h = Val(a(1))
    End If
    If visible And (w > 0 Or h > 0) And pic.Tags("SLIDESCI_FOV_VISIBLE") <> "1" Then
        pw = pic.PictureFormat.Crop.PictureWidth: ph = pic.PictureFormat.Crop.PictureHeight
        If pw > 0 Then w = w * pic.Width / pw
        If ph > 0 Then h = h * pic.Height / ph
    End If
    FieldOfView = Array(w, h)
End Function

Private Sub StoreFov(ByVal pic As Shape, ByVal w As Double, ByVal h As Double, Optional ByVal config As String = "")
    pic.Tags.Add "SLIDESCI_FOV_WIDTH", SciNum(w): pic.Tags.Add "SLIDESCI_FOV_HEIGHT", SciNum(h)
    pic.AlternativeText = SciNative("writeMetadata", pic.AlternativeText, SciNum(w), SciNum(h), config)
End Sub

Private Sub ApplyColors(ByVal page As Slide, ByVal pics As Collection, ByVal owners As Collection)
    Dim values As New Collection, replacements As New Collection, item As Shape, sh As Shape, args As Variant
    Dim i As Long, peak As String, answer As String, color As String, keep As String, same As String, right As Double, left As Double
    left = pics(1).Left: right = left: keep = "0": same = "0"
    For Each item In pics
        right = SciMax(right, item.Left + item.Width): left = SciMin(left, item.Left)
        peak = item.Tags("SLIDESCI_LUT_PEAK"): If peak = "" Then peak = "255"
        answer = SciNative("color", ExportView(item), peak, CStr(i), color, keep, same)
        If answer = "" Then Exit Sub
        values.Add answer: args = Split(answer, vbTab): keep = args(2): same = args(3)
        If same = "1" Then color = args(1) Else color = ""
        i = i + 1
    Next
    Dim detail As String, j As Long, origName As String, z As Long
    On Error GoTo Failed
    For i = 1 To pics.Count
        Set item = pics(i): args = Split(values(i), vbTab)
        Dim x As Double
        x = item.Left: If args(2) = "1" Then x = x + right - left + 18
        Set sh = page.Shapes.AddPicture(SciDecode(args(0)), msoFalse, msoTrue, x, item.Top, item.Width, item.Height)
        replacements.Add sh
        sh.Rotation = item.Rotation: sh.AlternativeText = item.AlternativeText
        For j = 1 To item.Tags.Count
            sh.Tags.Add item.Tags.Name(j), item.Tags.Value(j)
        Next
        sh.Tags.Add "SLIDESCI_LUT_PEAK", args(4): sh.Tags.Add "SLIDESCI_LUT", args(1)
        Dim rgbHex As String, field As Variant
        rgbHex = Replace(args(1), "#", "")
        sh.Tags.Add "SLIDESCI_PSEUDO_COLOR", CStr(CLng("&HFF" & rgbHex))
        field = FieldOfView(item, True)
        If field(0) > 0 Or field(1) > 0 Then
            sh.Tags.Add "SLIDESCI_FOV_VISIBLE", "1"
            StoreFov sh, field(0), field(1)
        End If
        sh.Name = item.Name & "_伪彩"
        If owners(i).Type = msoGroup Then
            Set sh = IncludeAnnotations(page, owners(i), item, sh)
            replacements.Remove replacements.Count: replacements.Add sh
        End If
        If args(2) <> "1" Then
            z = owners(i).ZOrderPosition + 1
            Do While sh.ZOrderPosition > z
                sh.ZOrder msoSendBackward
            Loop
        End If
    Next
    On Error GoTo 0
    For i = 1 To pics.Count
        args = Split(values(i), vbTab)
        If args(2) <> "1" Then origName = owners(i).Name: owners(i).Delete: replacements(i).Name = origName
    Next
    SciSelect replacements
    Exit Sub
Failed:
    detail = Err.Description
    For Each sh In replacements
        sh.Delete
    Next
    SciFail detail
End Sub

Private Function IncludeAnnotations(ByVal page As Slide, ByVal original As Shape, ByVal oldPic As Shape, ByVal newPic As Shape) As Shape
    Dim clone As Shape, children As ShapeRange, part As Shape, extras As New Collection, remove As Shape
    Dim x As Double, y As Double, names() As Variant, i As Long, detail As String
    x = newPic.Left - oldPic.Left: y = newPic.Top - oldPic.Top
    On Error GoTo Failed
    Set clone = original.Duplicate.Item(1)
    clone.Left = original.Left + x: clone.Top = original.Top + y
    Set children = clone.Ungroup
    Set clone = Nothing
    For Each part In children
        If SciIsPicture(part) And remove Is Nothing Then
            Set remove = part
        Else
            extras.Add part
            part.Tags.Add "SLIDESCI_BAR_FOR", CStr(newPic.Id)
            part.Tags.Add "SLIDESCI_SCALE_ANNOTATION", CStr(newPic.Id)
        End If
    Next
    If remove Is Nothing Or extras.Count = 0 Then SciFail "无法读取此图片组的比例尺。"
    remove.Delete: Set remove = Nothing
    ReDim names(0 To extras.Count): names(0) = newPic.Name
    For i = 1 To extras.Count
        names(i) = extras(i).Name
    Next
    Set clone = page.Shapes.Range(names).Group
    clone.Tags.Add "SLIDESCI_SCALE_GROUP", "1": clone.Name = original.Name & "_伪彩"
    Set IncludeAnnotations = clone
    Exit Function
Failed:
    detail = Err.Description
    On Error Resume Next
    If Not clone Is Nothing Then clone.Delete
    If Not remove Is Nothing Then remove.Delete
    For Each part In extras
        part.Delete
    Next
    On Error GoTo 0
    SciFail detail
End Function

Private Sub MergePictures(ByVal page As Slide, ByVal pics As Collection)
    If pics.Count < 2 Or pics.Count > 7 Then SciFail "合并通道需要选中 2 至 7 张图片。"
    Dim first As Shape, item As Shape, x As Double, paths As String, merged As Shape
    Set first = pics(1): x = first.Left
    Dim ratio As Double, rotation As Double, field As Variant, fovW As Double, fovH As Double
    ratio = first.Width / first.Height
    For Each item In pics
        If Abs(item.Width / item.Height / ratio - 1) > 0.005 Then SciFail "各通道可见画面的宽高比必须一致。"
        rotation = Abs(item.Rotation - first.Rotation)
        If SciMin(rotation, 360 - rotation) > 0.01 Then SciFail "各通道的旋转角度必须一致。"
        field = FieldOfView(item, True)
        If fovW > 0 And field(0) > 0 Then
            If Abs(field(0) / fovW - 1) > 0.005 Then SciFail "各通道可见视野的物理宽度不一致。"
        End If
        If fovH > 0 And field(1) > 0 Then
            If Abs(field(1) / fovH - 1) > 0.005 Then SciFail "各通道可见视野的物理高度不一致。"
        End If
        If field(0) > 0 Then fovW = field(0)
        If field(1) > 0 Then fovH = field(1)
        If paths <> "" Then paths = paths & vbLf
        paths = paths & ExportView(item)
        x = SciMax(x, item.Left + item.Width)
    Next
    Dim path As String
    path = SciNative("mergeList", SciTemp() & "/merged.png", paths)
    Set merged = page.Shapes.AddPicture(path, msoFalse, msoTrue, x + 18, first.Top, first.Width, first.Height)
    If fovW > 0 Or fovH > 0 Then StoreFov merged, fovW, fovH
    merged.Tags.Add "SLIDESCI_FOV_VISIBLE", "1"
    merged.Name = "合并通道_" & pics.Count & "通道": merged.Rotation = first.Rotation: merged.Select
End Sub

Private Function ColorValue(ByVal hex As String) As Long
    hex = Replace(hex, "#", "")
    ColorValue = RGB(CLng("&H" & Mid$(hex, 1, 2)), CLng("&H" & Mid$(hex, 3, 2)), CLng("&H" & Mid$(hex, 5, 2)))
End Function

Private Sub DrawScaleBar(ByVal page As Slide, ByVal reference As Shape)
    Dim pic As Shape, config As String, a As Variant, fov As Double, length As Double, thickness As Double, fs As Double
    Dim vert As Boolean, corner As Long, x As Double, y As Double, w As Double, h As Double, margin As Double
    Set pic = ContentPicture(reference)
    If Abs(pic.Rotation) > 0.01 Or Abs(reference.Rotation) > 0.01 Then SciFail "请先将图片旋转设为零，再编辑比例尺。"
    Dim fovPair As Variant
    fovPair = FieldOfView(pic, False)
    config = pic.Tags("SLIDESCI_SCALE_OPTIONS")
    If config = "" And InStr(pic.AlternativeText, "（SlideSCI）：") > 0 Then config = SciNative("readScale", pic.AlternativeText, SciNum(fovPair(0)), SciNum(fovPair(1)))
    If config = "" Then config = SciNum(fovPair(0)) & "|" & SciNum(fovPair(1)) & "|50|0|0|3|3|14|FFFFFF|1|1|1"
    Dim uncroppedW As Double, uncroppedH As Double
    uncroppedW = pic.PictureFormat.Crop.PictureWidth: uncroppedH = pic.PictureFormat.Crop.PictureHeight
    If uncroppedW <= 0 Then uncroppedW = pic.Width
    If uncroppedH <= 0 Then uncroppedH = pic.Height
    config = SciNative("scaleBar", config, ExportView(pic), SciNum(pic.Width), SciNum(pic.Height), SciNum(uncroppedW), SciNum(uncroppedH))
    If config = "" Then Exit Sub
    a = Split(config, "|"): vert = (a(4) = "1"): corner = CLng(a(5)): thickness = Val(a(6)): fs = Val(a(7))
    Dim fullSize As Double, factor As Double, units As Variant, unitLabel As String, unitFactors As Variant
    units = Array("μm", "nm", "mm", "cm", "m", "in"): unitLabel = units(CInt(a(3)))
    unitFactors = Array(1#, 0.001, 1000#, 10000#, 1000000#, 25400#): factor = unitFactors(CInt(a(3)))
    If vert Then
        fov = Val(a(1)): fullSize = pic.PictureFormat.Crop.PictureHeight
        If fullSize <= 0 Then fullSize = pic.Height
    Else
        fov = Val(a(0)): fullSize = pic.PictureFormat.Crop.PictureWidth
        If fullSize <= 0 Then fullSize = pic.Width
    End If
    If pic.Tags("SLIDESCI_FOV_VISIBLE") = "1" Then fullSize = IIf(vert, pic.Height, pic.Width)
    If fov > 0 Then length = Val(a(2)) * factor * fullSize / fov
    If vert Then w = thickness: h = length Else w = length: h = thickness
    margin = SciMin(8, SciMin(pic.Width, pic.Height) * 0.04)
    If w + 2 * margin > pic.Width Or h + 2 * margin > pic.Height Then SciFail "比例尺超出图片范围，请减小长度或厚度。"
    x = pic.Left + margin: y = pic.Top + margin
    If corner >= 2 Then x = pic.Left + pic.Width - margin - w
    If corner Mod 2 = 1 Then y = pic.Top + pic.Height - margin - h
    Dim bar As Shape, label As Shape, group As Shape, names As Variant, assoc As String, old As New Collection, other As Shape, detail As String
    assoc = CStr(pic.Id)
    On Error GoTo Failed
    If length > 0 Then
        Set bar = page.Shapes.AddShape(msoShapeRectangle, x, y, w, h)
        bar.Line.Visible = msoFalse: bar.Fill.Solid: bar.Fill.ForeColor.RGB = ColorValue(a(8))
        If a(9) = "1" Then
            Set label = page.Shapes.AddTextbox(msoTextOrientationHorizontal, x, y, 1, 1)
            With label.TextFrame
                .MarginLeft = 0: .MarginRight = 0: .MarginTop = 0: .MarginBottom = 0: .WordWrap = msoFalse: .AutoSize = ppAutoSizeShapeToFitText
                .TextRange.Text = a(2) & " " & unitLabel: .TextRange.Font.Size = fs
                .TextRange.Font.Bold = IIf(a(10) = "1", msoTrue, msoFalse): .TextRange.Font.Color.RGB = ColorValue(a(12))
            End With
            If vert Then
                If corner >= 2 Then label.Left = x - 3 - label.Width Else label.Left = x + w + 3
                If corner Mod 2 = 1 Then label.Top = y + h - label.Height
            Else
                If corner >= 2 Then label.Left = x + w - label.Width
                If corner Mod 2 = 1 Then label.Top = y - 3 - label.Height Else label.Top = y + h + 3
            End If
            If label.Left < pic.Left Or label.Top < pic.Top Or label.Left + label.Width > pic.Left + pic.Width Or label.Top + label.Height > pic.Top + pic.Height Then SciFail "文字超出图片范围，请减小字号。"
        End If
    End If
    Dim picName As String
    picName = pic.Name
    If reference.Type = msoGroup Then
        reference.Ungroup
        Set pic = page.Shapes(picName)
    End If
    For Each other In page.Shapes
        If other.Tags("SLIDESCI_BAR_FOR") = assoc Or other.Tags("SLIDESCI_SCALE_ANNOTATION") = assoc Then old.Add other
    Next
    StoreFov pic, Val(a(0)), Val(a(1)), config
    pic.Tags.Add "SLIDESCI_SCALE_OPTIONS", config: pic.Tags.Add "SLIDESCI_SCALE_CONTENT", "1"
    If Not bar Is Nothing Then
        bar.Tags.Add "SLIDESCI_BAR_FOR", assoc: bar.Tags.Add "SLIDESCI_SCALE_ANNOTATION", assoc
        If Not label Is Nothing Then label.Tags.Add "SLIDESCI_BAR_FOR", assoc: label.Tags.Add "SLIDESCI_SCALE_ANNOTATION", assoc
        If a(11) = "1" Then
            If label Is Nothing Then names = Array(pic.Name, bar.Name) Else names = Array(pic.Name, bar.Name, label.Name)
            Set group = page.Shapes.Range(names).Group
            group.Tags.Add "SLIDESCI_SCALE_GROUP", "1": group.Select
        End If
    End If
    For Each other In old
        other.Delete
    Next
    Exit Sub
Failed:
    detail = Err.Description
    On Error Resume Next
    If Not label Is Nothing Then label.Delete
    If Not bar Is Nothing Then bar.Delete
    On Error GoTo 0
    SciFail detail
End Sub

Private Sub ZoomPicture(ByVal items As Collection, ByVal page As Slide)
    Dim pic As Shape, item As Shape, marker As Shape, oldZoom As Shape, oldMarker As Shape, originalId As String
    For Each item In items
        If item.Tags("SLIDESCI_ZOOM_FOR") <> "" Then
            originalId = item.Tags("SLIDESCI_ZOOM_FOR")
            If item.Tags("SLIDESCI_ZOOM_ROLE") = "ZOOM" Then Set oldZoom = item
            If item.Tags("SLIDESCI_ZOOM_ROLE") = "REGION" Then Set oldMarker = item
        ElseIf SciIsPicture(item) Then
            Set pic = item
        ElseIf item.Type = msoAutoShape Then
            If item.AutoShapeType = msoShapeRectangle Then Set marker = item
        End If
    Next
    If pic Is Nothing And originalId <> "" Then
        For Each item In page.Shapes
            If CStr(item.Id) = originalId Then Set pic = item: Exit For
        Next
    End If
    If pic Is Nothing Then SciFail "请选择原图，或选中已生成的放大图或区域框。"
    If Abs(pic.Rotation) > 0.01 Then SciFail "请先将原图旋转设为零，再选择放大区域。"
    Dim id As String, region As String, place As String, weight As String, color As String, guides As String
    place = "0": weight = "1.5": color = "FF0000": guides = "0"
    If Not oldZoom Is Nothing Then id = oldZoom.Tags("SLIDESCI_ZOOM_ID")
    If Not oldMarker Is Nothing Then id = oldMarker.Tags("SLIDESCI_ZOOM_ID")
    If id = "" And marker Is Nothing Then
        Dim known As String, choice As String
        For Each item In page.Shapes
            If item.Tags("SLIDESCI_ZOOM_FOR") = CStr(pic.Id) And item.Tags("SLIDESCI_ZOOM_ROLE") = "ZOOM" Then
                If known <> "" Then known = known & ","
                known = known & item.Tags("SLIDESCI_ZOOM_ID")
            End If
        Next
        If known <> "" Then
            choice = SciNative("chooseZoom", known)
            If choice = "" Then Exit Sub
            If choice <> "new" Then id = choice
        End If
    End If
    If id <> "" Then
        For Each item In page.Shapes
            If item.Tags("SLIDESCI_ZOOM_ID") = id Then
                If item.Tags("SLIDESCI_ZOOM_ROLE") = "REGION" Then Set oldMarker = item
                If item.Tags("SLIDESCI_ZOOM_ROLE") = "ZOOM" Then Set oldZoom = item
            End If
        Next
        If Not oldMarker Is Nothing Then Set marker = oldMarker
        If Not oldZoom Is Nothing Then
            place = oldZoom.Tags("SLIDESCI_PLACE"): weight = oldZoom.Tags("SLIDESCI_WEIGHT")
            color = oldZoom.Tags("SLIDESCI_COLOR"): guides = oldZoom.Tags("SLIDESCI_GUIDES")
        End If
    End If
    If Not marker Is Nothing Then region = SciNum((marker.Left - pic.Left) / pic.Width) & "," & SciNum((marker.Top - pic.Top) / pic.Height) & "," & SciNum(marker.Width / pic.Width) & "," & SciNum(marker.Height / pic.Height)
    Dim answer As String, a As Variant, r As Variant, zoom As Shape, frame As Shape, links As New Collection, created As New Collection, detail As String
    answer = SciNative("zoom", ExportView(pic), region, place, weight, color, guides)
    If answer = "" Then Exit Sub
    a = Split(answer, vbTab): r = Split(a(1), ",")
    Dim x As Double, y As Double, w As Double, h As Double, px As Double, py As Double
    x = pic.Left + pic.Width * Val(r(0)): y = pic.Top + pic.Height * Val(r(1))
    w = pic.Width * Val(r(2)): h = pic.Height * Val(r(3))
    On Error GoTo Failed
    Set frame = page.Shapes.AddShape(msoShapeRectangle, x, y, w, h): created.Add frame
    frame.Fill.Visible = msoFalse: frame.Line.ForeColor.RGB = ColorValue(a(4)): frame.Line.Weight = Val(a(3)): frame.Line.DashStyle = msoLineDash
    px = pic.Left: py = pic.Top
    If a(2) = "0" Or a(2) = "1" Then
        w = pic.Height * w / h: h = pic.Height
        If a(2) = "0" Then px = px + pic.Width + 10 Else px = px - w - 10
    Else
        h = pic.Width * h / w: w = pic.Width
        If a(2) = "2" Then py = py - h - 10 Else py = py + pic.Height + 10
    End If
    If Not oldZoom Is Nothing Then
        If a(2) = place Then px = oldZoom.Left: py = oldZoom.Top: h = oldZoom.Height: w = h * frame.Width / frame.Height
    Else
        For Each item In page.Shapes
            If item.Tags("SLIDESCI_ZOOM_ROLE") = "ZOOM" And item.Tags("SLIDESCI_ZOOM_FOR") = CStr(pic.Id) And item.Tags("SLIDESCI_PLACE") = a(2) Then
                Select Case a(2)
                    Case "0": px = SciMax(px, item.Left + item.Width + 10)
                    Case "1": px = SciMin(px, item.Left - w - 10)
                    Case "2": py = SciMin(py, item.Top - h - 10)
                    Case "3": py = SciMax(py, item.Top + item.Height + 10)
                End Select
            End If
        Next
    End If
    Set zoom = page.Shapes.AddPicture(SciDecode(a(0)), msoFalse, msoTrue, px, py, w, h): created.Add zoom
    zoom.Line.Visible = msoTrue: zoom.Line.ForeColor.RGB = ColorValue(a(4)): zoom.Line.Weight = Val(a(3))
    zoom.Tags.Add "SLIDESCI_PLACE", a(2): zoom.Tags.Add "SLIDESCI_WEIGHT", a(3): zoom.Tags.Add "SLIDESCI_COLOR", a(4): zoom.Tags.Add "SLIDESCI_GUIDES", a(5)
    If a(5) = "1" Then
        Dim side As Long, l As Shape, x1 As Double, y1 As Double, x2 As Double, y2 As Double
        For side = 0 To 1
            If CInt(a(2)) < 2 Then
                x1 = frame.Left + IIf(a(2) = "0", frame.Width, 0): y1 = frame.Top + side * frame.Height
                x2 = px + IIf(a(2) = "1", w, 0): y2 = py + side * h
            Else
                x1 = frame.Left + side * frame.Width: y1 = frame.Top + IIf(a(2) = "3", frame.Height, 0)
                x2 = px + side * w: y2 = py + IIf(a(2) = "2", h, 0)
            End If
            Set l = page.Shapes.AddLine(x1, y1, x2, y2): created.Add l: l.Tags.Add "SLIDESCI_ZOOM_ROLE", "LINE"
            l.Line.ForeColor.RGB = ColorValue(a(4)): l.Line.Weight = Val(a(3)): l.Line.DashStyle = msoLineDash
        Next
    End If
    If id <> "" Then
        For Each item In page.Shapes
            If item.Tags("SLIDESCI_ZOOM_ID") = id Then links.Add item
        Next
    Else
        id = CStr(pic.Id) & "-" & CStr(frame.Id)
        If Not marker Is Nothing Then links.Add marker
    End If
    frame.Tags.Add "SLIDESCI_ZOOM_ROLE", "REGION": zoom.Tags.Add "SLIDESCI_ZOOM_ROLE", "ZOOM"
    For Each item In created
        item.Tags.Add "SLIDESCI_ZOOM_ID", id: item.Tags.Add "SLIDESCI_ZOOM_FOR", CStr(pic.Id)
    Next
    For Each item In links
        item.Delete
    Next
    zoom.Select
    Exit Sub
Failed:
    detail = Err.Description
    On Error Resume Next
    For Each item In created
        item.Delete
    Next
    On Error GoTo 0
    SciFail detail
End Sub
