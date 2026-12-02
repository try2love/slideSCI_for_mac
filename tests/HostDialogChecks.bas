Attribute VB_Name = "HostDialogChecks"
Option Explicit

' Compile with the production modules in a diagnostic-only project. The loader
' supplies fixed dialog replies at SciNative, while file/image operations run normally.
Private page As Slide, deck As Presentation
Private operation As String, response As String, fixtureDir As String
Private currentCommand As String, diagnosticPath As String, savedAsset As String
Private captured As Variant, settings As Collection

Public Function SciProbeNative(ByVal name As String, ByVal args As Variant, ByRef answer As String) As Boolean
    If name = operation Then
        captured = args
        answer = response
        SciProbeNative = True
    ElseIf name = "chooseZoom" Then
        answer = "new"
        SciProbeNative = True
    ElseIf name = "storeAsset" Then
        savedAsset = fixtureDir & "/asset.pptx"
        FileCopy CStr(args(0)) & "/asset.pptx", savedAsset
        FileCopy CStr(args(0)) & "/asset.png", fixtureDir & "/asset.png"
        SciProbeNative = True
    End If
End Function

Private Sub RestorePreferences()
    Dim entry As Variant, i As Long
    On Error Resume Next
    For i = settings.Count To 1 Step -1
        entry = settings(i)
        If entry(2) = "__SlideSCI_QA_missing__" Then
            DeleteSetting "SlideSCI Mac", entry(0), entry(1)
        Else
            SaveSetting "SlideSCI Mac", entry(0), entry(1), entry(2)
        End If
    Next
End Sub

Private Sub Expect(ByVal valid As Boolean, ByVal detail As String)
    If Not valid Then Err.Raise 51, "HostDialogChecks", detail
End Sub

Private Sub Near(ByVal actual As Double, ByVal expected As Double, ByVal detail As String)
    Expect Abs(actual - expected) < 0.2, detail & " actual=" & actual & " expected=" & expected
End Sub

Private Sub RunAction(ByVal command As String, ByVal dialog As String, ByVal reply As String)
    currentCommand = command
    operation = dialog
    response = reply
    SciRun command
    operation = ""
End Sub

Private Function Box(ByVal x As Single, ByVal y As Single) As Shape
    Set Box = page.Shapes.AddShape(msoShapeRectangle, x, y, 100, 60)
    Box.TextFrame.TextRange.Text = "文字"
    Box.TextFrame.TextRange.Font.Size = 20
End Function

Private Function Picture() As Shape
    Set Picture = page.Shapes.AddPicture(fixtureDir & "/gray.png", msoFalse, msoTrue, 60, 60, 240, 160)
    Picture.Tags.Add "SLIDESCI_FOV_WIDTH", "120"
    Picture.Tags.Add "SLIDESCI_FOV_HEIGHT", "80"
End Function

Public Function SciProbeValue(ByVal scenario As String, ByVal logPath As String, ByVal directory As String) As Long
    Dim item As Slide, output As Integer, number As Long, detail As String
    diagnosticPath = logPath: fixtureDir = directory: currentCommand = "setup": operation = ""
    Set settings = New Collection
    On Error GoTo Failed
    Set deck = Application.Presentations("SlideSCI-Mac-功能区实测-独立.pptx")
    deck.Windows(1).Activate
    deck.Windows(1).ViewType = ppViewNormal
    deck.Windows(1).Panes(2).Activate
    For Each item In deck.Slides
        If item.Name = "SlideSCI parameters " & scenario Then item.Delete: Exit For
    Next
    Set page = deck.Slides.Add(deck.Slides.Count + 1, ppLayoutBlank)
    page.Name = "SlideSCI parameters " & scenario
    deck.Windows(1).View.GotoSlide page.SlideIndex
    Select Case scenario
        Case "spacing": CheckSpacing
        Case "scale": CheckScale
        Case "scalebar": CheckScaleBar
        Case "zoom": CheckZoom
        Case "color": CheckColor
        Case "media": CheckMedia
        Case "library": CheckLibrary
        Case "content": CheckContent
        Case "assistant": CheckAssistant
        Case "export": CheckExport
        Case "settings": CheckSettings
        Case "originals": CheckOriginals
        Case Else: Err.Raise 5, , "Unknown scenario"
    End Select
    RestorePreferences
    SciCleanScratch
    deck.Save
    output = FreeFile
    Open diagnosticPath For Append As #output
    Print #output, "PASS parameters " & scenario
    Close #output
    SciProbeValue = 1
    Exit Function
Failed:
    number = Err.Number: detail = Err.Description
    On Error Resume Next
    RestorePreferences
    If Not page Is Nothing Then page.SlideShowTransition.Hidden = msoFalse
    SciCleanScratch
    output = FreeFile
    Open diagnosticPath For Append As #output
    Print #output, "FAIL parameters " & scenario & " at " & currentCommand & " error " & number & " " & detail
    Close #output
    SciProbeValue = -1
End Function

Private Sub CheckSpacing()
    Dim a As Shape, b As Shape, c As Shape, mode As Long
    Set a = Box(50, 50): Set b = Box(300, 200): Set c = Box(500, 400)
    For mode = 0 To 3
        a.Left = 50: a.Top = 50: b.Left = 300: b.Top = 200: c.Left = 500: c.Top = 400
        a.Select: DoEvents: b.Select msoFalse: DoEvents: c.Select msoFalse: DoEvents
        RunAction "setSpacingButton", "spacing", CStr(mode) & vbTab & "1"
        Near a.Left, 50, "spacing reference X": Near a.Top, 50, "spacing reference Y"
        Select Case mode
            Case 0: Near b.Left, 150 + 72 / 2.54, "horizontal gap"
            Case 1: Near b.Top, 110 + 72 / 2.54, "vertical gap"
            Case 2: Near b.Left, 275, "horizontal equal spacing": Near c.Left, 500, "horizontal endpoint"
            Case 3: Near b.Top, 225, "vertical equal spacing": Near c.Top, 400, "vertical endpoint"
        End Select
    Next
End Sub

Private Sub CheckSettings()
    Dim section As Variant, keys As Variant, values As Variant, command As String, i As Long
    For Each section In Array("Titles", "Labels")
        If section = "Titles" Then
            keys = Array("text", "font", "size", "distance", "center", "group")
            values = Array("图题验收", "Arial", "18", "4", "1", "0")
            command = "titleSettingsButton"
        Else
            keys = Array("template", "font", "size", "dx", "dy", "bold")
            values = Array("(a)", "Arial", "16", "-12", "-6", "1")
            command = "labelSettingsButton"
        End If
        For i = 0 To 5
            settings.Add Array(section, keys(i), GetSetting("SlideSCI Mac", section, keys(i), "__SlideSCI_QA_missing__"))
        Next
        RunAction command, CStr(section), Join(values, vbTab)
        For i = 0 To 5
            Expect GetSetting("SlideSCI Mac", section, keys(i), " ") = values(i), "saved setting " & section & "." & keys(i)
        Next
    Next
End Sub

Private Sub CheckOriginals()
    Dim pic As Shape
    Set pic = Picture()
    pic.AlternativeText = "原图路径：" & fixtureDir & "/gray.png"
    pic.Select
    RunAction "openPictureSourceLocationButton", "reveal", ""
    Expect captured(0) = fixtureDir & "/gray.png", "source location resolved"
    RunAction "exportOriginal", "exportOriginal", ""
    Expect CStr(captured(1)) = CStr(page.SlideIndex), "original export slide index"
    Expect CStr(captured(2)) = CStr(pic.Id), "original export shape id"
    Expect FileLen(CStr(captured(0))) > 0, "original export snapshot saved"
    FileCopy CStr(captured(0)), fixtureDir & "/original-snapshot.pptx"
    RunAction "copyOriginal", "copyOriginal", ""
    Expect CStr(captured(2)) = CStr(pic.Id), "copy original shape id"
    Expect page.Shapes.Count = 1, "original retained"
End Sub

Private Sub CheckScale()
    Dim a As Shape, b As Shape
    Set a = Box(50, 50): Set b = Box(250, 180)
    a.Select: b.Select msoFalse
    RunAction "scaleTogether", "scale", "200"
    Near a.Width, 200, "scaled width": Near a.Height, 120, "scaled height"
    Near b.Left, 450, "relative X scaling": Near b.Top, 310, "relative Y scaling"
    Near a.TextFrame.TextRange.Font.Size, 40, "text scales with shape"
    Near b.TextFrame.TextRange.Font.Size, 40, "second font scales"
End Sub

Private Sub CheckScaleBar()
    Dim pic As Shape, bar As Shape, label As Shape, group As Shape, item As Shape
    Dim lengths As Variant, unit As Long
    Set pic = Picture()
    lengths = Array("20", "20000", "0.02", "0.002", "0.00002", "0.0007874015748")
    For unit = 0 To 5
        pic.Select
        RunAction "scaleBarButton", "scaleBar", "120|80|" & lengths(unit) & "|" & unit & "|0|3|3|14|FFFFFF|0|1|0|FFFFFF"
        Expect page.Shapes.Count = 2, "prior scale bar replaced"
        For Each item In page.Shapes
            If item.Id <> pic.Id Then Set bar = item
        Next
        Near bar.Width, 40, "unit conversion": Near bar.Height, 3, "bar thickness"
        Near bar.Left + bar.Width, pic.Left + pic.Width - 6.4, "bar right margin"
    Next
    pic.Select
    RunAction "scaleBarButton", "scaleBar", "120|80|20|0|1|0|3|14|FFFFFF|1|1|1|FFFFFF"
    Set group = ActiveWindow.Selection.ShapeRange(1)
    Expect group.Type = msoGroup And page.Shapes.Count = 1, "editable scale group"
    For Each item In group.GroupItems
        If item.Type = msoAutoShape Then Set bar = item
        If item.Type = msoTextBox Then Set label = item
    Next
    Near bar.Height, 40, "vertical length"
    Expect label.TextFrame.TextRange.Text = "20 μm", "physical unit label"
    group.Select
    RunAction "scaleBarButton", "scaleBar", "120|80|10|0|0|3|3|14|FFFFFF|1|1|1|FFFFFF"
    Expect page.Shapes.Count = 1, "group updated without duplicate annotations"
End Sub

Private Sub CheckZoom()
    Dim pic As Shape, zoom As Shape, item As Shape, region As Shape, firstRight As Double
    Set pic = Picture(): pic.Select
    RunAction "createZoomImageButton", "zoom", fixtureDir & "/gray.png" & vbTab & "0.25,0.25,0.5,0.5" & vbTab & "0" & vbTab & "1.5" & vbTab & "FF0000" & vbTab & "1"
    Expect page.Shapes.Count = 5, "zoom frame picture and guides"
    Set zoom = ActiveWindow.Selection.ShapeRange(1)
    For Each item In page.Shapes
        If item.Tags("SLIDESCI_ZOOM_ROLE") = "REGION" Then Set region = item
    Next
    Near region.Left, 120, "region X": Near region.Top, 100, "region Y"
    Near region.Width, 120, "region width": Near region.Height, 80, "region height"
    Near zoom.Left, 310, "zoom right placement": Near zoom.Width, 240, "zoom aspect ratio"
    zoom.Left = 350: zoom.Select
    RunAction "createZoomImageButton", "zoom", fixtureDir & "/gray.png" & vbTab & "0.1,0.1,0.25,0.5" & vbTab & "0" & vbTab & "2" & vbTab & "00FF00" & vbTab & "1"
    Expect page.Shapes.Count = 5, "editing replaces prior zoom and guides"
    Set zoom = ActiveWindow.Selection.ShapeRange(1)
    Near zoom.Left, 350, "editing preserves zoom position"
    firstRight = zoom.Left + zoom.Width
    pic.Select
    RunAction "createZoomImageButton", "zoom", fixtureDir & "/gray.png" & vbTab & "0,0,0.5,0.5" & vbTab & "0" & vbTab & "1.5" & vbTab & "FF0000" & vbTab & "0"
    Expect page.Shapes.Count = 7, "second independent region"
    Expect ActiveWindow.Selection.ShapeRange(1).Left >= firstRight + 9.9, "second zoom avoids prior zoom"
End Sub

Private Sub CheckColor()
    Dim pic As Shape, result As Shape
    Set pic = Picture(): pic.AlternativeText = "原图路径：" & fixtureDir & "/gray.png": pic.Select
    RunAction "pseudoColorButton", "color", fixtureDir & "/red.png" & vbTab & "FF0000" & vbTab & "1" & vbTab & "0" & vbTab & "255"
    Expect page.Shapes.Count = 2, "keep original channel"
    Set result = ActiveWindow.Selection.ShapeRange(1)
    Near result.Left, 318, "new channel placement"
    Expect result.Tags("SLIDESCI_LUT") = "FF0000", "channel color metadata"
    Expect InStr(result.AlternativeText, "/gray.png") > 0, "original path preserved"
    pic.Select
    RunAction "pseudoColorButton", "color", fixtureDir & "/red.png" & vbTab & "FF0000" & vbTab & "0" & vbTab & "0" & vbTab & "255"
    Expect page.Shapes.Count = 2, "replace channel without duplicate"
    Near ActiveWindow.Selection.ShapeRange(1).Left, 60, "replacement location"
End Sub

Private Sub CheckMedia()
    Dim staged As String, item As Shape, firstName As String
    staged = SciNative("stageFiles", SciEncode(fixtureDir & "/gray.png"), SciTemp())
    RunAction "insertPicturesWithSourceButton", "pickMedia", staged
    Expect page.Shapes.Count = 1, "insert picture"
    Set item = page.Shapes(1): firstName = item.Name
    Expect item.AlternativeText = "原图路径：" & fixtureDir & "/gray.png", "source path metadata"
    RunAction "insertPicturesWithSourceButton", "pickMedia", staged
    Expect page.Shapes.Count = 2 And page.Shapes(2).Name <> firstName, "unique repeated source names"
End Sub

Private Sub CheckLibrary()
    Dim item As Shape, second As Shape, third As Shape, i As Long
    Set item = Box(100, 120): item.Select
    RunAction "btnShapeLibrary", "library", "save" & vbTab & "验收素材"
    Expect Len(Dir$(savedAsset)) > 0, "saved editable asset"
    Expect Len(Dir$(fixtureDir & "/asset.png")) > 0, "saved asset preview"
    RunAction "btnShapeLibrary", "library", "insert" & vbTab & savedAsset
    Expect page.Shapes.Count = 2, "asset restored as shape"
    Expect page.Shapes(2).TextFrame.TextRange.Text = "文字", "asset editable text retained"
    Set second = Box(280, 220): Set third = Box(460, 320)
    item.Select: DoEvents: second.Select msoFalse: DoEvents: third.Select msoFalse: DoEvents
    RunAction "btnShapeLibrary", "library", "save" & vbTab & "多对象验收素材"
    RunAction "btnShapeLibrary", "library", "insert" & vbTab & savedAsset
    Expect page.Shapes.Count = 7, "multiple asset objects restored"
    For i = 1 To 3
        Near page.Shapes(4 + i).Left - page.Shapes(5).Left, (i - 1) * 180, "asset relative X preserved"
        Near page.Shapes(4 + i).Top - page.Shapes(5).Top, (i - 1) * 100, "asset relative Y preserved"
        Expect page.Shapes(4 + i).TextFrame.TextRange.Text = "文字", "multiple asset text editable"
    Next
End Sub

Private Sub CheckContent()
    Dim command As Variant, before As Long, item As Shape, windowsBefore As Long
    windowsBefore = Application.Presentations.Count
    For Each command In Array("insertMarkdown", "insertEquationButton", "insertCodeBlockButton")
        before = page.Shapes.Count
        RunAction CStr(command), "content", fixtureDir & "/content.pptx"
        Expect page.Shapes.Count > before, "content objects imported"
        Expect Application.Presentations.Count = windowsBefore, "import presentation closed"
        Expect ActivePresentation Is deck, "destination focus restored"
    Next
    RunAction "insertLatexSvg", "content", fixtureDir & "/formula.svg" & vbTab & "\frac{a}{b}"
    Set item = ActiveWindow.Selection.ShapeRange(1)
    Expect item.Tags("SLIDESCI_LATEX") = "1", "SVG formula metadata"
    Expect item.AlternativeText = "\frac{a}{b}", "SVG formula source retained"
End Sub

Private Sub CheckAssistant()
    Dim item As Shape, reply As String, id As String
    Set item = Box(100, 100): id = CStr(item.Id)
    reply = "replace" & vbTab & id & vbTab & "新文字" & vbLf & _
        "move" & vbTab & id & vbTab & "120" & vbTab & "160" & vbLf & _
        "resize" & vbTab & id & vbTab & "200" & vbTab & "120" & vbLf & _
        "fontSize" & vbTab & id & vbTab & "28" & vbLf & _
        "fill" & vbTab & id & vbTab & "112233" & vbLf & _
        "fontColor" & vbTab & id & vbTab & "CC3311" & vbLf & _
        "add" & vbTab & "0" & vbTab & "新增文字"
    RunAction "btnAISidebar", "assistant", reply
    Expect item.TextFrame.TextRange.Text = "新文字", "assistant text replacement"
    Near item.Left, 120, "assistant move": Near item.Width, 200, "assistant resize"
    Near item.TextFrame.TextRange.Font.Size, 28, "assistant font size"
    Expect item.Fill.ForeColor.RGB = RGB(17, 34, 51), "assistant shape color"
    Expect item.TextFrame.TextRange.Font.Color.RGB = RGB(204, 51, 17), "assistant font color"
    Expect page.Shapes.Count = 2 And page.Shapes(2).TextFrame.TextRange.Text = "新增文字", "assistant adds editable text"
End Sub

Private Sub CheckExport()
    Dim item As Shape, format As Variant, destination As String, filename As String, windowsBefore As Long
    Set item = Box(100, 120)
    windowsBefore = Application.Presentations.Count
    page.SlideShowTransition.Hidden = msoTrue
    For Each format In Array("PNG", "JPG", "BMP", "PDF")
        destination = fixtureDir & "/export-" & LCase$(CStr(format))
        RunAction "exportImageButton", "exportOptions", "0" & vbTab & format & vbTab & "96" & vbTab & "0" & vbTab & destination
        filename = Dir$(destination & "/*." & LCase$(CStr(format)))
        Expect Len(filename) > 0, "page export file " & format
        Expect FileLen(destination & "/" & filename) > 0, "nonempty page export " & format
        Expect page.SlideShowTransition.Hidden = msoTrue, "original hidden flag preserved"
        Expect Application.Presentations.Count = windowsBefore, "temporary export presentation closed"
        Expect ActivePresentation Is deck, "export returns to original presentation"
    Next
    page.SlideShowTransition.Hidden = msoFalse
End Sub
