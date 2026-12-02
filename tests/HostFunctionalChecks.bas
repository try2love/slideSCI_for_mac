Attribute VB_Name = "HostFunctionalChecks"
Option Explicit

Private page As Slide
Private deck As Presentation
Private completed As String
Private checkName As String
Private settings As Collection
Private diagnosticPath As String

Private Sub Trace(ByVal detail As String)
    Dim output As Integer
    output = FreeFile
    Open diagnosticPath For Append As #output
    Print #output, detail
    Close #output
End Sub

Private Sub RunAction(ByVal action As String)
    checkName = action
    Trace "RUN " & action
    Application.Run "SlideSCI.ppam!SciRibbon.SciRun", action
    completed = completed & " " & action
End Sub

Private Sub Expect(ByVal condition As Boolean, ByVal detail As String)
    If Not condition Then Err.Raise 51, "HostFunctionalChecks", detail
End Sub

Private Sub Near(ByVal actual As Double, ByVal expected As Double, ByVal detail As String)
    Expect Abs(actual - expected) < 0.1, detail & " actual=" & actual & " expected=" & expected
End Sub

Private Function Box(ByVal name As String, ByVal x As Single, ByVal y As Single, ByVal w As Single, ByVal h As Single) As Shape
    Set Box = page.Shapes.AddShape(msoShapeRectangle, x, y, w, h)
    Box.Name = name
    Box.TextFrame.TextRange.Text = name
End Function

Private Sub Choose(ByVal first As Shape, Optional ByVal second As Shape = Nothing)
    first.Select
    DoEvents
    If Not second Is Nothing Then
        second.Select msoFalse
        DoEvents
    End If
End Sub

Private Sub Preference(ByVal section As String, ByVal key As String, ByVal value As String)
    settings.Add Array(section, key, GetSetting("SlideSCI Mac", section, key, "__SlideSCI_QA_missing__"))
    SaveSetting "SlideSCI Mac", section, key, IIf(Len(value) = 0, " ", value)
End Sub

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

Public Function SciProbeValue(ByVal scenario As String, ByVal logPath As String, Optional ByVal picturePath As String = "") As Long
    Dim item As Slide, output As Integer, detail As String, number As Long
    Set settings = New Collection
    completed = "": checkName = "setup"
    diagnosticPath = logPath
    On Error GoTo Failed
    Set deck = Application.Presentations("SlideSCI-Mac-功能区实测-独立.pptx")
    deck.Windows(1).Activate
    deck.Windows(1).ViewType = ppViewNormal
    deck.Windows(1).Panes(2).Activate
    For Each item In deck.Slides
        If item.Name = "SlideSCI QA " & scenario Then item.Delete: Exit For
    Next
    Set page = deck.Slides.Add(deck.Slides.Count + 1, ppLayoutBlank)
    page.Name = "SlideSCI QA " & scenario
    deck.Windows(1).View.GotoSlide page.SlideIndex
    Trace "SCENARIO " & scenario
    Select Case scenario
        Case "position": CheckPosition
        Case "alignment": CheckAlignment
        Case "relative": CheckRelative
        Case "styles": CheckStyles
        Case "text": CheckText
        Case "groups": CheckGroups
        Case "layout": CheckLayout
        Case "annotations": CheckAnnotations
        Case "crop": CheckCrop picturePath
        Case "merge": CheckMerge picturePath
        Case "empty": CheckEmpty
        Case Else: Err.Raise 5, , "Unknown test scenario"
    End Select
    RestorePreferences
    Application.Run "SlideSCI.ppam!SciRibbon.SciCleanScratch"
    Application.Run "SlideSCI.ppam!SciTransfer.SciCloseStyleCache"
    deck.Save
    output = FreeFile
    Open logPath For Append As #output
    Print #output, "PASS " & scenario & completed
    Close #output
    SciProbeValue = 1
    Exit Function
Failed:
    number = Err.Number: detail = Err.Description
    On Error Resume Next
    RestorePreferences
    Application.Run "SlideSCI.ppam!SciRibbon.SciCleanScratch"
    Application.Run "SlideSCI.ppam!SciTransfer.SciCloseStyleCache"
    output = FreeFile
    Open logPath For Append As #output
    Print #output, "FAIL " & scenario & " at " & checkName & " error " & number & " " & detail & " completed" & completed
    Close #output
    SciProbeValue = -1
End Function

Private Sub CheckPosition()
    Dim source As Shape, target As Shape, i As Long, names As Variant, x As Double, y As Double
    names = Split("TopLeft TopCenter TopRight MiddleLeft Center MiddleRight BottomLeft BottomCenter BottomRight")
    Set source = Box("position source", 80, 100, 160, 80)
    Set target = Box("position target", 400, 280, 70, 50)
    For i = 0 To 8
        source.Left = 80: source.Top = 100: target.Left = 400: target.Top = 280
        Choose source
        RunAction "copyPos" & names(i)
        Choose target
        RunAction "pastePosition"
        Near target.Left + target.Width * (i Mod 3) / 2, source.Left + source.Width * (i Mod 3) / 2, "copied anchor X"
        Near target.Top + target.Height * (i \ 3) / 2, source.Top + source.Height * (i \ 3) / 2, "copied anchor Y"
        target.Left = 400: target.Top = 280
        Choose source, target
        RunAction "swapPos" & names(i)
        Near source.Left + source.Width * (i Mod 3) / 2, 400 + target.Width * (i Mod 3) / 2, "swapped source X"
        Near source.Top + source.Height * (i \ 3) / 2, 280 + target.Height * (i \ 3) / 2, "swapped source Y"
        Near target.Left + target.Width * (i Mod 3) / 2, 80 + source.Width * (i Mod 3) / 2, "swapped target X"
        Near target.Top + target.Height * (i \ 3) / 2, 100 + source.Height * (i \ 3) / 2, "swapped target Y"
    Next
    Choose source: RunAction "copyPosition"
    Choose target: RunAction "pastePosition"
    Near target.Left + target.Width, source.Left + source.Width, "default copy preserves selected anchor"
    Choose source, target: RunAction "swapPosition"
    Choose source: RunAction "copyImgWidth": RunAction "copyImgHeight"
    Choose target: RunAction "pasteImgWidth"
    Near target.Width, source.Width, "copied width"
    RunAction "pasteImgHeight"
    Near target.Height, source.Height, "copied height"
End Sub

Private Sub CheckAlignment()
    Dim source As Shape, target As Shape, names As Variant, i As Long
    Set source = Box("align source", 90, 100, 180, 80)
    Set target = Box("align target", 410, 300, 60, 50)
    names = Split("alignLeft alignHorizontalCenter alignRight alignTop alignVerticalCenter alignBottom")
    For i = 0 To 5
        source.Left = 90: source.Top = 100: target.Left = 410: target.Top = 300
        Choose source, target
        RunAction names(i)
        If i < 3 Then
            Near target.Left + target.Width * i / 2, source.Left + source.Width * i / 2, "horizontal alignment"
        Else
            Near target.Top + target.Height * (i - 3) / 2, source.Top + source.Height * (i - 3) / 2, "vertical alignment"
        End If
        Near source.Left, 90, "reference X preserved": Near source.Top, 100, "reference Y preserved"
    Next
    Choose target: RunAction "alignHorizontalCenter": RunAction "alignVerticalCenter"
    Near target.Left + target.Width / 2, deck.PageSetup.SlideWidth / 2, "single shape horizontal center"
    Near target.Top + target.Height / 2, deck.PageSetup.SlideHeight / 2, "single shape vertical center"
End Sub

Private Sub CheckRelative()
    Dim source As Shape, label As Shape, target As Shape, copy As Shape
    Dim names As Variant, i As Long, before As Long
    Preference "Ribbon", "relativePositionOrderDropDown", "0"
    Set source = Box("relative source", 70, 70, 140, 100)
    Set label = Box("relative label", 230, 100, 35, 24)
    Set target = Box("relative target", 430, 250, 180, 140)
    names = Split("TopLeft TopCenter TopRight MiddleLeft Center MiddleRight BottomLeft BottomCenter BottomRight")
    For i = 0 To 8
        Choose source, label: RunAction "copyRelativePos" & names(i)
        before = page.Shapes.Count
        Choose target: RunAction "pasteRelativePosition"
        Expect page.Shapes.Count = before + 1, "Missing copied annotation"
        Set copy = page.Shapes(page.Shapes.Count)
        Near copy.Left + copy.Width * (i Mod 3) / 2 - target.Left - target.Width * (i Mod 3) / 2, label.Left + label.Width * (i Mod 3) / 2 - source.Left - source.Width * (i Mod 3) / 2, "relative X"
        Near copy.Top + copy.Height * (i \ 3) / 2 - target.Top - target.Height * (i \ 3) / 2, label.Top + label.Height * (i \ 3) / 2 - source.Top - source.Height * (i \ 3) / 2, "relative Y"
        copy.Delete
    Next
    Choose source, label: RunAction "copyRelativePosition"
    Choose target: RunAction "pasteRelativePosition"
End Sub

Private Sub CheckStyles()
    Dim source As Shape, target As Shape, mode As Variant
    Set source = Box("style source", 70, 70, 160, 90)
    Set target = Box("style target", 350, 70, 160, 90)
    source.Fill.Solid: source.Fill.ForeColor.RGB = RGB(20, 80, 130): source.Fill.Transparency = 0.25
    source.Line.ForeColor.RGB = RGB(180, 40, 50): source.Line.Weight = 4
    For Each mode In Array("Fill", "Line", "All", "")
        target.Fill.Solid: target.Fill.ForeColor.RGB = RGB(240, 220, 100): target.Line.Weight = 1
        Choose source: RunAction "copyShapeStyle" & mode
        Choose target: RunAction "pasteShapeStyle"
        If mode <> "Line" Then
            Expect target.Fill.ForeColor.RGB = source.Fill.ForeColor.RGB, "fill color"
            Near target.Fill.Transparency, source.Fill.Transparency, "fill alpha"
        End If
        If mode <> "Fill" Then Near target.Line.Weight, source.Line.Weight, "line weight"
        If mode = "Fill" Then Near target.Line.Weight, 1, "fill mode preserves line"
        If mode = "Line" Then Expect target.Fill.ForeColor.RGB = RGB(240, 220, 100), "line mode preserves fill"
    Next
End Sub

Private Sub CheckText()
    Dim source As Shape, target As Shape, mode As Variant
    Set source = Box("文字格式源", 70, 70, 220, 70)
    Set target = Box("文字格式目标", 350, 70, 220, 70)
    Trace "TEXT setup source font"
    With source.TextFrame.TextRange.Font
        .Name = "Arial": .NameFarEast = "Arial": .Size = 24: .Color.RGB = RGB(220, 40, 50)
        .Bold = msoTrue: .Italic = msoTrue: .Underline = msoTrue
    End With
    source.TextFrame2.TextRange.Font.Shadow.Visible = msoTrue
    For Each mode In Array("Name", "Color", "Size", "Effect", "All", "")
        Trace "TEXT prepare " & mode
        With target.TextFrame.TextRange.Font
            .Name = "Times New Roman": .Size = 12: .Color.RGB = RGB(0, 0, 0)
            .Bold = msoFalse: .Italic = msoFalse: .Underline = msoFalse
        End With
        target.TextFrame2.TextRange.Font.Shadow.Visible = msoFalse
        Choose source: RunAction "copyTextStyle" & mode
        Choose target: RunAction "pasteTextStyle"
        With target.TextFrame.TextRange.Font
            If mode = "Name" Or mode = "All" Or mode = "" Then Expect .Name = source.TextFrame.TextRange.Font.Name, "font family"
            If mode = "Color" Or mode = "All" Or mode = "" Then Expect .Color.RGB = source.TextFrame.TextRange.Font.Color.RGB, "font color"
            If mode = "Size" Or mode = "All" Or mode = "" Then Near .Size, 24, "font size"
            If mode = "Effect" Or mode = "All" Or mode = "" Then Expect .Bold = msoTrue And .Italic = msoTrue And .Underline = msoTrue, "font effects"
            If mode = "Color" Then Near .Size, 12, "color mode preserves size"
        End With
        Expect target.TextFrame2.TextRange.Font.Shadow.Visible = IIf(mode = "Effect" Or mode = "All" Or mode = "", msoTrue, msoFalse), "text shadow and mode isolation"
    Next
    source.TextFrame.TextRange.Characters(2, 2).Select
    RunAction "copyTextStyleEffect"
    target.TextFrame.TextRange.Font.Bold = msoFalse
    target.TextFrame2.TextRange.Font.Shadow.Visible = msoFalse
    target.TextFrame.TextRange.Characters(2, 2).Select
    RunAction "pasteTextStyle"
    Expect target.TextFrame.TextRange.Characters(2, 2).Font.Bold = msoTrue, "selected characters receive effects"
    Expect target.TextFrame.TextRange.Characters(1, 1).Font.Bold = msoFalse, "unselected character preserves effects"
    Expect target.TextFrame2.TextRange.Characters(2, 2).Font.Shadow.Visible = msoTrue, "selected characters receive shadow"
    Expect target.TextFrame2.TextRange.Characters(1, 1).Font.Shadow.Visible = msoFalse, "unselected character preserves shadow"
    source.TextFrame2.TextRange.Font.Shadow.Visible = msoFalse
    Choose source: RunAction "copyTextStyleEffect"
    Choose target: RunAction "pasteTextStyle"
    Expect target.TextFrame2.TextRange.Font.Shadow.Visible = msoFalse, "shadow can be removed"
End Sub

Private Sub CheckGroups()
    Dim a As Shape, b As Shape, group As Shape, target As Shape, pasted As Shape
    Set a = Box("源上行", 70, 70, 180, 45)
    Set b = Box("源下行", 70, 120, 180, 45)
    Set group = page.Shapes.Range(Array(a.Name, b.Name)).Group
    Choose group: RunAction "copyGroupStyle"
    Set target = Box("替换目标", 360, 200, 180, 90)
    target.TextFrame.TextRange.Text = "保留第一行" & vbCr & "保留第二行"
    Choose target: RunAction "pasteGroupStyle"
    Expect page.Shapes.Count = 2, "group replacement shape count"
    Set pasted = ActiveWindow.Selection.ShapeRange(1)
    Expect pasted.Type = msoGroup, "replacement remains editable group"
    Near pasted.Left, 360, "replacement X": Near pasted.Top, 200, "replacement Y"
    Expect pasted.GroupItems(1).TextFrame.TextRange.Text = "保留第一行", "first text retained"
    Expect pasted.GroupItems(2).TextFrame.TextRange.Text = "保留第二行", "second text retained"
End Sub

Private Sub CheckLayout()
    Dim a As Shape, b As Shape, c As Shape, d As Shape, mode As Long
    Preference "Ribbon", "excludeTextcheckBox", "0"
    Preference "Ribbon", "imgAutoAlignSortTypeDropDown", "0"
    Preference "Ribbon", "imgAutoAlign_colNum", "2"
    Preference "Ribbon", "imgAutoAlign_colSpace", "10"
    Preference "Ribbon", "imgAutoAlign_rowSpace", "20"
    Preference "Ribbon", "imgWidthEditBpx", ""
    Preference "Ribbon", "imgHeightEditBox", ""
    Set a = Box("排列 A", 50, 50, 100, 60)
    Set b = Box("排列 B", 300, 50, 150, 90)
    Set c = Box("排列 C", 50, 220, 80, 40)
    Set d = Box("排列 D", 300, 220, 120, 120)
    For mode = 0 To 2
        a.Left = 50: a.Top = 50: a.Width = 100: a.Height = 60
        b.Left = 300: b.Top = 50: b.Width = 150: b.Height = 90
        c.Left = 50: c.Top = 220: c.Width = 80: c.Height = 40
        d.Left = 300: d.Top = 220: d.Width = 120: d.Height = 120
        Preference "Ribbon", "imgAutoAlignAlignTypeDropDown", CStr(mode)
        page.Shapes.Range(Array(a.Name, b.Name, c.Name, d.Name)).Select
        RunAction "imgAutoAlign"
        Near a.Left, 50, "layout start X": Near a.Top, 50, "layout start Y"
        If mode = 0 Then
            Near b.Left, 160, "column max X": Near c.Top, 160, "row max Y": Near d.Left, 160, "second row X"
        ElseIf mode = 1 Then
            Near b.Height, 60, "uniform height": Near d.Height, 60, "uniform final height"
            Near c.Top, 130, "uniform row Y"
        Else
            Near b.Width, 100, "waterfall width": Near d.Width, 100, "waterfall final width"
            Near b.Left, 160, "waterfall column": Near c.Top, 130, "waterfall next row"
        End If
    Next
    Set b = page.Shapes.AddTextbox(msoTextOrientationHorizontal, 50, 400, 200, 40)
    b.TextFrame.TextRange.Text = "全选文本框"
    RunAction "selectAllTextBoxesButton"
    Expect ActiveWindow.Selection.ShapeRange.Count = 1, "only textbox selected"
    Expect ActiveWindow.Selection.ShapeRange(1).Id = b.Id, "correct textbox selected"
End Sub

Private Sub CheckAnnotations()
    Dim source As Shape, title As Shape, label As Shape, priorIndex As String
    Dim before As Long
    Preference "Titles", "text", "验收标题": Preference "Titles", "group", "0"
    Preference "Titles", "size", "14": Preference "Titles", "distance", "0"
    Preference "Labels", "template", "(a)": Preference "Labels", "size", "12"
    Preference "Ribbon", "labelIndexUpdatecheckBox", "1"
    Set source = Box("标注图片", 150, 150, 180, 100)
    Choose source: RunAction "AddTitleButton"
    Set title = ActiveWindow.Selection.ShapeRange(1)
    Expect title.TextFrame.TextRange.Text = "验收标题", "bottom title text"
    Near title.Top, 250, "bottom title placement"
    Choose source: RunAction "addTopTitle"
    Set title = ActiveWindow.Selection.ShapeRange(1)
    Expect title.Top + title.Height <= source.Top + 0.1, "top title stays above source"
    priorIndex = CStr(Application.Run("SlideSCI.ppam!SciRibbon.SciSetting", "labelIndex"))
    Application.Run "SlideSCI.ppam!SciRibbon.SciSetValue", "labelIndex", "1"
    Choose source: RunAction "addLabelsButton"
    Set label = ActiveWindow.Selection.ShapeRange(1)
    Expect label.TextFrame.TextRange.Text = "(a)", "label template"
    Expect Application.Run("SlideSCI.ppam!SciRibbon.SciSetting", "labelIndex") = "2", "automatic counter"
    RunAction "labelIndexIncreaseButton"
    Expect Application.Run("SlideSCI.ppam!SciRibbon.SciSetting", "labelIndex") = "3", "counter increase"
    RunAction "labelIndexDecreaseButton"
    Choose label: RunAction "updateLabelsButton"
    Expect label.TextFrame.TextRange.Text = "(b)", "existing label updated"
    Application.Run "SlideSCI.ppam!SciRibbon.SciSetValue", "labelIndex", "1"
    RunAction "labelIndexDecreaseButton"
    Expect Application.Run("SlideSCI.ppam!SciRibbon.SciSetting", "labelIndex") = "1", "counter lower limit"
    Application.Run "SlideSCI.ppam!SciRibbon.SciSetValue", "labelIndex", priorIndex
End Sub

Private Sub CheckCrop(ByVal path As String)
    Dim source As Shape, target As Shape, x As Double, y As Double
    Set source = page.Shapes.AddPicture(path, msoFalse, msoTrue, 60, 60, 240, 160)
    Set target = page.Shapes.AddPicture(path, msoFalse, msoTrue, 400, 220, 240, 160)
    source.PictureFormat.CropLeft = 12: source.PictureFormat.CropRight = 8
    source.PictureFormat.CropTop = 10: source.PictureFormat.CropBottom = 6
    x = target.Left: y = target.Top
    Choose source: RunAction "copyCrop"
    Choose target: RunAction "pasteCrop"
    Near target.PictureFormat.CropLeft, source.PictureFormat.CropLeft, "left crop"
    Near target.PictureFormat.CropTop, source.PictureFormat.CropTop, "top crop"
    Near target.Height, source.Height, "crop frame height"
    Near target.Left, x, "crop preserves X": Near target.Top, y, "crop preserves Y"
End Sub

Private Sub CheckMerge(ByVal path As String)
    Dim first As Shape, second As Shape, merged As Shape
    Set first = page.Shapes.AddPicture(path, msoFalse, msoTrue, 30, 80, 210, 140)
    Set second = page.Shapes.AddPicture(path, msoFalse, msoTrue, 260, 80, 210, 140)
    first.Tags.Add "SLIDESCI_FOV_WIDTH", "120": first.Tags.Add "SLIDESCI_FOV_HEIGHT", "80"
    second.Tags.Add "SLIDESCI_FOV_WIDTH", "120": second.Tags.Add "SLIDESCI_FOV_HEIGHT", "80"
    Choose first, second: RunAction "mergeChannelsButton"
    Expect page.Shapes.Count = 3, "merge preserves both channels"
    Set merged = ActiveWindow.Selection.ShapeRange(1)
    Expect merged.Type = msoPicture, "merged picture inserted"
    Near merged.Left, 488, "merged position": Near merged.Width, 210, "merged width"
    Expect merged.Tags("SLIDESCI_FOV_VISIBLE") = "1", "merged FOV flag"
    Near Val(merged.Tags("SLIDESCI_FOV_WIDTH")), 120, "merged FOV width"
End Sub

Private Sub CheckEmpty()
    Dim command As Variant, number As Long
    For Each command In Array("alignLeft", "pastePosition", "addLabelsButton", "copyCrop", "mergeChannelsButton", "textboxToRichText")
        checkName = command
        On Error Resume Next
        Err.Clear
        Application.Run "SlideSCI.ppam!SciRibbon.SciRun", CStr(command)
        number = Err.Number
        On Error GoTo 0
        Expect number <> 0, "empty selection must return an error for " & command
    Next
End Sub
