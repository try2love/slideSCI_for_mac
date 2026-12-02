Attribute VB_Name = "HostAcceptance"
Option Explicit

Public Function SciProbeSelect(ByVal scenario As String, Optional ByVal logPath As String = "", Optional ByVal previewPath As String = "") As Long
    Dim deck As Presentation, page As Slide, sourceShape As Shape, stage As Long
    Dim item As Shape, tableCount As Long, cache As Presentation
    Dim failureNumber As Long, failureText As String, output As Integer, windowsBefore As Long
    On Error GoTo Failed
    stage = 1
    windowsBefore = Application.Presentations.Count
    Set deck = Application.Presentations("SlideSCI-Mac-功能区实测-独立.pptx")
    deck.Windows(1).Activate
    deck.Windows(1).ViewType = ppViewNormal
    deck.Windows(1).Panes(2).Activate
    If scenario = "base" Then
        SciProbeSelect = 73
        Exit Function
    End If
    If scenario = "dispatch" Then
        stage = 2
        Application.Run "SlideSCI.ppam!SciRibbon.SciRun", "labelIndexIncreaseButton"
        SciProbeSelect = 74
        Exit Function
    End If
    If scenario = "preview" Then
        stage = 12
        If previewPath = "" Then Err.Raise 5, , "A preview output path is required"
        deck.Slides(2).Export previewPath, "PNG", 1600, 900
        SciProbeSelect = 78
        Exit Function
    End If
    If scenario = "cleanup" Then
        Application.Run "SlideSCI.ppam!SciTransfer.SciCloseStyleCache"
        SciProbeSelect = 79
        Exit Function
    End If
    If scenario = "hiddencreate" Then
        stage = 6
        Set cache = Application.Presentations.Add(msoFalse)
        Set page = cache.Slides.Add(1, ppLayoutBlank)
        Set sourceShape = page.Shapes.AddShape(msoShapeRectangle, 0, 0, 24, 24)
        If sourceShape.Width <> 24 Then Err.Raise 51, , "Unexpected hidden object width"
        cache.Saved = msoTrue
        cache.Close
        SciProbeSelect = 76
        Exit Function
    End If
    If scenario = "style" Then
        stage = 7
        Set page = deck.Slides.Add(deck.Slides.Count + 1, ppLayoutBlank)
        deck.Windows(1).View.GotoSlide page.SlideIndex
        Set sourceShape = page.Shapes.AddShape(msoShapeRectangle, 48, 48, 120, 80)
        sourceShape.Fill.ForeColor.RGB = RGB(22, 80, 110)
        sourceShape.Line.ForeColor.RGB = RGB(40, 170, 60)
        sourceShape.Line.Weight = 3
        sourceShape.Select
        Application.Run "SlideSCI.ppam!SciRibbon.SciRun", "copyShapeStyleAll"
        Set item = page.Shapes.AddShape(msoShapeRectangle, 220, 48, 120, 80)
        item.Select
        Application.Run "SlideSCI.ppam!SciRibbon.SciRun", "pasteShapeStyle"
        If item.Fill.ForeColor.RGB <> sourceShape.Fill.ForeColor.RGB Then Err.Raise 51, , "Fill style was not copied"
        If item.Line.Weight <> sourceShape.Line.Weight Then Err.Raise 51, , "Line style was not copied"
        deck.Save
        SciProbeSelect = 77
        Exit Function
    End If
    If scenario = "richtext" Then
        stage = 3
        Do While deck.Slides.Count > 1
            deck.Slides(2).Delete
        Loop
        Set page = deck.Slides.Add(deck.Slides.Count + 1, ppLayoutBlank)
        deck.Windows(1).View.GotoSlide page.SlideIndex
        Set sourceShape = page.Shapes.AddTextbox(msoTextOrientationHorizontal, 48, 48, 700, 400)
        sourceShape.Name = "SlideSCI Markdown 验收输入"
        sourceShape.TextFrame.TextRange.Text = "# 科研组图" & vbLf & vbLf & _
            "中文 **加粗** 与可编辑公式" & vbLf & vbLf & _
            "$$\frac{a}{b}+\sqrt{x}$$" & vbLf & vbLf & _
            "| 通道 | 强度 |" & vbLf & "| --- | --- |" & vbLf & "| GFP | 42 |"
        sourceShape.Select
        stage = 4
        Application.Run "SlideSCI.ppam!SciRibbon.SciRun", "textboxToRichText"
        stage = 5
        For Each item In page.Shapes
            If item.HasTable = msoTrue Then tableCount = tableCount + 1
        Next
        If tableCount <> 1 Then Err.Raise 51, , "Expected one native table"
        stage = 8
        If Application.Presentations.Count <> windowsBefore Then Err.Raise 51, , "Transfer presentation was left open"
        stage = 9
        If Not ActivePresentation Is deck Then Err.Raise 51, , "The destination presentation lost focus"
        stage = 10
        Application.Run "SlideSCI.ppam!SciRibbon.SciCleanScratch"
        stage = 11
        deck.Save
        SciProbeSelect = 100 + page.Shapes.Count
        Exit Function
    End If
    Exit Function
Failed:
    failureNumber = Err.Number
    failureText = Err.Description
    On Error Resume Next
    If logPath <> "" Then
        output = FreeFile
        Open logPath For Append As #output
        Print #output, "acceptance " & scenario & " stage " & stage & " number " & failureNumber & " " & failureText
        Close #output
    End If
    SciProbeSelect = -(1000 * stage + Abs(failureNumber Mod 1000))
End Function
