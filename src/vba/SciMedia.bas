Attribute VB_Name = "SciMedia"
Option Explicit

Public Sub SciMediaAction(ByVal action As String)
    Dim selected As Collection, item As Shape, source As String, page As Slide, deck As Presentation
    Set deck = ActivePresentation
    If action = "exportImageButton" And ActiveWindow.Selection.Type = ppSelectionSlides Then
        Set page = ActiveWindow.Selection.SlideRange(1)
    Else
        Set page = SciSlide()
    End If
    Select Case action
        Case "insertPicturesWithSourceButton": InsertMedia page, deck
        Case "openPictureSourceLocationButton"
            Set selected = SciShapes(): Set item = selected(1)
            source = SourceOf(item)
            If source = "" Then SciFail "这张图片没有记录原文件路径。"
            Call SciNative("reveal", source)
        Case "exportImageButton": ExportPages deck, page
        Case Else
            Set selected = SciShapes()
            Dim ids As String
            For Each item In selected
                If Not SciIsPicture(item) Then SciFail "请选择要导出或复制的图片。"
                If ids <> "" Then ids = ids & ","
                ids = ids & item.Id
                If action = "copyOriginal" Then Exit For
            Next
            Dim snapshot As String
            snapshot = SciTemp() & "/original.pptx"
            deck.SaveCopyAs snapshot, ppSaveAsOpenXMLPresentation
            Call SciNative(action, snapshot, CStr(page.SlideIndex), ids, SciTemp())
    End Select
End Sub

Private Function SourceOf(ByVal item As Shape) As String
    Dim line As Variant, value As String
    For Each line In Split(Replace(Replace(item.AlternativeText, vbCrLf, vbLf), vbCr, vbLf), vbLf)
        value = CStr(line)
        If Left$(value, 5) = "原图路径：" Or Left$(value, 5) = "视频路径：" Then SourceOf = Mid$(value, 6)
    Next
End Function

Private Sub InsertMedia(ByVal page As Slide, ByVal deck As Presentation, Optional ByVal staged As String = "")
    Dim files As String, row As Variant, fields As Variant, item As Shape, placed As New Collection
    Dim source As String, path As String, factor As Double, width As Double, height As Double, name As String
    Dim detail As String
    If staged = "" Then files = SciNative("pickMedia", SciTemp()) Else files = staged
    If files = "" Then Exit Sub
    On Error GoTo Failed
    width = deck.PageSetup.SlideWidth: height = deck.PageSetup.SlideHeight
    For Each row In Split(files, vbLf)
        fields = Split(row, vbTab)
        source = SciDecode(fields(0)): path = SciDecode(fields(1))
        If fields(2) = "video" Then
            Set item = page.Shapes.AddMediaObject2(path, msoFalse, msoTrue, 0, 0, -1, -1)
            item.AlternativeText = "视频路径：" & source
        Else
            Set item = page.Shapes.AddPicture(path, msoFalse, msoTrue, 0, 0, -1, -1)
            item.AlternativeText = "原图路径：" & source
        End If
        placed.Add item
        If UBound(fields) >= 4 Then
            If Val(fields(3)) > 0 And Val(fields(4)) > 0 Then
                item.Tags.Add "SLIDESCI_FOV_WIDTH", fields(3)
                item.Tags.Add "SLIDESCI_FOV_HEIGHT", fields(4)
                item.AlternativeText = SciNative("writeMetadata", item.AlternativeText, fields(3), fields(4), "", "TIFF 标定")
            End If
        End If
        name = Mid$(source, InStrRev(source, "/") + 1)
        Dim candidate As String, suffix As Long
        candidate = name: suffix = 1
        Do While NameExists(page, candidate, item.Id)
            suffix = suffix + 1: candidate = name & " (" & suffix & ")"
        Loop
        item.Name = candidate
        factor = SciMin(1, SciMin(width * 0.9 / item.Width, height * 0.9 / item.Height))
        item.LockAspectRatio = msoTrue: item.Width = item.Width * factor
        item.Left = (width - item.Width) / 2: item.Top = (height - item.Height) / 2
    Next
    SciSelect placed
    Exit Sub
Failed:
    detail = Err.Description
    For Each item In placed
        item.Delete
    Next
    SciFail "插入文件失败。" & vbCr & detail
End Sub

Private Function NameExists(ByVal page As Slide, ByVal name As String, ByVal excluding As Long) As Boolean
    Dim sh As Shape
    For Each sh In page.Shapes
        If sh.Id <> excluding And StrComp(sh.Name, name, vbTextCompare) = 0 Then NameExists = True: Exit Function
    Next
End Function

Private Sub ExportPages(ByVal deck As Presentation, ByVal current As Slide)
    Dim response As String, args As Variant, indices As New Collection, page As Slide, index As Variant
    Dim fmt As String, dpi As Long, path As String, numbers As String, dest As String
    response = SciNative("exportOptions", deck.Name)
    If response = "" Then Exit Sub
    args = Split(response, vbTab): fmt = args(1): dpi = CLng(args(2)): dest = SciDecode(args(4))
    Select Case args(0)
        Case "0": indices.Add current.SlideIndex
        Case "1"
            If ActiveWindow.Selection.Type <> ppSelectionSlides Then SciFail "请先在缩略图窗格中选中要导出的页面。"
            For Each page In ActiveWindow.Selection.SlideRange
                indices.Add page.SlideIndex
            Next
        Case "2"
            For Each page In deck.Slides
                indices.Add page.SlideIndex
            Next
    End Select
    For Each index In indices
        If numbers <> "" Then numbers = numbers & ","
        numbers = numbers & index
        If fmt <> "PDF" Then
            path = SciTemp() & "/slide-" & index & "." & LCase$(fmt)
            deck.Slides(CLng(index)).Export path, fmt, CLng(deck.PageSetup.SlideWidth * dpi / 72), CLng(deck.PageSetup.SlideHeight * dpi / 72)
        End If
    Next
    If fmt = "PDF" Then
        ExportPdf deck
    End If
    Call SciNative("deliverPages", SciTemp(), dest, numbers, fmt, args(3), deck.Name, CStr(dpi), CStr(deck.Slides.Count))
End Sub

Private Sub ExportPdf(ByVal deck As Presentation)
    Dim snapshot As Presentation, page As Slide, detail As String
    On Error GoTo Failed
    deck.SaveCopyAs SciTemp() & "/pdf-source.pptx", ppSaveAsOpenXMLPresentation
    Set snapshot = Presentations.Open(SciTemp() & "/pdf-source.pptx", msoTrue, msoFalse, msoTrue)
    For Each page In snapshot.Slides
        page.SlideShowTransition.Hidden = msoFalse
    Next
    snapshot.SaveCopyAs SciTemp() & "/all.pdf", ppSaveAsPDF
    snapshot.Saved = msoTrue
    snapshot.Close
    Exit Sub
Failed:
    detail = Err.Description
    On Error Resume Next
    If Not snapshot Is Nothing Then snapshot.Saved = msoTrue: snapshot.Close
    On Error GoTo 0
    SciFail detail
End Sub

Public Sub SciPasteFiles(ByVal control As Office.IRibbonControl, ByRef cancelDefault)
    ' Only Finder file URLs on the slide canvas belong to SlideSCI. Text editing,
    ' outline/thumbnail panes and Office's own copied shapes use the host command.
    cancelDefault = False
    On Error GoTo Done
    If Application.Windows.Count = 0 Then Exit Sub
    If ActiveWindow.ViewType <> ppViewNormal And ActiveWindow.ViewType <> ppViewSlide Then Exit Sub
    If ActiveWindow.ActivePane.ViewType <> ppViewSlide Then Exit Sub
    If ActiveWindow.Selection.Type = ppSelectionText Then Exit Sub
    Dim paths As String, staged As String
    paths = SciNative("clipboardFiles")
    If paths = "" Then Exit Sub
    staged = SciNative("stageFiles", paths, SciTemp())
    If staged = "" Then GoTo Done
    InsertMedia SciSlide(), ActivePresentation, staged
    cancelDefault = True
Done:
    SciCleanScratch
End Sub
