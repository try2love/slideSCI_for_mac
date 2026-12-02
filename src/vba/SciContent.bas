Attribute VB_Name = "SciContent"
Option Explicit

Public Sub SciContentAction(ByVal action As String)
    Dim target As Slide, items As Collection, item As Shape, path As String, answer As String, args As Variant
    Dim left As Double, top As Double, prior As String, inserted As New Collection
    Set target = SciSlide(): left = 48: top = 48
    If action = "textboxToRichText" Then
        Set items = SciShapes()
        For Each item In items
            If item.HasTextFrame <> msoTrue Then SciFail "请选择包含 Markdown 的文本框。"
        Next
        For Each item In items
            If item.TextFrame.HasText Then
                path = SciNative("content", action, SciTemp(), SciSetting("toggleBackgroundCheckBox"), item.TextFrame.TextRange.Text)
                If path <> "" Then
                    ImportContent path, target, item.Left, item.Top, inserted
                    item.Delete
                End If
            End If
        Next
    Else
        Set items = SciShapes(0)
        If items.Count = 1 Then
            If action = "insertLatexSvg" Then
                If items(1).Tags("SLIDESCI_LATEX") = "1" Then prior = items(1).AlternativeText
            End If
        End If
        answer = SciNative("content", action, SciTemp(), SciSetting("toggleBackgroundCheckBox"), prior)
        If answer = "" Then Exit Sub
        If action = "insertLatexSvg" Then
            args = Split(answer, vbTab)
            Set item = target.Shapes.AddPicture(SciDecode(args(0)), msoFalse, msoTrue, left, top, -1, -1)
            item.Tags.Add "SLIDESCI_LATEX", "1": item.AlternativeText = SciDecode(args(1)): inserted.Add item
        Else
            ImportContent answer, target, left, top, inserted
        End If
    End If
    SciSelect inserted
End Sub

Private Sub ImportContent(ByVal path As String, ByVal target As Slide, ByVal left As Double, ByVal top As Double, ByVal result As Collection)
    Dim scratch As Presentation, page As Slide, sh As Shape, item As Shape, created As New Collection
    Dim detail As String
    On Error GoTo Failed
    ' PowerPoint for Mac fails to open generated presentations without a window.
    Set scratch = Presentations.Open(path, msoTrue, msoFalse, msoTrue)
    For Each page In scratch.Slides
        For Each sh In page.Shapes
            If sh.Visible <> msoFalse Then
                sh.Copy
                Set item = target.Shapes.Paste.Item(1): created.Add item
                item.Left = left: item.Top = top
                If item.HasTextFrame = msoTrue And item.HasTable <> msoTrue Then
                    If item.TextFrame.HasText Then
                        item.Height = SciMax(22, item.TextFrame.TextRange.BoundHeight + item.TextFrame.MarginTop + item.TextFrame.MarginBottom + 3)
                    End If
                End If
                top = item.Top + item.Height + 8
            End If
        Next
    Next
    If created.Count = 0 Then SciFail "转换结果没有可插入的对象。"
    scratch.Close
    For Each item In created
        result.Add item
    Next
    Exit Sub
Failed:
    detail = Err.Description
    On Error Resume Next
    If Not scratch Is Nothing Then scratch.Close
    For Each item In created
        item.Delete
    Next
    On Error GoTo 0
    SciFail detail
End Sub
