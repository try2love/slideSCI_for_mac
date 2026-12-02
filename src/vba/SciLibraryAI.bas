Attribute VB_Name = "SciLibraryAI"
Option Explicit

Public Sub SciLibrary()
    Dim target As Slide, items As Collection, answer As String, args As Variant, temp As Presentation, page As Slide, sh As Shape
    Dim created As New Collection, names() As Variant, i As Long, detail As String
    Set target = SciSlide(): Set items = SciShapes(0)
    answer = SciNative("library", SciTemp(), IIf(items.Count > 0, "1", "0"))
    If answer = "" Then Exit Sub
    args = Split(answer, vbTab)
    On Error GoTo Failed
    If args(0) = "save" Then
        Dim sw As Double, shgt As Double
        sw = ActivePresentation.PageSetup.SlideWidth: shgt = ActivePresentation.PageSetup.SlideHeight
        Set temp = Presentations.Add(msoFalse)
        temp.PageSetup.SlideWidth = sw: temp.PageSetup.SlideHeight = shgt
        Set page = temp.Slides.Add(1, ppLayoutBlank)
        ReDim names(0 To items.Count - 1)
        For i = 1 To items.Count
            names(i - 1) = items(i).Name
        Next
        target.Shapes.Range(names).Copy
        Dim pasted As ShapeRange, dx As Double, dy As Double
        Set pasted = page.Shapes.Paste
        dx = target.Shapes.Range(names).Left - pasted.Left
        dy = target.Shapes.Range(names).Top - pasted.Top
        For Each sh In pasted
            sh.Left = sh.Left + dx: sh.Top = sh.Top + dy
        Next
        Dim previewX As Double, previewY As Double, previewW As Double, previewH As Double
        previewX = pasted(1).Left: previewY = pasted(1).Top
        previewW = previewX + pasted(1).Width: previewH = previewY + pasted(1).Height
        For Each sh In pasted
            previewX = SciMin(previewX, sh.Left): previewY = SciMin(previewY, sh.Top)
            previewW = SciMax(previewW, sh.Left + sh.Width): previewH = SciMax(previewH, sh.Top + sh.Height)
        Next
        previewW = previewW - previewX: previewH = previewH - previewY
        temp.SaveAs SciTemp() & "/asset.pptx", ppSaveAsOpenXMLPresentation
        page.Export SciTemp() & "/asset.png", "PNG", 600, CLng(600 * shgt / sw)
        temp.Close: Set temp = Nothing
        Call SciNative("storeAsset", SciTemp(), SciDecode(args(1)), SciNum(previewX), SciNum(previewY), SciNum(previewW), SciNum(previewH), SciNum(sw), SciNum(shgt))

    Else
        Set temp = Presentations.Open(SciDecode(args(1)), msoTrue, msoFalse, msoTrue)
        If temp.Slides.Count > 0 Then
            Set page = temp.Slides(1)
            If page.Shapes.Count > 0 Then
                page.Shapes.Range.Copy: Set pasted = target.Shapes.Paste
                For Each sh In pasted
                    created.Add sh
                Next
            End If
        End If
        temp.Close: Set temp = Nothing
        SciSelect created
    End If
    Exit Sub
Failed:
    detail = Err.Description
    On Error Resume Next
    If Not temp Is Nothing Then temp.Saved = msoTrue: temp.Close
    On Error GoTo 0
    SciFail detail
End Sub

Public Sub SciAssistant()
    Dim page As Slide, sh As Shape, context As String, txt As String, answer As String, row As Variant, args As Variant
    Dim aspect As MsoTriState, hex As String, rgbValue As Long
    Set page = SciSlide()
    context = "page" & vbTab & SciNum(ActivePresentation.PageSetup.SlideWidth) & vbTab & SciNum(ActivePresentation.PageSetup.SlideHeight) & vbLf
    For Each sh In page.Shapes
        txt = ""
        If sh.HasTextFrame Then txt = sh.TextFrame.TextRange.Text
        context = context & sh.Id & vbTab & SciEncode(sh.Name) & vbTab & SciEncode(txt) & vbTab & IIf(sh.HasTextFrame, "1", "0") & vbTab & _
                  SciNum(sh.Left) & vbTab & SciNum(sh.Top) & vbTab & SciNum(sh.Width) & vbTab & SciNum(sh.Height) & vbLf
    Next
    answer = SciNative("assistant", context)
    If answer = "" Then Exit Sub
    For Each row In Split(answer, vbLf)
        args = Split(row, vbTab)
        If args(0) = "add" Then
            Set sh = page.Shapes.AddTextbox(msoTextOrientationHorizontal, 48, 48, 400, 40)
            sh.TextFrame.TextRange.Text = SciDecode(args(2))
        Else
            For Each sh In page.Shapes
                If sh.Id = Val(args(1)) Then
                    Select Case args(0)
                        Case "replace": sh.TextFrame.TextRange.Text = SciDecode(args(2))
                        Case "move": sh.Left = Val(args(2)): sh.Top = Val(args(3))
                        Case "resize"
                            aspect = sh.LockAspectRatio: sh.LockAspectRatio = msoFalse
                            sh.Width = Val(args(2)): sh.Height = Val(args(3))
                            sh.LockAspectRatio = aspect
                        Case "fontSize": sh.TextFrame.TextRange.Font.Size = Val(args(2))
                        Case "fill", "fontColor"
                            hex = args(2)
                            rgbValue = RGB(CLng("&H" & Mid$(hex, 1, 2)), CLng("&H" & Mid$(hex, 3, 2)), CLng("&H" & Mid$(hex, 5, 2)))
                            If args(0) = "fill" Then
                                sh.Fill.Solid: sh.Fill.Visible = msoTrue: sh.Fill.ForeColor.RGB = rgbValue
                            Else
                                sh.TextFrame.TextRange.Font.Color.RGB = rgbValue
                            End If
                    End Select
                    Exit For
                End If
            Next
        End If
    Next
End Sub
