Attribute VB_Name = "SciAnnotations"
Option Explicit

Public Sub SciAnnotate(ByVal action As String)
    Dim title As Boolean, section As String, keys As Variant, defaults As Variant
    title = (action = "titleSettingsButton" Or action = "AddTitleButton" Or action = "addTopTitle")
    If title Then
        section = "Titles"
        keys = Array("text", "font", "size", "distance", "center", "group")
        defaults = Array("图片标题", "微软雅黑", "14", "0", "1", "0")
    Else
        section = "Labels"
        keys = Array("template", "font", "size", "dx", "dy", "bold")
        defaults = Array("A", "Arial", "12", "-20", "-7", "1")
    End If
    Dim values(0 To 5) As String, i As Long, response As String, fields As Variant
    For i = 0 To 5
        values(i) = GetSetting("SlideSCI Mac", section, keys(i), defaults(i))
    Next
    If action = "labelSettingsButton" Or action = "titleSettingsButton" Then
        response = SciNative(section, values(0), values(1), values(2), values(3), values(4), values(5))
        If response = "" Then Exit Sub
        fields = Split(response, vbTab)
        For i = 0 To 5
            SaveSetting "SlideSCI Mac", section, keys(i), SciDecode(CStr(fields(i)))
        Next
        Exit Sub
    End If
    Dim page As Slide, selected As Collection, sorted As Collection, result As New Collection
    Dim item As Shape, box As Shape, y As Double, start As Long, index As Long, fs As Double
    Set page = SciSlide(): Set selected = SciShapes(): fs = CDbl(values(2))
    If title Then
        For Each item In selected
            If action = "AddTitleButton" Then y = item.Top + item.Height + CDbl(values(3)) Else y = item.Top - fs * 2 - CDbl(values(3))
            Set box = page.Shapes.AddTextbox(msoTextOrientationHorizontal, item.Left, y, item.Width, fs * 2)
            With box.TextFrame
                .TextRange.Text = values(0)
                .TextRange.Font.Size = fs: .TextRange.Font.Name = values(1): .TextRange.Font.NameFarEast = values(1)
                .TextRange.ParagraphFormat.Alignment = IIf(values(4) = "1", ppAlignCenter, ppAlignLeft)
                .WordWrap = msoTrue: .AutoSize = ppAutoSizeShapeToFitText
            End With
            box.Width = item.Width: box.Left = item.Left
            If values(5) = "1" Then
                Set box = page.Shapes.Range(Array(item.Name, box.Name)).Group
            End If
            result.Add box
        Next
    Else
        If action = "updateLabelsButton" Then
            Dim textBoxes As New Collection
            For Each item In selected
                If item.Type = msoTextBox Then textBoxes.Add item
            Next
            Set selected = textBoxes
            If selected.Count = 0 Then SciFail "请选择要更新编号的标签文本框。"
        End If
        Set sorted = SciRows(selected): start = CLng(SciSetting("labelIndex"))
        If CDbl(start) + sorted.Count > 2147483647# Then SciFail "编号超出范围。"
        For Each item In sorted
            If action = "addLabelsButton" Then
                Set box = page.Shapes.AddTextbox(msoTextOrientationHorizontal, item.Left + CDbl(values(3)), item.Top + CDbl(values(4)), 1, 2 * fs)
            Else
                Set box = item
            End If
            With box.TextFrame
                .WordWrap = msoFalse: .AutoSize = ppAutoSizeShapeToFitText
                .TextRange.Text = LabelText(values(0), start + index)
                .TextRange.Font.Name = values(1): .TextRange.Font.NameFarEast = values(1)
                .TextRange.Font.Size = fs: .TextRange.Font.Bold = IIf(values(5) = "1", msoTrue, msoFalse)
            End With
            result.Add box: index = index + 1
        Next
        If SciSetting("labelIndexUpdatecheckBox") = "1" Then SciSetValue "labelIndex", CStr(start + index)
    End If
    SciSelect result
End Sub

Private Function LabelText(ByVal pattern As String, ByVal index As Long) As String
    Dim kind As String, value As String, alphabet As String
    kind = Replace(Replace(pattern, "(", ""), ")", "")
    Select Case kind
        Case "1": value = CStr(index)
        Case "a": alphabet = "abcdefghijklmnopqrstuvwxyz"
        Case "一": alphabet = "一二三四五六七八九十"
        Case "①": alphabet = "①②③④⑤⑥⑦⑧⑨⑩"
        Case "Ⅰ": alphabet = "ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩ"
        Case Else: alphabet = "ABCDEFGHIJKLMNOPQRSTUVWXYZ"
    End Select
    If Len(alphabet) > 0 Then value = Mid$(alphabet, 1 + ((index - 1) Mod Len(alphabet)), 1)
    LabelText = Replace(pattern, kind, value, 1, 1, vbBinaryCompare)
End Function
