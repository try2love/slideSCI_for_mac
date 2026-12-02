Attribute VB_Name = "SciLayout"
Option Explicit

Public Function SciSort(ByVal items As Collection, ByVal vertical As Boolean) As Collection
    Dim result As New Collection, item As Shape, other As Shape, at As Long, precedes As Boolean
    For Each item In items
        For at = 1 To result.Count
            Set other = result(at)
            If vertical Then
                precedes = item.Top < other.Top Or (item.Top = other.Top And item.Left < other.Left)
            Else
                precedes = item.Left < other.Left Or (item.Left = other.Left And item.Top < other.Top)
            End If
            If precedes Then Exit For
        Next
        If at > result.Count Then result.Add item Else result.Add item, Before:=at
    Next
    Set SciSort = result
End Function

Public Function SciRows(ByVal items As Collection) As Collection
    Dim groups As New Collection, result As New Collection, row As Collection, sorted As Collection
    Dim tops() As Double, ends() As Double, used() As Boolean, item As Shape, i As Long, j As Long, first As Long
    If items.Count = 0 Then Set SciRows = result: Exit Function
    ReDim tops(1 To items.Count): ReDim ends(1 To items.Count): ReDim used(1 To items.Count)
    For Each item In items
        For i = 1 To groups.Count
            If SciMin(ends(i), item.Top + item.Height) - SciMax(tops(i), item.Top) >= item.Height / 2 Then Exit For
        Next
        If i > groups.Count Then
            Set row = New Collection
            groups.Add row
            tops(i) = item.Top: ends(i) = item.Top + item.Height
        End If
        groups(i).Add item
        tops(i) = SciMin(tops(i), item.Top)
        ends(i) = SciMax(ends(i), item.Top + item.Height)
    Next
    For i = 1 To groups.Count
        first = 0
        For j = 1 To groups.Count
            If Not used(j) Then
                If first = 0 Then
                    first = j
                ElseIf tops(j) < tops(first) Then
                    first = j
                End If
            End If
        Next
        used(first) = True
        Set sorted = SciSort(groups(first), False)
        For Each item In sorted
            result.Add item
        Next
    Next
    Set SciRows = result
End Function

Public Sub SciAlign(ByVal action As String)
    Dim items As Collection, item As Shape, ref As Shape
    Set items = SciOrdered(SciShapes()): Set ref = items(1)
    Dim x As Double, y As Double, w As Double, h As Double
    If items.Count = 1 Then
        w = ActivePresentation.PageSetup.SlideWidth: h = ActivePresentation.PageSetup.SlideHeight
    Else
        x = ref.Left: y = ref.Top: w = ref.Width: h = ref.Height
    End If
    For Each item In items
        Select Case action
            Case "alignLeft": item.Left = x
            Case "alignHorizontalCenter": item.Left = x + (w - item.Width) / 2
            Case "alignRight": item.Left = x + w - item.Width
            Case "alignTop": item.Top = y
            Case "alignVerticalCenter": item.Top = y + (h - item.Height) / 2
            Case "alignBottom": item.Top = y + h - item.Height
        End Select
    Next
End Sub

Public Function SciNumber(ByVal value As String, ByVal field As String) As Double
    If Not IsNumeric(value) Then SciFail field & "需要数值。"
    SciNumber = CDbl(value)
End Function

Public Sub SciLayoutAction(ByVal action As String)
    Dim items As Collection, item As Shape, answer As String, args As Variant
    Select Case action
        Case "selectAllTextBoxesButton"
            Set items = New Collection
            For Each item In SciSlide.Shapes
                If item.Type = msoTextBox Or (item.Type = msoPlaceholder And item.HasTextFrame = msoTrue) Then items.Add item
            Next
            If items.Count = 0 Then SciFail "当前页没有文本框。"
            SciSelect items
        Case "imgAutoAlign": ArrangePictures
        Case "setSpacingButton"
            Set items = SciOrdered(SciShapes(2))
            answer = SciNative("spacing", CStr(items.Count))
            If answer = "" Then Exit Sub
            Dim spacingAction As Variant
            For Each spacingAction In Split(answer, vbLf)
                args = Split(spacingAction, vbTab)
                SetSpacing items, CInt(args(0)), CDbl(args(1)) * 72 / 2.54
            Next
        Case "scaleTogether"
            Set items = SciShapes()
            answer = SciNative("scale", CStr(items.Count))
            If answer <> "" Then ScaleSelection items, CDbl(answer) / 100
    End Select
End Sub

Private Sub SetSpacing(ByVal items As Collection, ByVal mode As Integer, ByVal gap As Double)
    Dim vertical As Boolean, seq As Collection, ref As Shape, item As Shape
    Dim i As Long, anchor As Long, total As Double, cursor As Double, origin As Double, positions() As Double
    Set ref = items(1): vertical = ((mode Mod 2) = 1): Set seq = SciSort(items, vertical)
    ReDim positions(1 To seq.Count)
    For i = 1 To seq.Count
        Set item = seq(i)
        If item.Id = ref.Id Then anchor = i
        If vertical Then total = total + item.Height Else total = total + item.Width
    Next
    If mode > 1 Then
        If seq.Count < 3 Then SciFail "均匀分布需要至少三个对象。"
        If vertical Then
            gap = (seq(seq.Count).Top + seq(seq.Count).Height - seq(1).Top - total) / (seq.Count - 1)
        Else
            gap = (seq(seq.Count).Left + seq(seq.Count).Width - seq(1).Left - total) / (seq.Count - 1)
        End If
        anchor = 1
    End If
    For i = 1 To seq.Count
        positions(i) = cursor
        If vertical Then cursor = cursor + seq(i).Height + gap Else cursor = cursor + seq(i).Width + gap
    Next
    If vertical Then origin = seq(anchor).Top Else origin = seq(anchor).Left
    For i = 1 To seq.Count
        If vertical Then seq(i).Top = origin + positions(i) - positions(anchor) Else seq(i).Left = origin + positions(i) - positions(anchor)
    Next
End Sub

Private Function SizeInPoints(ByVal key As String) As Double
    Dim value As String
    value = Trim$(Replace(Replace(LCase$(SciSetting(key)), "cm", ""), "厘米", ""))
    If value <> "" Then SizeInPoints = SciNumber(value, "图像尺寸") * 72 / 2.54
    If SizeInPoints < 0 Then SciFail "图像尺寸不能小于零。"
End Function

Private Sub ArrangePictures()
    Dim raw As Collection, items As New Collection, item As Shape, skip As Boolean
    Dim cols As Long, n As Double, gap As Double, rowGap As Double, w As Double, h As Double, mode As Long
    n = SciNumber(SciSetting("imgAutoAlign_colNum"), "列数量")
    If n < 1 Or n <> Fix(n) Then SciFail "列数量必须为正整数。"
    gap = SciNumber(SciSetting("imgAutoAlign_colSpace"), "列间距")
    If SciSetting("imgAutoAlign_rowSpace") = "" Then rowGap = gap Else rowGap = SciNumber(Split(SciSetting("imgAutoAlign_rowSpace"), "(")(0), "行间距")
    If gap < 0 Or rowGap < 0 Then SciFail "行列间距不能小于零。"
    w = SizeInPoints("imgWidthEditBpx"): h = SizeInPoints("imgHeightEditBox")
    mode = CLng(SciSetting("imgAutoAlignAlignTypeDropDown"))
    Set raw = SciOrdered(SciShapes())
    For Each item In raw
        skip = item.Type = msoAutoShape Or item.Type = msoTextBox Or item.Type = msoMedia
        If Not skip Or SciSetting("excludeTextcheckBox") = "0" Then
            If item.Width <= 0 Or item.Height <= 0 Then SciFail "选区包含零尺寸对象。"
            items.Add item
        End If
    Next
    If items.Count = 0 Then SciFail "当前选区没有可排列对象，请选中图片或关闭「排除文框、形状」。"
    If SciSetting("imgAutoAlignSortTypeDropDown") = "0" Then Set items = SciRows(items)
    cols = CLng(SciMin(n, items.Count))
    Dim widths() As Double, ys() As Double, x As Double, y As Double, startX As Double, startY As Double
    Dim largestH As Double, ratio As Double, newW As Double, newH As Double, normalH As Double, normalW As Double
    Dim i As Long, col As Long, j As Long, aspect As MsoTriState
    ReDim widths(0 To cols - 1): ReDim ys(0 To cols - 1)
    startX = items(1).Left: startY = items(1).Top
    normalH = items(1).Height: normalW = items(1).Width
    If w > 0 Then normalW = w
    For i = 1 To items.Count
        Set item = items(i): ratio = item.Width / item.Height: newW = w: newH = h
        If mode = 2 Then newW = normalW: newH = 0
        If mode = 1 And w = 0 And h = 0 Then newH = normalH
        If newW > 0 Or newH > 0 Then
            If newW = 0 Then newW = newH * ratio
            If newH = 0 Then newH = newW / ratio
            aspect = item.LockAspectRatio: item.LockAspectRatio = msoFalse
            item.Width = newW: item.Height = newH
            item.LockAspectRatio = aspect
        End If
        col = (i - 1) Mod cols: widths(col) = SciMax(widths(col), item.Width)
    Next
    x = startX: y = startY
    For i = 1 To items.Count
        Set item = items(i): col = (i - 1) Mod cols
        If mode = 2 Then
            col = 0
            For j = 1 To cols - 1
                If ys(j) < ys(col) Then col = j
            Next
            item.Left = startX + col * (normalW + gap): item.Top = startY + ys(col)
            ys(col) = ys(col) + item.Height + rowGap
        Else
            If col = 0 And i > 1 Then x = startX: y = y + largestH + rowGap: largestH = 0
            item.Left = x: item.Top = y: largestH = SciMax(largestH, item.Height)
            If mode = 0 Then x = x + widths(col) + gap Else x = x + item.Width + gap
        End If
    Next
End Sub

Private Sub ScaleSelection(ByVal items As Collection, ByVal factor As Double)
    Dim item As Shape, x As Double, y As Double, left As Double, top As Double, w As Double, h As Double, aspect As MsoTriState
    If factor <= 0 Then SciFail "缩放比例必须大于零。"
    x = items(1).Left: y = items(1).Top
    For Each item In items
        x = SciMin(x, item.Left): y = SciMin(y, item.Top)
    Next
    For Each item In items
        Dim ranges As New Collection, sizes As New Collection, i As Long
        Set ranges = New Collection: Set sizes = New Collection
        GatherRuns item, ranges, sizes
        left = item.Left: top = item.Top: w = item.Width: h = item.Height
        aspect = item.LockAspectRatio: item.LockAspectRatio = msoFalse
        item.Width = w * factor: item.Height = h * factor
        item.Left = x + (left - x) * factor: item.Top = y + (top - y) * factor
        item.LockAspectRatio = aspect
        For i = 1 To ranges.Count
            ranges(i).Font.Size = CSng(sizes(i) * factor)
        Next
    Next
End Sub

Private Sub GatherRuns(ByVal item As Shape, ByVal runs As Collection, ByVal sizes As Collection)
    Dim child As Shape, run As TextRange, i As Long
    If item.Type = msoGroup Then
        For Each child In item.GroupItems
            GatherRuns child, runs, sizes
        Next
    ElseIf item.HasTextFrame = msoTrue Then
        If item.TextFrame.HasText Then
            For i = 1 To item.TextFrame.TextRange.Runs.Count
                Set run = item.TextFrame.TextRange.Runs(i)
                runs.Add run: sizes.Add run.Font.Size
            Next
        End If
    End If
End Sub
