Attribute VB_Name = "SciRibbon"
Option Explicit

Private ribbon As Office.IRibbonUI
Private events As SciEvents
Private labelNumber As Long
Private scratch As String

Public Sub Auto_Open()
    Set events = New SciEvents
    Set events.Host = Application
End Sub

Public Sub Auto_Close()
    Set events = Nothing
    Set ribbon = Nothing
    SciCloseStyleCache
End Sub

Public Sub SciLoad(ByVal ui As Office.IRibbonUI)
    Set ribbon = ui
    Auto_Open
End Sub

Public Function SciSetting(ByVal key As String) As String
    Dim initial As String
    Select Case key
        Case "labelIndex"
            If labelNumber < 1 Then labelNumber = 1
            SciSetting = CStr(labelNumber)
            Exit Function
        Case "imgAutoAlign_colNum": initial = "3"
        Case "imgAutoAlign_colSpace": initial = "10"
        Case "imgAutoAlign_rowSpace": initial = "25"
        Case "labelIndexUpdatecheckBox", "toggleBackgroundCheckBox", "excludeTextcheckBox": initial = "1"
        Case "imgAutoAlignAlignTypeDropDown", "imgAutoAlignSortTypeDropDown", "relativePositionOrderDropDown": initial = "0"
    End Select
    ' Mac VBA raises error 5 for a missing setting with an empty default.
    If Len(initial) = 0 Then initial = " "
    SciSetting = Trim$(GetSetting("SlideSCI Mac", "Ribbon", key, initial))
End Function

Public Sub SciSetValue(ByVal key As String, ByVal value As String)
    If key = "labelIndex" Then
        If Not IsNumeric(value) Then SciFail "编号必须为正整数。"
        If CDbl(value) < 1 Or CDbl(value) > 2147483647# Or Fix(CDbl(value)) <> CDbl(value) Then SciFail "编号必须为正整数。"
        labelNumber = CLng(value)
    Else
        If Len(value) = 0 Then value = " "
        SaveSetting "SlideSCI Mac", "Ribbon", key, value
    End If
    If Not ribbon Is Nothing Then ribbon.InvalidateControl "sci_" & key
End Sub

Private Function ControlKey(ByVal control As Office.IRibbonControl) As String
    Dim key As String
    key = control.Id
    If Left$(key, 4) = "sci_" Then key = Mid$(key, 5)
    If Left$(key, 5) = "main_" Then key = Mid$(key, 6)
    ControlKey = key
End Function

Public Sub SciGetText(ByVal control As Office.IRibbonControl, ByRef value)
    value = SciSetting(ControlKey(control))
    If Len(value) = 0 Then value = " "
End Sub

Public Sub SciChange(ByVal control As Office.IRibbonControl, ByVal value As String)
    On Error GoTo Failed
    SciSetValue ControlKey(control), Trim$(value)
    If ControlKey(control) <> "labelIndex" Then
        If ControlKey(control) = "imgAutoAlign_rowSpace" And InStr(value, "≈") > 0 Then
            Dim description As Variant
            description = Split(value, "≈")
            SaveSetting "SlideSCI Mac", "Titles", "size", CStr(Val(description(1)))
        End If
        If SciShapes(0).Count > 0 Then SciLayoutAction "imgAutoAlign"
    End If
    Exit Sub
Failed:
    MsgBox Err.Description, vbExclamation, "SlideSCI"
    If Not ribbon Is Nothing Then ribbon.InvalidateControl control.Id
End Sub

Public Sub SciGetIndex(ByVal control As Office.IRibbonControl, ByRef value)
    value = CLng(Val(SciSetting(ControlKey(control))))
End Sub

Public Sub SciChoose(ByVal control As Office.IRibbonControl, ByVal itemId As String, ByVal index As Integer)
    SciSetValue ControlKey(control), CStr(index)
End Sub

Public Sub SciPressed(ByVal control As Office.IRibbonControl, ByRef value)
    value = (SciSetting(ControlKey(control)) = "1")
End Sub

Public Sub SciToggle(ByVal control As Office.IRibbonControl, ByVal pressed As Boolean)
    SciSetValue ControlKey(control), IIf(pressed, "1", "0")
End Sub

Public Sub SciFail(ByVal message As String)
    Err.Raise vbObjectError + 714, "SlideSCI", message
End Sub

Public Sub SciAction(ByVal control As Office.IRibbonControl)
    On Error GoTo Failed
    SciRun ControlKey(control)
    SciCleanScratch
    Exit Sub
Failed:
    Dim reason As String
    reason = Err.Description
    SciCleanScratch
    MsgBox reason, vbExclamation, "SlideSCI"
End Sub

Public Sub SciRun(ByVal action As String)
    Select Case action
        Case "labelIndexIncreaseButton": SciSetValue "labelIndex", CStr(CDbl(SciSetting("labelIndex")) + 1)
        Case "labelIndexDecreaseButton": SciSetValue "labelIndex", CStr(SciMax(1, CDbl(SciSetting("labelIndex")) - 1))
        Case "imgAutoAlign", "setSpacingButton", "scaleTogether", "selectAllTextBoxesButton": SciLayoutAction action
        Case "alignLeft", "alignRight", "alignTop", "alignBottom", "alignHorizontalCenter", "alignVerticalCenter": SciAlign action
        Case "AddTitleButton", "addTopTitle", "addLabelsButton", "updateLabelsButton", "titleSettingsButton", "labelSettingsButton": SciAnnotate action
        Case "insertPicturesWithSourceButton", "openPictureSourceLocationButton", "exportImageButton", "exportOriginal", "copyOriginal": SciMediaAction action
        Case "pseudoColorButton", "mergeChannelsButton", "scaleBarButton", "createZoomImageButton": SciImagingAction action
        Case "insertMarkdown", "textboxToRichText", "insertEquationButton", "insertLatexSvg", "insertCodeBlockButton": SciContentAction action
        Case "btnShapeLibrary": SciLibrary
        Case "btnAISidebar": SciAssistant
        Case Else: SciTransferAction action
    End Select
End Sub

Public Function SciSlide() As Slide
    If Application.Windows.Count = 0 Then SciFail "请先打开演示文稿，并切换到幻灯片。"
    Set SciSlide = ActiveWindow.View.Slide
End Function

Public Function SciShapes(Optional ByVal minimum As Long = 1) As Collection
    Dim result As New Collection, sel As Selection, item As Shape
    If Application.Windows.Count > 0 Then
        Set sel = ActiveWindow.Selection
        If sel.Type = ppSelectionShapes Or sel.Type = ppSelectionText Then
            Dim items As ShapeRange
            If sel.HasChildShapeRange Then Set items = sel.ChildShapeRange Else Set items = sel.ShapeRange
            For Each item In items
                result.Add item
            Next
        End If
    End If
    If result.Count < minimum Then SciFail "请先在当前页选中所需对象（至少 " & minimum & " 个）。"
    Set SciShapes = result
End Function

Public Function SciOrdered(ByVal items As Collection) As Collection
    If events Is Nothing Then Auto_Open
    Set SciOrdered = events.Ordered(items)
End Function

Public Sub SciSelect(ByVal items As Collection)
    Dim i As Long
    For i = 1 To items.Count
        items(i).Select IIf(i = 1, msoTrue, msoFalse)
    Next
End Sub

Public Function SciMin(ByVal a As Double, ByVal b As Double) As Double
    If a < b Then SciMin = a Else SciMin = b
End Function

Public Function SciMax(ByVal a As Double, ByVal b As Double) As Double
    If a > b Then SciMax = a Else SciMax = b
End Function

Public Function SciEncode(ByVal value As String) As String
    value = Replace(value, "%", "%25")
    value = Replace(value, vbCr, "%0D")
    value = Replace(value, vbLf, "%0A")
    SciEncode = Replace(value, vbTab, "%09")
End Function

Public Function SciDecode(ByVal value As String) As String
    value = Replace(value, "%09", vbTab)
    value = Replace(value, "%0A", vbLf)
    value = Replace(value, "%0D", vbCr)
    SciDecode = Replace(value, "%25", "%")
End Function

Public Function SciNative(ByVal operation As String, ParamArray values() As Variant) As String
    Dim payload As String, value As Variant, answer As String
    payload = operation
    For Each value In values
        payload = payload & vbTab & SciEncode(CStr(value))
    Next
    answer = AppleScriptTask("SlideSCIBridge.scpt", "dispatch", payload)
    If Left$(answer, 1) = "!" Then SciFail Mid$(answer, 2)
    SciNative = answer
End Function

Public Function SciNum(ByVal value As Double) As String
    SciNum = Trim$(Str$(value))
End Function

Public Function SciTemp() As String
    If scratch = "" Then scratch = SciNative("scratch")
    SciTemp = scratch
End Function

Public Sub SciCleanScratch()
    If scratch = "" Then Exit Sub
    On Error Resume Next
    Call SciNative("clean", scratch)
    scratch = ""
End Sub
