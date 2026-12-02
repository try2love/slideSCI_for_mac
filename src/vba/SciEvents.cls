Attribute VB_Name = "SciEvents"
Attribute VB_Base = "0{FCFB3D2A-A0FA-1068-A738-08002B3371B5}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
Option Explicit

Public WithEvents Host As PowerPoint.Application
Private ids As Collection
Private previousSlide As Slide
Private previousWindow As DocumentWindow

Private Sub Host_WindowSelectionChange(ByVal Sel As Selection)
    On Error GoTo ResetOrder
    If Sel.Type <> ppSelectionShapes Then GoTo ResetOrder
    Dim current As Slide, window As DocumentWindow, fresh As New Collection
    Set window = Host.ActiveWindow
    Set current = window.View.Slide
    Dim item As Shape, id As Variant
    If window Is previousWindow And current Is previousSlide Then
        If Not ids Is Nothing Then
            For Each id In ids
                For Each item In Sel.ShapeRange
                    If item.Id = CLng(id) Then fresh.Add id, CStr(id): Exit For
                Next
            Next
        End If
    End If
    For Each item In Sel.ShapeRange
        If Not ContainsId(fresh, item.Id) Then fresh.Add item.Id, CStr(item.Id)
    Next
    Set ids = fresh
    Set previousWindow = window
    Set previousSlide = current
    Exit Sub
ResetOrder:
    Set ids = Nothing
    Set previousSlide = Nothing
    Set previousWindow = Nothing
End Sub

Private Function ContainsId(ByVal known As Collection, ByVal id As Long) As Boolean
    Dim number As Variant
    For Each number In known
        If CLng(number) = id Then ContainsId = True: Exit Function
    Next
End Function

Public Function Ordered(ByVal items As Collection) As Collection
    Dim result As New Collection, used As New Collection, number As Variant, item As Shape
    If Not ids Is Nothing Then
        For Each number In ids
            For Each item In items
                If item.Id = CLng(number) Then
                    result.Add item
                    used.Add number
                    Exit For
                End If
            Next
        Next
    End If
    For Each item In items
        If Not ContainsId(used, item.Id) Then result.Add item
    Next
    Set Ordered = result
End Function
