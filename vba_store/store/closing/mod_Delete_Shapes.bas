Attribute VB_Name = "mod_Delete_Shapes"
' @Title: 批量刪除選定範圍內嘅圖片與圖案物件
' @Covers: vba2_xl_12
' @Summary: 清理從網頁貼上殘留嘅隱藏 Shapes，解決檔案卡頓。
' @Category: closing
' @App: Excel
' @Macro: Delete_Shapes_In_Selection / Delete_All_Shapes_On_Sheet
' @Updated: 2026-12-20
Option Explicit

'==============================================================
' Cleans up leftover objects pasted from web pages or e-mails
' (tiny invisible pictures, text boxes, check boxes) that slow a
' file down.
'   Delete_Shapes_In_Selection  shapes whose top-left cell is in
'                               the selected range
'   Delete_All_Shapes_On_Sheet  every shape on the active sheet
' Charts, slicers, form buttons with a macro assigned and comment
' boxes are kept unless the matching setting below is False.
' You see the count and confirm before anything is deleted
' (Ctrl+Z cannot undo a macro, so save first if unsure).
'==============================================================

' ---- Settings ----
Private Const KEEP_CHARTS As Boolean = True
Private Const KEEP_SLICERS As Boolean = True
Private Const KEEP_MACRO_BUTTONS As Boolean = True

Public Sub Delete_Shapes_In_Selection()
    If TypeName(Selection) <> "Range" Then
        MsgBox "Select a range of cells first.", vbExclamation, "mod_Delete_Shapes"
        Exit Sub
    End If
    DeleteShapes Selection
End Sub

Public Sub Delete_All_Shapes_On_Sheet()
    DeleteShapes Nothing
End Sub

Private Sub DeleteShapes(ByVal area As Range)
    Dim prevScreen As Boolean
    Dim ws As Worksheet
    Dim shp As Shape
    Dim victims As Collection
    Dim i As Long

    prevScreen = Application.ScreenUpdating
    On Error GoTo ErrHandler
    Set ws = ActiveSheet
    Set victims = New Collection
    For Each shp In ws.Shapes
        If KeepShape(shp) Then GoTo NextShape
        If Not area Is Nothing Then
            If Intersect(shp.TopLeftCell, area) Is Nothing Then GoTo NextShape
        End If
        victims.Add shp.Name
NextShape:
    Next shp
    If victims.Count = 0 Then
        MsgBox "No shapes to delete.", vbInformation, "mod_Delete_Shapes"
        GoTo CleanExit
    End If
    If MsgBox("Delete " & victims.Count & " shape(s) from '" & ws.Name & "'?", vbYesNo + vbQuestion, "mod_Delete_Shapes") <> vbYes Then GoTo CleanExit
    Application.ScreenUpdating = False
    For i = 1 To victims.Count
        ws.Shapes(victims(i)).Delete
    Next i
    MsgBox victims.Count & " shape(s) deleted.", vbInformation, "mod_Delete_Shapes"

CleanExit:
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "mod_Delete_Shapes"
    Resume CleanExit
End Sub

Private Function KeepShape(ByVal shp As Shape) As Boolean
    Dim onAct As String
    If shp.Type = msoComment Then KeepShape = True: Exit Function
    If KEEP_CHARTS And shp.HasChart Then KeepShape = True: Exit Function
    If KEEP_SLICERS And shp.Type = msoSlicer Then KeepShape = True: Exit Function
    If KEEP_MACRO_BUTTONS Then
        On Error Resume Next
        onAct = shp.OnAction
        On Error GoTo 0
        If Len(onAct) > 0 Then KeepShape = True
    End If
End Function