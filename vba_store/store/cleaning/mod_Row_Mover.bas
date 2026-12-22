Attribute VB_Name = "mod_Row_Mover"
' @Title: 資料列快速上移下移
' @Covers: n300_vba_126
' @Summary: 選取一列或多列後按鍵上移或下移，保留格式同公式。
' @Category: cleaning
' @App: Excel
' @Macro: Move_Rows_Up / Move_Rows_Down
' @Tags: Excel 效率
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Select one or more rows and run Move_Rows_Up or Move_Rows_Down. Whole
' rows move by one with their formats and formulas; your clipboard is
' not used. Row 1 is treated as the header and never moves.
' To use keys: Developer, Macros, Options, for example Ctrl+Shift+U.
'==============================================================

Private Const MOD_NAME As String = "mod_Row_Mover"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Move_Rows_Up()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Move_Rows_Up

CleanExit:
    Application.DisplayAlerts = prevAlerts
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    If Err.Number = USER_STOP Then
        If Len(Err.Description) > 0 Then MsgBox Err.Description, vbExclamation, MOD_NAME
    Else
        MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, MOD_NAME
    End If
    Resume CleanExit
End Sub

Private Sub Run_Move_Rows_Up()
    Move_ -1
End Sub

Public Sub Move_Rows_Down()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Move_Rows_Down

CleanExit:
    Application.DisplayAlerts = prevAlerts
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    If Err.Number = USER_STOP Then
        If Len(Err.Description) > 0 Then MsgBox Err.Description, vbExclamation, MOD_NAME
    Else
        MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, MOD_NAME
    End If
    Resume CleanExit
End Sub

Private Sub Run_Move_Rows_Down()
    Move_ 1
End Sub

Private Sub Move_(ByVal d As Long)
    Dim ws As Worksheet, a As Long, b As Long, c As Long, n As Long
    If TypeName(Selection) <> "Range" Then Fail "Select the rows first."
    If Selection.Areas.Count > 1 Then Fail "Select rows that are next to each other."
    Set ws = ActiveSheet
    If ws.ListObjects.Count > 0 Then
        If Not Intersect(Selection, ws.ListObjects(1).Range) Is Nothing Then Fail "This does not work inside an Excel table. Convert the table to a range first."
    End If
    If ws.FilterMode Then Fail "Clear the filter first."
    a = Selection.Row
    b = a + Selection.Rows.Count - 1
    c = Selection.Column
    n = Selection.Columns.Count
    If a = 1 Then Fail "The header row does not move."
    If d < 0 Then
        If a = 2 Then Fail "These rows are already at the top."
        ' The row above goes below the block
        ws.Rows(b + 1).Insert
        ws.Rows(a - 1).Cut ws.Rows(b + 1)
        ws.Rows(a - 1).Delete
    Else
        If b >= LastRow(ws) Then Fail "These rows are already at the bottom."
        ws.Rows(a).Insert
        ws.Rows(b + 2).Cut ws.Rows(a)
        ws.Rows(b + 2).Delete
    End If
    Application.Goto ws.Cells(a + d, c).Resize(b - a + 1, n)
End Sub

' ---- Shared helpers ----

Private Sub Fail(ByVal msg As String)
    Err.Raise USER_STOP, MOD_NAME, msg
End Sub

Private Function LastRow(ByVal ws As Worksheet) As Long
    Dim c As Range
    Set c = ws.Cells.Find("*", ws.Cells(1, 1), xlFormulas, xlPart, xlByRows, xlPrevious)
    LastRow = 1
    If Not c Is Nothing Then LastRow = c.Row
End Function
