Attribute VB_Name = "mod_Merge_Columns"
' @Title: 雙欄文字智能合併 (保留日期格式)
' @Covers: vba2_xl_02
' @Summary: 將選取嘅多欄資料安全合併並自訂分隔符號。
' @Category: files
' @App: Excel
' @Macro: Merge_Selected_Columns
' @Updated: 2026-12-20
Option Explicit

'==============================================================
' Select two or more columns (e.g. B2:D500) and run.
' Each row's cells are joined left to right using what the cell
' SHOWS (.Text), so 31/12/2026 stays 31/12/2026 and 1,234.50 stays
' 1,234.50 instead of becoming 46387 or 1234.5.
' You are asked for the separator (default " - ") and whether to
' skip blank cells. Result goes into the first empty column to the
' right of the selection (nothing is overwritten); the original
' columns are kept. Cells showing #### are widened first.
'==============================================================

' ---- Settings ----
Private Const DEFAULT_SEP As String = " - "

Public Sub Merge_Selected_Columns()
    Dim prevScreen As Boolean
    Dim prevEvents As Boolean
    Dim rng As Range, rw As Range, c As Range
    Dim sepV As Variant
    Dim skipBlank As Boolean
    Dim outCol As Long, r As Long
    Dim s As String, t As String
    Dim ws As Worksheet

    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    On Error GoTo ErrHandler

    If TypeName(Selection) <> "Range" Then GoTo CleanExit
    Set rng = Selection.Areas(1)
    If rng.Columns.Count < 2 Then
        MsgBox "Select at least two columns.", vbExclamation, "mod_Merge_Columns"
        GoTo CleanExit
    End If
    Set ws = rng.Worksheet
    Set rng = Intersect(rng, ws.UsedRange)
    If rng Is Nothing Then GoTo CleanExit
    sepV = Application.InputBox("Separator:", "mod_Merge_Columns", DEFAULT_SEP, Type:=2)
    If VarType(sepV) = vbBoolean Then GoTo CleanExit
    skipBlank = (MsgBox("Skip blank cells?", vbYesNo + vbQuestion, "mod_Merge_Columns") = vbYes)
    Application.ScreenUpdating = False
    Application.EnableEvents = False

    rng.Columns.AutoFit
    outCol = rng.Column + rng.Columns.Count
    Do While Application.WorksheetFunction.CountA(ws.Columns(outCol)) > 0
        outCol = outCol + 1
    Loop
    For Each rw In rng.Rows
        s = ""
        For Each c In rw.Cells
            t = c.Text
            If Not (skipBlank And Len(Trim$(t)) = 0) Then
                If Len(s) > 0 Or (Not skipBlank And c.Column > rw.Column) Then s = s & CStr(sepV)
                s = s & t
            End If
        Next c
        r = rw.Row
        ws.Cells(r, outCol).NumberFormat = "@"
        ws.Cells(r, outCol).Value = s
    Next rw
    ws.Columns(outCol).AutoFit
    MsgBox rng.Rows.Count & " row(s) joined into column " & Split(ws.Cells(1, outCol).Address, "$")(1) & ".", _
           vbInformation, "mod_Merge_Columns"

CleanExit:
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "mod_Merge_Columns"
    Resume CleanExit
End Sub