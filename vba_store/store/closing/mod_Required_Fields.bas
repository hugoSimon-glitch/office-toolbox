Attribute VB_Name = "mod_Required_Fields"
' @Title: 一鍵檢查並高亮空白必填欄位
' @Covers: vba2_xl_16
' @Summary: 自動標紅指定必填欄位嘅空格並回報缺漏總數。
' @Category: closing
' @App: Excel
' @Macro: Check_Required_Fields / Clear_Required_Highlight
' @Updated: 2026-12-20
Option Explicit

'==============================================================
' Click inside a table that has a header row and run.
' Required columns are found by header name from REQUIRED_HEADERS
' (comma list, not case-sensitive). If none of them is in the
' table, you are asked to type the header names.
' Every blank (or spaces-only) cell in a required column is filled
' red. A message gives the number of blanks per column, and the
' first row with a gap is selected.
' Clear_Required_Highlight removes the red fill from the table.
'==============================================================

' ---- Settings ----
Private Const REQUIRED_HEADERS As String = "Date,Account,Amount,Description,Invoice No.,Customer,Supplier"
Private Const CLR_MISS As Long = 13551615

Public Sub Check_Required_Fields()
    Dim prevScreen As Boolean
    Dim prevEvents As Boolean
    Dim tbl As Range, c As Range
    Dim heads As Variant, h As Variant
    Dim j As Long, cnt As Long, total As Long
    Dim msg As String, typed As Variant
    Dim firstGap As Range
    Dim found As Boolean

    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    On Error GoTo ErrHandler

    Set tbl = ActiveCell.CurrentRegion
    If tbl.Rows.Count < 2 Then
        MsgBox "Click inside a table with a header row.", vbExclamation, "mod_Required_Fields"
        GoTo CleanExit
    End If
    heads = Split(REQUIRED_HEADERS, ",")
    For j = 1 To tbl.Columns.Count
        For Each h In heads
            If StrComp(Trim$(CStr(tbl.Cells(1, j).Value)), Trim$(h), vbTextCompare) = 0 Then found = True
        Next h
    Next j
    If Not found Then
        typed = Application.InputBox("Required column headers (comma-separated):", "mod_Required_Fields", Type:=2)
        If VarType(typed) = vbBoolean Then GoTo CleanExit
        heads = Split(CStr(typed), ",")
    End If
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    For j = 1 To tbl.Columns.Count
        For Each h In heads
            If Len(Trim$(h)) > 0 And StrComp(Trim$(CStr(tbl.Cells(1, j).Value)), Trim$(h), vbTextCompare) = 0 Then
                cnt = 0
                For Each c In tbl.Columns(j).Cells.Offset(1, 0).Resize(tbl.Rows.Count - 1, 1)
                    If Len(Trim$(CStr(c.Value))) = 0 And Not IsError(c.Value) Then
                        c.Interior.Color = CLR_MISS
                        cnt = cnt + 1
                        If firstGap Is Nothing Then Set firstGap = c
                    End If
                Next c
                msg = msg & vbCrLf & "  " & tbl.Cells(1, j).Value & ": " & cnt
                total = total + cnt
            End If
        Next h
    Next j
    If Len(msg) = 0 Then
        MsgBox "None of those headers is in this table.", vbExclamation, "mod_Required_Fields"
        GoTo CleanExit
    End If
    Application.ScreenUpdating = True
    If Not firstGap Is Nothing Then firstGap.Select
    MsgBox total & " blank required cell(s):" & msg, IIf(total > 0, vbExclamation, vbInformation), "mod_Required_Fields"

CleanExit:
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "mod_Required_Fields"
    Resume CleanExit
End Sub

Public Sub Clear_Required_Highlight()
    Dim c As Range
    On Error GoTo ErrHandler
    For Each c In ActiveCell.CurrentRegion.Cells
        If c.Interior.Color = CLR_MISS Then c.Interior.Pattern = xlNone
    Next c
    Exit Sub
ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "mod_Required_Fields"
End Sub