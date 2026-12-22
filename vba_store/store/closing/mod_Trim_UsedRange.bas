Attribute VB_Name = "mod_Trim_UsedRange"
' @Title: 一鍵移除所有隱藏空白列與空白欄
' @Category: closing
' @App: Excel
' @Macro: Trim_All_Sheets
' @Summary: 清理尾端多餘空格，大幅縮細檔案體積。
' @Covers: vba_xl_04
' @Updated: 2026-12-20
Option Explicit

'==============================================================
' mod_Trim_UsedRange  (covers vba_xl_04)
' Shrink bloated workbooks: for every worksheet in the active workbook
'   1. delete all rows / columns after the last cell that holds data
'      (this resets the "used range" that makes files big and slow)
'   2. delete rows / columns INSIDE the data that are hidden AND
'      completely blank (set DELETE_HIDDEN_BLANK = False to skip)
' Cells with only formatting (no value / formula) count as blank.
' Protected sheets are skipped. Save the file afterwards to see the
' size drop. Make a backup first (see mod_Backup_Workbook).
'==============================================================

Private Const DELETE_HIDDEN_BLANK As Boolean = True

Public Sub Trim_All_Sheets()
    Dim prevScreen As Boolean
    Dim prevEvents As Boolean
    Dim prevCalc As XlCalculation
    Dim ws As Worksheet
    Dim lastR As Long
    Dim lastC As Long
    Dim r As Long
    Dim c As Long
    Dim nRows As Long
    Dim nCols As Long
    Dim nSkip As Long
    Dim f As Range
    Dim dummy As Long
    Dim curName As String

    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevCalc = Application.Calculation

    On Error GoTo ErrHandler

    If MsgBox("Delete blank trailing rows/columns (and hidden blank ones) on every sheet?" & vbCrLf & _
              "Please keep a backup copy.", vbOKCancel + vbQuestion, "mod_Trim_UsedRange") <> vbOK Then GoTo CleanExit

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    For Each ws In ActiveWorkbook.Worksheets
        curName = ws.Name
        If ws.ProtectContents Then
            nSkip = nSkip + 1
        Else
            Set f = ws.Cells.Find(What:="*", LookIn:=xlFormulas, SearchOrder:=xlByRows, SearchDirection:=xlPrevious)
            If f Is Nothing Then
                lastR = 0
            Else
                lastR = f.Row
            End If
            Set f = ws.Cells.Find(What:="*", LookIn:=xlFormulas, SearchOrder:=xlByColumns, SearchDirection:=xlPrevious)
            If f Is Nothing Then
                lastC = 0
            Else
                lastC = f.Column
            End If

            ' 1. trailing rows / columns
            If lastR < ws.UsedRange.Row + ws.UsedRange.Rows.Count - 1 Then
                ws.Range(ws.Rows(lastR + 1), ws.Rows(ws.Rows.Count)).Delete
            End If
            If lastC < ws.UsedRange.Column + ws.UsedRange.Columns.Count - 1 Then
                ws.Range(ws.Columns(lastC + 1), ws.Columns(ws.Columns.Count)).Delete
            End If

            ' 2. hidden + blank inside the data (bottom-up so indexes stay valid)
            If DELETE_HIDDEN_BLANK And lastR > 0 Then
                For r = lastR To 1 Step -1
                    If ws.Rows(r).Hidden Then
                        If Application.WorksheetFunction.CountA(ws.Rows(r)) = 0 Then
                            ws.Rows(r).Delete
                            nRows = nRows + 1
                        End If
                    End If
                Next r
                For c = lastC To 1 Step -1
                    If ws.Columns(c).Hidden Then
                        If Application.WorksheetFunction.CountA(ws.Columns(c)) = 0 Then
                            ws.Columns(c).Delete
                            nCols = nCols + 1
                        End If
                    End If
                Next c
            End If
            dummy = ws.UsedRange.Rows.Count     ' forces Excel to recalc the used range
        End If
    Next ws

    MsgBox "Done. Hidden blank rows deleted: " & nRows & ", columns: " & nCols & vbCrLf & _
           "Protected sheets skipped: " & nSkip & vbCrLf & "Save the workbook to shrink the file.", _
           vbInformation, "mod_Trim_UsedRange"

CleanExit:
    Application.Calculation = prevCalc
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description & vbCrLf & _
           "Sheet: " & curName, vbCritical, "mod_Trim_UsedRange"
    Resume CleanExit
End Sub