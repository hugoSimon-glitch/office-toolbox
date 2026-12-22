Attribute VB_Name = "mod_Prepay_Amort"
' @Title: 預付費用 (Prepayment) 攤銷公式自動填入
' @Category: closing
' @App: Excel
' @Macro: Build_Prepay_Schedule
' @Summary: 根據期數自動填寫每月攤銷列與結餘驗證欄。
' @Covers: vba_acc_04
' @Updated: 2026-12-20
Option Explicit

'==============================================================
' mod_Prepay_Amort  (covers vba_acc_04)
' Build a monthly prepayment amortisation grid with a check column.
'   ActiveSheet, row 1 = header, data from row 2:
'   col A = Item / description
'   col B = Total prepaid amount
'   col C = Start date (first month charged)
'   col D = Number of months
' Output on the same sheet:
'   col E = Monthly amount (Round(B / D, 2))
'   col F = Total amortised  (formula = SUM of the grid row)
'   col G = Check            (formula = B - F, must be 0)
'   col I onwards = one column per month-end, earliest start to
'                   latest end; last month takes the rounding plug.
' Assumes a full month's charge in the start month (no daily pro-rata).
'==============================================================

Private Const FIRST_ROW As Long = 2
Private Const COL_AMT As Long = 2      ' B
Private Const COL_START As Long = 3    ' C
Private Const COL_MONTHS As Long = 4   ' D
Private Const COL_MONTHLY As Long = 5  ' E
Private Const COL_TOTAL As Long = 6    ' F
Private Const COL_CHECK As Long = 7    ' G
Private Const COL_GRID As Long = 9     ' I

Public Sub Build_Prepay_Schedule()
    Dim prevScreen As Boolean
    Dim prevEvents As Boolean
    Dim prevCalc As XlCalculation
    Dim ws As Worksheet
    Dim lastRow As Long
    Dim r As Long
    Dim minStart As Date
    Dim maxEnd As Date
    Dim s As Date
    Dim nMonths As Long
    Dim totalCols As Long
    Dim grid() As Variant
    Dim m As Long
    Dim offsetM As Long
    Dim amt As Double
    Dim monthly As Double
    Dim cnt As Long
    Dim bad As Long
    Dim first As Boolean

    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevCalc = Application.Calculation

    On Error GoTo ErrHandler

    Set ws = ActiveSheet
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    If lastRow < FIRST_ROW Then
        MsgBox "No prepayment items found.", vbExclamation, "mod_Prepay_Amort"
        GoTo CleanExit
    End If

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    ' Find the overall month range
    first = True
    For r = FIRST_ROW To lastRow
        If RowIsValid(ws, r) Then
            s = MonthStart(ws.Cells(r, COL_START).Value)
            If first Then
                minStart = s
                maxEnd = DateAdd("m", CLng(ws.Cells(r, COL_MONTHS).Value) - 1, s)
                first = False
            Else
                If s < minStart Then minStart = s
                If DateAdd("m", CLng(ws.Cells(r, COL_MONTHS).Value) - 1, s) > maxEnd Then
                    maxEnd = DateAdd("m", CLng(ws.Cells(r, COL_MONTHS).Value) - 1, s)
                End If
            End If
        End If
    Next r
    If first Then
        MsgBox "No valid rows (need amount, start date and months > 0).", vbExclamation, "mod_Prepay_Amort"
        GoTo CleanExit
    End If

    totalCols = DateDiff("m", minStart, maxEnd) + 1
    ws.Range(ws.Cells(1, COL_MONTHLY), ws.Cells(lastRow, ws.Columns.Count)).ClearContents
    ws.Range(ws.Cells(FIRST_ROW, 1), ws.Cells(lastRow, COL_CHECK)).Interior.Pattern = xlNone

    ' Header row
    ws.Cells(1, COL_MONTHLY).Value = "Monthly"
    ws.Cells(1, COL_TOTAL).Value = "Total Amortised"
    ws.Cells(1, COL_CHECK).Value = "Check (B - F)"
    For m = 0 To totalCols - 1
        ws.Cells(1, COL_GRID + m).Value = DateSerial(Year(minStart), Month(minStart) + m + 1, 0)
    Next m
    ws.Range(ws.Cells(1, COL_GRID), ws.Cells(1, COL_GRID + totalCols - 1)).NumberFormat = "mmm-yy"
    ws.Rows(1).Font.Bold = True

    ReDim grid(1 To lastRow - FIRST_ROW + 1, 1 To totalCols)
    For r = FIRST_ROW To lastRow
        If RowIsValid(ws, r) Then
            amt = Round(CDbl(ws.Cells(r, COL_AMT).Value), 2)
            cnt = CLng(ws.Cells(r, COL_MONTHS).Value)
            monthly = Round(amt / cnt, 2)
            offsetM = DateDiff("m", minStart, MonthStart(ws.Cells(r, COL_START).Value))
            For m = 1 To cnt
                If m < cnt Then
                    grid(r - FIRST_ROW + 1, offsetM + m) = monthly
                Else
                    grid(r - FIRST_ROW + 1, offsetM + m) = Round(amt - monthly * (cnt - 1), 2)
                End If
            Next m
            ws.Cells(r, COL_MONTHLY).Value = monthly
            ws.Cells(r, COL_TOTAL).Formula = "=ROUND(SUM(" & ws.Range(ws.Cells(r, COL_GRID), ws.Cells(r, COL_GRID + totalCols - 1)).Address(False, False) & "),2)"
            ws.Cells(r, COL_CHECK).Formula = "=ROUND(" & ws.Cells(r, COL_AMT).Address(False, False) & "-" & ws.Cells(r, COL_TOTAL).Address(False, False) & ",2)"
        ElseIf Len(Trim$(CStr(ws.Cells(r, 1).Value))) > 0 Then
            ws.Range(ws.Cells(r, 1), ws.Cells(r, COL_CHECK)).Interior.Color = vbYellow
            bad = bad + 1
        End If
    Next r

    ws.Cells(FIRST_ROW, COL_GRID).Resize(UBound(grid, 1), totalCols).Value = grid
    ws.Range(ws.Cells(FIRST_ROW, COL_MONTHLY), ws.Cells(lastRow, COL_GRID + totalCols - 1)).NumberFormat = "#,##0.00;[Red]-#,##0.00"
    Application.Calculate
    ws.Range(ws.Cells(1, COL_MONTHLY), ws.Cells(1, COL_GRID + totalCols - 1)).EntireColumn.AutoFit

    MsgBox "Schedule built for " & totalCols & " month(s)." & vbCrLf & _
           "Rows skipped (yellow, missing data): " & bad, vbInformation, "mod_Prepay_Amort"

CleanExit:
    Application.Calculation = prevCalc
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "mod_Prepay_Amort"
    Resume CleanExit
End Sub

Private Function RowIsValid(ByVal ws As Worksheet, ByVal r As Long) As Boolean
    Dim a As Variant
    Dim s As Variant
    Dim n As Variant
    a = ws.Cells(r, COL_AMT).Value
    s = ws.Cells(r, COL_START).Value
    n = ws.Cells(r, COL_MONTHS).Value
    If IsError(a) Or IsError(s) Or IsError(n) Then Exit Function
    If IsEmpty(a) Or IsEmpty(n) Then Exit Function
    If Not IsNumeric(a) Or Not IsNumeric(n) Then Exit Function
    If Not IsDate(s) Then Exit Function
    If CLng(n) <= 0 Then Exit Function
    RowIsValid = True
End Function

Private Function MonthStart(ByVal d As Variant) As Date
    MonthStart = DateSerial(Year(CDate(d)), Month(CDate(d)), 1)
End Function