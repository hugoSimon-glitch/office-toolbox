Attribute VB_Name = "mod_FA_Depreciation"
' @Title: 固定資產折舊表一鍵重算 (SL / DB)
' @Category: closing
' @App: Excel
' @Macro: Recalc_FA_Depreciation
' @Summary: 按資產清單自動更新本期折舊、累計折舊及 NBV。
' @Covers: vba_acc_11
' @Updated: 2026-12-20
Option Explicit

'==============================================================
' mod_FA_Depreciation  (covers vba_acc_11)
' Recalculate the fixed-asset register for a period: accumulated
' depreciation brought forward, charge for the period, accumulated
' depreciation carried forward and NBV.
'   Sheet "FA_Register", row 1 = header, data from row 2:
'   col A = Asset ID         col B = Description
'   col C = Cost             col D = Acquisition date
'   col E = Useful life (years)
'   col F = Residual value (blank = 0)
'   col G = Method: "SL" (straight line) or "DB" (declining balance)
'   col H = DB annual rate (e.g. 0.25). Blank = 2 / useful life.
'   col M = Disposal date (optional; no charge after that month)
' Convention: a full month's charge in the month of acquisition, none in
' the month of disposal. DB uses NBV at the start of each asset year.
' Output: col I = Acc. dep b/f, J = Charge for period, K = Acc. dep c/f,
'         col L = NBV. Totals in the row below the last asset.
'==============================================================

Private Const SH_FA As String = "FA_Register"
Private Const FIRST_ROW As Long = 2
Private Const COL_COST As Long = 3
Private Const COL_ACQ As Long = 4
Private Const COL_LIFE As Long = 5
Private Const COL_RES As Long = 6
Private Const COL_METHOD As Long = 7
Private Const COL_RATE As Long = 8
Private Const COL_BF As Long = 9
Private Const COL_CHG As Long = 10
Private Const COL_CF As Long = 11
Private Const COL_NBV As Long = 12
Private Const COL_DISP As Long = 13

Public Sub Recalc_FA_Depreciation()
    Dim prevScreen As Boolean
    Dim prevEvents As Boolean
    Dim prevCalc As XlCalculation
    Dim ws As Worksheet
    Dim lastRow As Long
    Dim r As Long
    Dim txt As String
    Dim pStart As Date
    Dim pEnd As Date
    Dim bf As Double
    Dim cf As Double
    Dim cost As Double
    Dim tBF As Double
    Dim tChg As Double
    Dim tCF As Double
    Dim tNBV As Double
    Dim nBad As Long

    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevCalc = Application.Calculation

    On Error GoTo ErrHandler

    txt = InputBox("Period START date (yyyy-mm-dd):", "mod_FA_Depreciation", Format(DateSerial(Year(Date), 4, 1), "yyyy-mm-dd"))
    If Not IsDate(txt) Then GoTo CleanExit
    pStart = CDate(txt)
    txt = InputBox("Period END date (yyyy-mm-dd):", "mod_FA_Depreciation", Format(DateSerial(Year(Date) + 1, 3, 31), "yyyy-mm-dd"))
    If Not IsDate(txt) Then GoTo CleanExit
    pEnd = CDate(txt)
    If pEnd < pStart Then GoTo CleanExit

    Set ws = ActiveWorkbook.Worksheets(SH_FA)
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    ' drop an old totals row written by this macro
    If Trim$(CStr(ws.Cells(lastRow, 1).Value)) = "TOTAL" Then
        ws.Rows(lastRow).ClearContents
        lastRow = lastRow - 1
    End If
    If lastRow < FIRST_ROW Then GoTo CleanExit

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    ws.Range(ws.Cells(1, COL_BF), ws.Cells(1, COL_NBV)).Value = Array("Acc Dep b/f", "Charge " & Format(pStart, "yyyy-mm-dd") & " to " & Format(pEnd, "yyyy-mm-dd"), "Acc Dep c/f", "NBV")
    ws.Range(ws.Cells(1, COL_BF), ws.Cells(1, COL_NBV)).Font.Bold = True
    ws.Range(ws.Cells(FIRST_ROW, 1), ws.Cells(lastRow, COL_NBV)).Interior.Pattern = xlNone

    For r = FIRST_ROW To lastRow
        If RowIsValid(ws, r) Then
            cost = Round(CDbl(ws.Cells(r, COL_COST).Value), 2)
            bf = AccumDep(ws, r, pStart - 1)
            cf = AccumDep(ws, r, pEnd)
            ws.Cells(r, COL_BF).Value = bf
            ws.Cells(r, COL_CHG).Value = Round(cf - bf, 2)
            ws.Cells(r, COL_CF).Value = cf
            ws.Cells(r, COL_NBV).Value = Round(cost - cf, 2)
            tBF = tBF + bf
            tChg = tChg + Round(cf - bf, 2)
            tCF = tCF + cf
            tNBV = tNBV + Round(cost - cf, 2)
        ElseIf Len(Trim$(CStr(ws.Cells(r, 1).Value))) > 0 Then
            ws.Range(ws.Cells(r, 1), ws.Cells(r, COL_NBV)).Interior.Color = vbYellow
            nBad = nBad + 1
        End If
    Next r

    ws.Cells(lastRow + 1, 1).Value = "TOTAL"
    ws.Cells(lastRow + 1, COL_BF).Value = Round(tBF, 2)
    ws.Cells(lastRow + 1, COL_CHG).Value = Round(tChg, 2)
    ws.Cells(lastRow + 1, COL_CF).Value = Round(tCF, 2)
    ws.Cells(lastRow + 1, COL_NBV).Value = Round(tNBV, 2)
    ws.Rows(lastRow + 1).Font.Bold = True
    ws.Range(ws.Cells(FIRST_ROW, COL_BF), ws.Cells(lastRow + 1, COL_NBV)).NumberFormat = "#,##0.00;(#,##0.00)"
    ws.Range(ws.Cells(1, COL_BF), ws.Cells(1, COL_NBV)).EntireColumn.AutoFit

    MsgBox "Depreciation recalculated." & vbCrLf & _
           "Charge for period: " & Format(tChg, "#,##0.00") & vbCrLf & _
           "Rows skipped (yellow, missing data): " & nBad, vbInformation, "mod_FA_Depreciation"

CleanExit:
    Application.Calculation = prevCalc
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "mod_FA_Depreciation"
    Resume CleanExit
End Sub

' Accumulated depreciation from acquisition up to and including the
' month of asAt.
Private Function AccumDep(ByVal ws As Worksheet, ByVal r As Long, ByVal asAt As Date) As Double
    Dim cost As Double
    Dim res As Double
    Dim life As Double
    Dim acq As Date
    Dim method As String
    Dim rate As Double
    Dim nMonths As Long
    Dim lastMonth As Date
    Dim m As Long
    Dim acc As Double
    Dim yearOpenNBV As Double
    Dim chg As Double
    Dim dispVal As Variant

    cost = Round(CDbl(ws.Cells(r, COL_COST).Value), 2)
    res = 0
    If IsNumeric(ws.Cells(r, COL_RES).Value) And Not IsEmpty(ws.Cells(r, COL_RES).Value) Then res = Round(CDbl(ws.Cells(r, COL_RES).Value), 2)
    life = CDbl(ws.Cells(r, COL_LIFE).Value)
    acq = DateSerial(Year(CDate(ws.Cells(r, COL_ACQ).Value)), Month(CDate(ws.Cells(r, COL_ACQ).Value)), 1)
    method = UCase$(Trim$(CStr(ws.Cells(r, COL_METHOD).Value)))

    lastMonth = DateSerial(Year(asAt), Month(asAt), 1)
    dispVal = ws.Cells(r, COL_DISP).Value
    If IsDate(dispVal) Then
        ' no charge in the month of disposal
        If DateSerial(Year(CDate(dispVal)), Month(CDate(dispVal)), 1) - 1 < lastMonth Then
            lastMonth = DateSerial(Year(CDate(dispVal)), Month(CDate(dispVal)) - 1, 1)
        End If
    End If
    If lastMonth < acq Then Exit Function
    nMonths = DateDiff("m", acq, lastMonth) + 1

    If method = "DB" Then
        rate = 0
        If IsNumeric(ws.Cells(r, COL_RATE).Value) And Not IsEmpty(ws.Cells(r, COL_RATE).Value) Then rate = CDbl(ws.Cells(r, COL_RATE).Value)
        If rate <= 0 Then rate = 2 / life
        acc = 0
        For m = 1 To nMonths
            If (m - 1) Mod 12 = 0 Then yearOpenNBV = cost - acc
            chg = yearOpenNBV * rate / 12
            If cost - acc - chg < res Then chg = cost - acc - res
            If chg <= 0 Then Exit For
            acc = acc + chg
        Next m
        AccumDep = Round(acc, 2)
    Else
        If nMonths > life * 12 Then nMonths = CLng(life * 12)
        AccumDep = Round((cost - res) / (life * 12) * nMonths, 2)
    End If
End Function

Private Function RowIsValid(ByVal ws As Worksheet, ByVal r As Long) As Boolean
    Dim v As Variant
    v = ws.Cells(r, COL_COST).Value
    If IsError(v) Or IsEmpty(v) Or Not IsNumeric(v) Then Exit Function
    v = ws.Cells(r, COL_ACQ).Value
    If IsError(v) Or Not IsDate(v) Then Exit Function
    v = ws.Cells(r, COL_LIFE).Value
    If IsError(v) Or IsEmpty(v) Or Not IsNumeric(v) Then Exit Function
    If CDbl(v) <= 0 Then Exit Function
    v = ws.Cells(r, COL_METHOD).Value
    If IsError(v) Then Exit Function
    If UCase$(Trim$(CStr(v))) <> "SL" And UCase$(Trim$(CStr(v))) <> "DB" Then Exit Function
    RowIsValid = True
End Function