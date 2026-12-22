Attribute VB_Name = "mod_Tax_Recalc"
' @Title: VAT / GST / 進銷項稅額自動複算
' @Category: closing
' @App: Excel
' @Macro: Recalc_Tax
' @Summary: 複算稅率與稅額差異，標示超過 $0.05 尾數誤差列。
' @Covers: vba_acc_15
' @Updated: 2026-12-20
Option Explicit

'==============================================================
' mod_Tax_Recalc  (covers vba_acc_15)
' Re-compute VAT / GST / input-output tax and flag differences.
'   ActiveSheet, row 1 = header, data from row 2:
'   col A = Ref / invoice
'   col B = Net amount (before tax)
'   col C = Tax rate: 0.05 or 5 (both mean 5%)
'   col D = Tax amount as recorded
'   col E = Gross amount as recorded (optional)
' Output:
'   col F = Expected tax  = Round(B * rate, 2)
'   col G = Tax difference = D - F
'   col H = Gross difference = E - (B + D)   (only if E has a value)
'   Rows with |G| > TOLERANCE or |H| > TOLERANCE are coloured red.
'==============================================================

Private Const FIRST_ROW As Long = 2
Private Const TOLERANCE As Double = 0.05
Private Const CLR_BAD As Long = 13551615

Public Sub Recalc_Tax()
    Dim prevScreen As Boolean
    Dim prevEvents As Boolean
    Dim prevCalc As XlCalculation
    Dim ws As Worksheet
    Dim lastRow As Long
    Dim r As Long
    Dim net As Double
    Dim rate As Double
    Dim tax As Double
    Dim expTax As Double
    Dim tDiff As Double
    Dim gDiff As Double
    Dim hasGross As Boolean
    Dim nBad As Long
    Dim nChecked As Long

    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevCalc = Application.Calculation

    On Error GoTo ErrHandler

    Set ws = ActiveSheet
    lastRow = ws.Cells(ws.Rows.Count, 2).End(xlUp).Row
    If lastRow < FIRST_ROW Then GoTo CleanExit

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    ws.Range("F1:H1").Value = Array("Expected Tax", "Tax Diff", "Gross Diff")
    ws.Range("F1:H1").Font.Bold = True
    ws.Range(ws.Cells(FIRST_ROW, 1), ws.Cells(lastRow, 8)).Interior.Pattern = xlNone
    ws.Range(ws.Cells(FIRST_ROW, 6), ws.Cells(lastRow, 8)).ClearContents

    For r = FIRST_ROW To lastRow
        If IsNum(ws.Cells(r, 2).Value) And IsNum(ws.Cells(r, 3).Value) Then
            nChecked = nChecked + 1
            net = Round(CDbl(ws.Cells(r, 2).Value), 2)
            rate = CDbl(ws.Cells(r, 3).Value)
            If rate > 1 Then rate = rate / 100
            tax = 0
            If IsNum(ws.Cells(r, 4).Value) Then tax = Round(CDbl(ws.Cells(r, 4).Value), 2)
            expTax = Round(net * rate, 2)
            tDiff = Round(tax - expTax, 2)
            ws.Cells(r, 6).Value = expTax
            ws.Cells(r, 7).Value = tDiff

            hasGross = IsNum(ws.Cells(r, 5).Value)
            gDiff = 0
            If hasGross Then
                gDiff = Round(CDbl(ws.Cells(r, 5).Value) - (net + tax), 2)
                ws.Cells(r, 8).Value = gDiff
            End If

            If Abs(tDiff) > TOLERANCE + 0.0000001 Or Abs(gDiff) > TOLERANCE + 0.0000001 Then
                ws.Range(ws.Cells(r, 1), ws.Cells(r, 8)).Interior.Color = CLR_BAD
                nBad = nBad + 1
            End If
        End If
    Next r

    ws.Range(ws.Cells(FIRST_ROW, 6), ws.Cells(lastRow, 8)).NumberFormat = "#,##0.00;[Red]-#,##0.00"
    ws.Columns("F:H").AutoFit

    MsgBox "Lines checked: " & nChecked & vbCrLf & _
           "Lines with difference > " & Format(TOLERANCE, "0.00") & ": " & nBad, vbInformation, "mod_Tax_Recalc"

CleanExit:
    Application.Calculation = prevCalc
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "mod_Tax_Recalc"
    Resume CleanExit
End Sub

Private Function IsNum(ByVal v As Variant) As Boolean
    If IsError(v) Or IsEmpty(v) Then Exit Function
    IsNum = IsNumeric(v)
End Function