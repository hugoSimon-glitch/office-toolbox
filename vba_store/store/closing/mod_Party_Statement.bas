Attribute VB_Name = "mod_Party_Statement"
' @Title: AP / AR 客戶彙總對賬單產生器
' @Category: closing
' @App: Excel
' @Macro: Build_Party_Statements
' @Summary: 按客戶分組生成含期初、本期及未結發票嘅對賬表。
' @Covers: vba_acc_09
' @Updated: 2026-12-20
Option Explicit

'==============================================================
' mod_Party_Statement  (covers vba_acc_09)
' Customer / vendor statements: opening balance, period movements,
' closing balance and the list of open invoices, one block per party.
'   Sheet "Ledger", row 1 = header, data from row 2:
'   col A = Party (customer / vendor name)
'   col B = Date
'   col C = Doc No.
'   col D = Description
'   col E = Amount (+ = invoice / debit, - = payment / credit)
'   col F = Open? ("Y" = invoice still unpaid; anything else = settled)
' You enter the period start and end dates.
' Output sheet "Party_Statements": one block per party with a page
' break between parties, ready to print or PDF.
'==============================================================

Private Const SH_LEDGER As String = "Ledger"
Private Const SH_OUT As String = "Party_Statements"
Private Const FIRST_ROW As Long = 2

Public Sub Build_Party_Statements()
    Dim prevScreen As Boolean
    Dim prevEvents As Boolean
    Dim prevCalc As XlCalculation
    Dim wsL As Worksheet
    Dim wsO As Worksheet
    Dim data As Variant
    Dim lastRow As Long
    Dim parties As Object
    Dim i As Long
    Dim p As Variant
    Dim dFrom As Date
    Dim dTo As Date
    Dim txt As String
    Dim r As Long
    Dim opening As Double
    Dim closing As Double
    Dim dt As Date
    Dim amt As Double
    Dim startRow As Long
    Dim openTotal As Double

    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevCalc = Application.Calculation

    On Error GoTo ErrHandler

    txt = InputBox("Period START date (yyyy-mm-dd):", "mod_Party_Statement", Format(DateSerial(Year(Date), Month(Date), 1), "yyyy-mm-dd"))
    If Not IsDate(txt) Then GoTo CleanExit
    dFrom = CDate(txt)
    txt = InputBox("Period END date (yyyy-mm-dd):", "mod_Party_Statement", Format(DateSerial(Year(Date), Month(Date) + 1, 0), "yyyy-mm-dd"))
    If Not IsDate(txt) Then GoTo CleanExit
    dTo = CDate(txt)
    If dTo < dFrom Then
        MsgBox "End date is before start date.", vbExclamation, "mod_Party_Statement"
        GoTo CleanExit
    End If

    Set wsL = ActiveWorkbook.Worksheets(SH_LEDGER)
    lastRow = wsL.Cells(wsL.Rows.Count, 1).End(xlUp).Row
    If lastRow < FIRST_ROW Then GoTo CleanExit

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    data = wsL.Range(wsL.Cells(FIRST_ROW, 1), wsL.Cells(lastRow, 6)).Value
    Set parties = CreateObject("Scripting.Dictionary")
    parties.CompareMode = vbTextCompare
    For i = 1 To UBound(data, 1)
        If Len(Trim$(CStr(data(i, 1)))) > 0 Then
            If Not parties.Exists(Trim$(CStr(data(i, 1)))) Then parties.Add Trim$(CStr(data(i, 1))), 1
        End If
    Next i

    Set wsO = GetOrCreateSheet(ActiveWorkbook, SH_OUT)
    wsO.Cells.Clear
    wsO.ResetAllPageBreaks
    r = 1

    For Each p In parties.Keys
        startRow = r
        opening = 0
        closing = 0
        openTotal = 0

        For i = 1 To UBound(data, 1)
            If StrComp(Trim$(CStr(data(i, 1))), p, vbTextCompare) = 0 And IsDate(data(i, 2)) And IsNumeric(data(i, 5)) Then
                If CDate(data(i, 2)) < dFrom Then opening = Round(opening + CDbl(data(i, 5)), 2)
            End If
        Next i

        wsO.Cells(r, 1).Value = "Statement of Account"
        wsO.Cells(r, 1).Font.Bold = True
        wsO.Cells(r, 1).Font.Size = 14
        r = r + 1
        wsO.Cells(r, 1).Value = "Party:"
        wsO.Cells(r, 2).Value = p
        r = r + 1
        wsO.Cells(r, 1).Value = "Period:"
        wsO.Cells(r, 2).Value = Format(dFrom, "yyyy-mm-dd") & " to " & Format(dTo, "yyyy-mm-dd")
        r = r + 2
        wsO.Range(wsO.Cells(r, 1), wsO.Cells(r, 5)).Value = Array("Date", "Doc No.", "Description", "Amount", "Balance")
        wsO.Range(wsO.Cells(r, 1), wsO.Cells(r, 5)).Font.Bold = True
        wsO.Range(wsO.Cells(r, 1), wsO.Cells(r, 5)).Borders(xlEdgeBottom).LineStyle = xlContinuous
        r = r + 1
        wsO.Cells(r, 3).Value = "Opening balance"
        wsO.Cells(r, 5).Value = opening
        closing = opening
        r = r + 1

        For i = 1 To UBound(data, 1)
            If StrComp(Trim$(CStr(data(i, 1))), p, vbTextCompare) = 0 And IsDate(data(i, 2)) And IsNumeric(data(i, 5)) Then
                dt = CDate(data(i, 2))
                If dt >= dFrom And dt <= dTo Then
                    amt = Round(CDbl(data(i, 5)), 2)
                    closing = Round(closing + amt, 2)
                    wsO.Cells(r, 1).Value = dt
                    wsO.Cells(r, 2).NumberFormat = "@"
                    wsO.Cells(r, 2).Value = CStr(data(i, 3))
                    wsO.Cells(r, 3).Value = data(i, 4)
                    wsO.Cells(r, 4).Value = amt
                    wsO.Cells(r, 5).Value = closing
                    r = r + 1
                End If
            End If
        Next i

        wsO.Cells(r, 3).Value = "Closing balance"
        wsO.Cells(r, 5).Value = closing
        wsO.Range(wsO.Cells(r, 3), wsO.Cells(r, 5)).Font.Bold = True
        wsO.Range(wsO.Cells(r, 4), wsO.Cells(r, 5)).Borders(xlEdgeTop).LineStyle = xlContinuous
        r = r + 2

        wsO.Cells(r, 1).Value = "Open invoices at " & Format(dTo, "yyyy-mm-dd")
        wsO.Cells(r, 1).Font.Bold = True
        r = r + 1
        For i = 1 To UBound(data, 1)
            If StrComp(Trim$(CStr(data(i, 1))), p, vbTextCompare) = 0 And IsDate(data(i, 2)) And IsNumeric(data(i, 5)) Then
                If UCase$(Trim$(CStr(data(i, 6)))) = "Y" And CDate(data(i, 2)) <= dTo Then
                    wsO.Cells(r, 1).Value = CDate(data(i, 2))
                    wsO.Cells(r, 2).NumberFormat = "@"
                    wsO.Cells(r, 2).Value = CStr(data(i, 3))
                    wsO.Cells(r, 3).Value = data(i, 4)
                    wsO.Cells(r, 4).Value = Round(CDbl(data(i, 5)), 2)
                    wsO.Cells(r, 5).Value = CLng(dTo - CDate(data(i, 2))) & " days"
                    openTotal = Round(openTotal + CDbl(data(i, 5)), 2)
                    r = r + 1
                End If
            End If
        Next i
        wsO.Cells(r, 3).Value = "Total open"
        wsO.Cells(r, 4).Value = openTotal
        wsO.Range(wsO.Cells(r, 3), wsO.Cells(r, 4)).Font.Bold = True

        wsO.Range(wsO.Cells(startRow, 1), wsO.Cells(r, 1)).NumberFormat = "yyyy-mm-dd"
        wsO.Range(wsO.Cells(startRow, 4), wsO.Cells(r, 5)).NumberFormat = "#,##0.00;(#,##0.00)"
        wsO.Cells(startRow + 1, 2).NumberFormat = "@"
        r = r + 2
        wsO.HPageBreaks.Add Before:=wsO.Cells(r, 1)
    Next p

    wsO.Columns("A:E").AutoFit
    wsO.Activate
    MsgBox parties.Count & " statement(s) built on sheet " & SH_OUT & ".", vbInformation, "mod_Party_Statement"

CleanExit:
    Application.Calculation = prevCalc
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "mod_Party_Statement"
    Resume CleanExit
End Sub

Private Function GetOrCreateSheet(ByVal wb As Workbook, ByVal sheetName As String) As Worksheet
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = wb.Worksheets(sheetName)
    On Error GoTo 0
    If ws Is Nothing Then
        Set ws = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
        ws.Name = sheetName
    End If
    Set GetOrCreateSheet = ws
End Function