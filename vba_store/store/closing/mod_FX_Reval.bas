Attribute VB_Name = "mod_FX_Reval"
' @Title: FX 匯率重估 (Month-End Revaluation)
' @Category: closing
' @App: Excel
' @Macro: Run_FX_Reval
' @Summary: 讀取外幣餘額同 FX Rate 表，自動計出港幣等值、Book Value 同未實現匯兌損益 (Unrealized FX Gain/Loss)。
' @Covers: sug-002, vba_acc_06
' @Updated: 2026-12-20
Option Explicit

'==============================================================
' mod_FX_Reval  (covers sug-002, vba_acc_06)
' Month-end FX revaluation of foreign-currency balances.
'
' Rate sheet "FX_Rates":   col A = Currency (e.g. USD), col B = Closing Rate
'                          (HKD per 1 unit of currency), data from row 2.
' ActiveSheet (balances):  row 1 = header, data from row 2
'                          col A = Account / description (not used)
'                          col B = Currency
'                          col C = Foreign-currency balance (signed: Dr +, Cr -)
'                          col D = Book value in HKD (signed)
' Output written to ActiveSheet:
'                          col E = Closing Rate
'                          col F = Revalued HKD  = Round(C * E, 2)
'                          col G = Unrealised FX Gain/(Loss) = Round(F - D, 2)
' HKD rows use rate 1. Rows whose currency is missing in FX_Rates are
' flagged "NO RATE" in col E and coloured yellow.
'==============================================================

Private Const SH_RATES As String = "FX_Rates"
Private Const BASE_CCY As String = "HKD"
Private Const FIRST_ROW As Long = 2
Private Const COL_CCY As Long = 2          ' B
Private Const COL_FCY As Long = 3          ' C
Private Const COL_BOOK As Long = 4         ' D
Private Const COL_RATE As Long = 5         ' E (output)
Private Const COL_REVAL As Long = 6        ' F (output)
Private Const COL_GL As Long = 7           ' G (output)

Public Sub Run_FX_Reval()
    Dim prevScreen As Boolean
    Dim prevEvents As Boolean
    Dim prevCalc As XlCalculation
    Dim ws As Worksheet
    Dim rates As Object
    Dim lastRow As Long
    Dim data As Variant
    Dim outArr() As Variant
    Dim i As Long
    Dim ccy As String
    Dim rate As Double
    Dim fcy As Double
    Dim book As Double
    Dim reval As Double
    Dim totalGL As Double
    Dim missing As Long

    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevCalc = Application.Calculation

    On Error GoTo ErrHandler

    Set ws = ActiveSheet
    If ws.Name = SH_RATES Then
        MsgBox "Please activate the balances sheet, not " & SH_RATES & ".", vbExclamation, "mod_FX_Reval"
        GoTo CleanExit
    End If

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    Set rates = LoadRates(ActiveWorkbook.Worksheets(SH_RATES))

    lastRow = ws.Cells(ws.Rows.Count, COL_CCY).End(xlUp).Row
    If lastRow < FIRST_ROW Then
        MsgBox "No data found in column B.", vbExclamation, "mod_FX_Reval"
        GoTo CleanExit
    End If

    data = ws.Range(ws.Cells(FIRST_ROW, 1), ws.Cells(lastRow, COL_BOOK)).Value
    ReDim outArr(1 To UBound(data, 1), 1 To 3)

    ws.Range(ws.Cells(FIRST_ROW, COL_RATE), ws.Cells(lastRow, COL_GL)).Interior.Pattern = xlNone

    For i = 1 To UBound(data, 1)
        ccy = UCase$(Trim$(CStr(data(i, COL_CCY))))
        If Len(ccy) > 0 Then
            fcy = NumOrZero(data(i, COL_FCY))
            book = NumOrZero(data(i, COL_BOOK))
            If ccy = BASE_CCY Then
                rate = 1
            ElseIf rates.Exists(ccy) Then
                rate = rates(ccy)
            Else
                rate = 0
            End If

            If rate = 0 Then
                outArr(i, 1) = "NO RATE"
                missing = missing + 1
                ws.Range(ws.Cells(FIRST_ROW + i - 1, COL_RATE), ws.Cells(FIRST_ROW + i - 1, COL_GL)).Interior.Color = vbYellow
            Else
                reval = Round(fcy * rate, 2)
                outArr(i, 1) = rate
                outArr(i, 2) = reval
                outArr(i, 3) = Round(reval - book, 2)
                totalGL = Round(totalGL + outArr(i, 3), 2)
            End If
        End If
    Next i

    ws.Cells(1, COL_RATE).Value = "Closing Rate"
    ws.Cells(1, COL_REVAL).Value = "Revalued HKD"
    ws.Cells(1, COL_GL).Value = "FX Gain/(Loss)"
    ws.Range(ws.Cells(1, COL_RATE), ws.Cells(1, COL_GL)).Font.Bold = True
    ws.Cells(FIRST_ROW, COL_RATE).Resize(UBound(outArr, 1), 3).Value = outArr
    ws.Range(ws.Cells(FIRST_ROW, COL_RATE), ws.Cells(lastRow, COL_RATE)).NumberFormat = "0.000000"
    ws.Range(ws.Cells(FIRST_ROW, COL_REVAL), ws.Cells(lastRow, COL_GL)).NumberFormat = "#,##0.00;[Red](#,##0.00)"
    ws.Range(ws.Cells(1, COL_RATE), ws.Cells(1, COL_GL)).EntireColumn.AutoFit

    MsgBox "FX revaluation done." & vbCrLf & _
           "Total unrealised FX gain/(loss): " & Format(totalGL, "#,##0.00;(#,##0.00)") & vbCrLf & _
           "Rows with no rate: " & missing, vbInformation, "mod_FX_Reval"

CleanExit:
    Application.Calculation = prevCalc
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "mod_FX_Reval"
    Resume CleanExit
End Sub

Private Function LoadRates(ByVal ws As Worksheet) As Object
    Dim d As Object
    Dim lastRow As Long
    Dim r As Long
    Dim ccy As String
    Dim v As Variant

    Set d = CreateObject("Scripting.Dictionary")
    d.CompareMode = vbTextCompare
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    For r = FIRST_ROW To lastRow
        ccy = UCase$(Trim$(CStr(ws.Cells(r, 1).Value)))
        v = ws.Cells(r, 2).Value
        If Len(ccy) > 0 And Not IsError(v) Then
            If IsNumeric(v) And Not IsEmpty(v) Then
                If CDbl(v) > 0 Then d(ccy) = CDbl(v)
            End If
        End If
    Next r
    Set LoadRates = d
End Function

Private Function NumOrZero(ByVal v As Variant) As Double
    If IsError(v) Then Exit Function
    If IsEmpty(v) Then Exit Function
    If IsNumeric(v) Then NumOrZero = CDbl(v)
End Function