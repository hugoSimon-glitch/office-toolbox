Attribute VB_Name = "mod_TB_MappingCheck"
' @Title: TB 科目映射 P&L / BS 分類檢查
' @Category: closing
' @App: Excel
' @Macro: Check_TB_Mapping
' @Summary: 檢查 Trial Balance 有冇漏填 Account Mapping 嘅新科目。
' @Covers: vba_acc_12
' @Updated: 2026-12-20
Option Explicit

'==============================================================
' mod_TB_MappingCheck  (covers vba_acc_12)
' Check the Trial Balance for accounts that have no P&L / BS mapping.
'   Sheet "TB",      row 1 = header, data from row 2:
'                    col A = Account code, col B = Account name,
'                    col C = Balance (Dr +, Cr -)
'   Sheet "Mapping", row 1 = header, data from row 2:
'                    col A = Account code, col B = FS line,
'                    col C = Statement ("PL" or "BS")
' Output:
'   TB col D = FS line, col E = Statement (looked up), unmapped rows red
'   Sheet "TB_Unmapped" lists unmapped accounts with balances
'   Message shows TB total (should be 0) and mapped PL / BS totals.
'==============================================================

Private Const SH_TB As String = "TB"
Private Const SH_MAP As String = "Mapping"
Private Const SH_OUT As String = "TB_Unmapped"
Private Const FIRST_ROW As Long = 2
Private Const CLR_BAD As Long = 13551615

Public Sub Check_TB_Mapping()
    Dim prevScreen As Boolean
    Dim prevEvents As Boolean
    Dim prevCalc As XlCalculation
    Dim wb As Workbook
    Dim wsTB As Worksheet
    Dim wsMap As Worksheet
    Dim wsOut As Worksheet
    Dim mapLine As Object
    Dim mapType As Object
    Dim lastRow As Long
    Dim r As Long
    Dim code As String
    Dim bal As Double
    Dim tbTotal As Double
    Dim plTotal As Double
    Dim bsTotal As Double
    Dim outRow As Long
    Dim nBad As Long
    Dim unmappedAmt As Double

    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevCalc = Application.Calculation

    On Error GoTo ErrHandler

    Set wb = ActiveWorkbook
    Set wsTB = wb.Worksheets(SH_TB)
    Set wsMap = wb.Worksheets(SH_MAP)

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    Set mapLine = CreateObject("Scripting.Dictionary")
    Set mapType = CreateObject("Scripting.Dictionary")
    mapLine.CompareMode = vbTextCompare
    mapType.CompareMode = vbTextCompare
    lastRow = wsMap.Cells(wsMap.Rows.Count, 1).End(xlUp).Row
    For r = FIRST_ROW To lastRow
        code = Trim$(CellText(wsMap.Cells(r, 1).Value))
        If Len(code) > 0 And Len(Trim$(CellText(wsMap.Cells(r, 2).Value))) > 0 Then
            mapLine(code) = Trim$(CellText(wsMap.Cells(r, 2).Value))
            mapType(code) = UCase$(Trim$(CellText(wsMap.Cells(r, 3).Value)))
        End If
    Next r

    Set wsOut = GetOrCreateSheet(wb, SH_OUT)
    wsOut.Cells.Clear
    wsOut.Range("A1:C1").Value = Array("Account code", "Account name", "Balance")
    wsOut.Range("A1:C1").Font.Bold = True
    outRow = 1

    lastRow = wsTB.Cells(wsTB.Rows.Count, 1).End(xlUp).Row
    wsTB.Range("D1:E1").Value = Array("FS Line", "Statement")
    wsTB.Range("D1:E1").Font.Bold = True
    wsTB.Range(wsTB.Cells(FIRST_ROW, 1), wsTB.Cells(lastRow, 5)).Interior.Pattern = xlNone

    For r = FIRST_ROW To lastRow
        code = Trim$(CellText(wsTB.Cells(r, 1).Value))
        If Len(code) > 0 Then
            bal = 0
            If IsNumeric(wsTB.Cells(r, 3).Value) And Not IsError(wsTB.Cells(r, 3).Value) Then bal = Round(CDbl(wsTB.Cells(r, 3).Value), 2)
            tbTotal = Round(tbTotal + bal, 2)
            If mapLine.Exists(code) Then
                wsTB.Cells(r, 4).Value = mapLine(code)
                wsTB.Cells(r, 5).Value = mapType(code)
                If mapType(code) = "PL" Then plTotal = Round(plTotal + bal, 2)
                If mapType(code) = "BS" Then bsTotal = Round(bsTotal + bal, 2)
            Else
                wsTB.Cells(r, 4).Value = "UNMAPPED"
                wsTB.Cells(r, 5).ClearContents
                wsTB.Range(wsTB.Cells(r, 1), wsTB.Cells(r, 5)).Interior.Color = CLR_BAD
                outRow = outRow + 1
                wsOut.Cells(outRow, 1).NumberFormat = "@"
                wsOut.Cells(outRow, 1).Value = code
                wsOut.Cells(outRow, 2).Value = wsTB.Cells(r, 2).Value
                wsOut.Cells(outRow, 3).Value = bal
                nBad = nBad + 1
                unmappedAmt = Round(unmappedAmt + bal, 2)
            End If
        End If
    Next r

    wsOut.Columns(3).NumberFormat = "#,##0.00;(#,##0.00)"
    wsOut.Columns("A:C").AutoFit
    wsTB.Columns("D:E").AutoFit

    MsgBox "Unmapped accounts: " & nBad & " (balance " & Format(unmappedAmt, "#,##0.00") & ")" & vbCrLf & _
           "TB total (should be 0): " & Format(tbTotal, "#,##0.00") & vbCrLf & _
           "Mapped PL total (profit if negative): " & Format(plTotal, "#,##0.00") & vbCrLf & _
           "Mapped BS total: " & Format(bsTotal, "#,##0.00"), _
           IIf(nBad > 0 Or tbTotal <> 0, vbExclamation, vbInformation), "mod_TB_MappingCheck"

CleanExit:
    Application.Calculation = prevCalc
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "mod_TB_MappingCheck"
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

Private Function CellText(ByVal v As Variant) As String
    If IsError(v) Then Exit Function
    CellText = CStr(v)
End Function