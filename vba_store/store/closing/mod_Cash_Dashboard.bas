Attribute VB_Name = "mod_Cash_Dashboard"
' @Title: 月度現金收支分類彙總 Dashboard
' @Covers: vba2_acc_17
' @Summary: 自動按收支類別整理月度現金流小計與結餘。
' @Category: closing
' @App: Excel
' @Macro: Build_Cash_Dashboard
' @Updated: 2026-12-20
Option Explicit

'==============================================================
' Sheet "Cash_Txn", row 1 = header, data from row 2:
'   A = Date, B = Category (e.g. Sales receipts, Rent, Salaries),
'   C = Amount (money in +, money out -)
' Output sheet "Cash_Dashboard":
'   months across (yyyy-mm), categories down, in two blocks
'   CASH IN and CASH OUT with subtotals, then Net cash flow,
'   Opening balance, Closing balance per month, and a chart of the
'   closing balance. You are asked for the opening cash balance.
'==============================================================

' ---- Settings ----
Private Const SH_IN As String = "Cash_Txn"
Private Const SH_OUT As String = "Cash_Dashboard"
Private Const NUM_FMT As String = "#,##0;[Red](#,##0);-"

Public Sub Build_Cash_Dashboard()
    Dim prevScreen As Boolean
    Dim prevEvents As Boolean
    Dim prevCalc As XlCalculation
    Dim wsIn As Worksheet, ws As Worksheet
    Dim data As Variant
    Dim lastRow As Long, i As Long, j As Long, r As Long, c As Long
    Dim months As Object, catIn As Object, catOut As Object, cell As Object
    Dim m As String, cat As String, key As String
    Dim amt As Double
    Dim mKeys As Variant, k As Variant
    Dim opening As Variant
    Dim rowIn As Long, rowOut As Long, rowNet As Long, rowOpen As Long, rowClose As Long
    Dim co As ChartObject

    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevCalc = Application.Calculation
    On Error GoTo ErrHandler

    Set wsIn = GetSheet(ActiveWorkbook, SH_IN)
    If wsIn Is Nothing Then
        MsgBox "Add a sheet '" & SH_IN & "' with Date (A), Category (B), Amount (C).", vbExclamation, "mod_Cash_Dashboard"
        GoTo CleanExit
    End If
    lastRow = wsIn.Cells(wsIn.Rows.Count, 1).End(xlUp).Row
    If lastRow < 2 Then
        MsgBox "No transactions on " & SH_IN & ".", vbExclamation, "mod_Cash_Dashboard"
        GoTo CleanExit
    End If
    opening = Application.InputBox("Opening cash balance at the start of the first month:", "Opening balance", 0, Type:=1)
    If VarType(opening) = vbBoolean Then GoTo CleanExit
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    Set months = CreateObject("Scripting.Dictionary")
    Set catIn = CreateObject("Scripting.Dictionary")
    Set catOut = CreateObject("Scripting.Dictionary")
    Set cell = CreateObject("Scripting.Dictionary")
    data = wsIn.Range("A2:C" & lastRow).Value
    For i = 1 To UBound(data, 1)
        If IsDate(data(i, 1)) And IsNumeric(data(i, 3)) And Not IsEmpty(data(i, 3)) Then
            m = Format$(CDate(data(i, 1)), "yyyy-mm")
            cat = Trim$(CStr(data(i, 2)))
            If Len(cat) = 0 Then cat = "(no category)"
            amt = CDbl(data(i, 3))
            months(m) = 1
            If amt >= 0 Then catIn(cat) = 1 Else catOut(cat) = 1
            key = IIf(amt >= 0, "IN|", "OUT|") & cat & "|" & m
            cell(key) = Round(cell(key) + amt, 2)
        End If
    Next i
    If months.Count = 0 Then
        MsgBox "No rows with a date in A and an amount in C.", vbExclamation, "mod_Cash_Dashboard"
        GoTo CleanExit
    End If
    mKeys = SortedKeys(months)

    Set ws = GetSheet(ActiveWorkbook, SH_OUT)
    If ws Is Nothing Then
        Set ws = ActiveWorkbook.Worksheets.Add(After:=ActiveWorkbook.Worksheets(ActiveWorkbook.Worksheets.Count))
        ws.Name = SH_OUT
    End If
    ws.Cells.Clear
    For Each co In ws.ChartObjects
        co.Delete
    Next co
    ws.Range("A1").Value = "Cash flow dashboard"
    ws.Range("A1").Font.Bold = True
    ws.Range("A1").Font.Size = 14
    ws.Cells(3, 1).Value = "Category"
    For j = 0 To UBound(mKeys)
        ws.Cells(3, 2 + j).Value = "'" & mKeys(j)
    Next j
    ws.Cells(3, 3 + UBound(mKeys)).Value = "Total"
    ws.Rows(3).Font.Bold = True
    r = 4
    ws.Cells(r, 1).Value = "CASH IN"
    ws.Cells(r, 1).Font.Bold = True
    rowIn = WriteBlock(ws, r + 1, catIn, cell, "IN|", mKeys)
    r = rowIn + 2
    ws.Cells(r, 1).Value = "CASH OUT"
    ws.Cells(r, 1).Font.Bold = True
    rowOut = WriteBlock(ws, r + 1, catOut, cell, "OUT|", mKeys)
    rowNet = rowOut + 2
    rowOpen = rowNet + 1
    rowClose = rowNet + 2
    ws.Cells(rowNet, 1).Value = "Net cash flow"
    ws.Cells(rowOpen, 1).Value = "Opening balance"
    ws.Cells(rowClose, 1).Value = "Closing balance"
    For j = 0 To UBound(mKeys) + 1
        c = 2 + j
        ws.Cells(rowNet, c).Formula = "=" & ws.Cells(rowIn, c).Address(False, False) & "+" & ws.Cells(rowOut, c).Address(False, False)
        If j <= UBound(mKeys) Then
            If j = 0 Then
                ws.Cells(rowOpen, c).Value = CDbl(opening)
            Else
                ws.Cells(rowOpen, c).Formula = "=" & ws.Cells(rowClose, c - 1).Address(False, False)
            End If
            ws.Cells(rowClose, c).Formula = "=" & ws.Cells(rowOpen, c).Address(False, False) & "+" & ws.Cells(rowNet, c).Address(False, False)
        End If
    Next j
    ws.Range(ws.Cells(rowNet, 1), ws.Cells(rowClose, 1)).Font.Bold = True
    ws.Range(ws.Cells(4, 2), ws.Cells(rowClose, 3 + UBound(mKeys))).NumberFormat = NUM_FMT
    ws.Columns.AutoFit
    Application.Calculation = xlCalculationAutomatic
    Set co = ws.ChartObjects.Add(Left:=ws.Cells(rowClose + 2, 1).Left, Top:=ws.Cells(rowClose + 2, 1).Top, Width:=480, Height:=220)
    co.Chart.ChartType = xlLineMarkers
    co.Chart.SetSourceData ws.Range(ws.Cells(rowClose, 2), ws.Cells(rowClose, 2 + UBound(mKeys)))
    co.Chart.SeriesCollection(1).XValues = ws.Range(ws.Cells(3, 2), ws.Cells(3, 2 + UBound(mKeys)))
    co.Chart.SeriesCollection(1).Name = "Closing balance"
    co.Chart.HasTitle = True
    co.Chart.ChartTitle.Text = "Closing cash balance"
    ws.Activate
    MsgBox (UBound(mKeys) + 1) & " month(s), " & catIn.Count & " in / " & catOut.Count & " out categories.", vbInformation, "mod_Cash_Dashboard"

CleanExit:
    Application.Calculation = prevCalc
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "mod_Cash_Dashboard"
    Resume CleanExit
End Sub

Private Function WriteBlock(ByVal ws As Worksheet, ByVal r As Long, ByVal cats As Object, ByVal cell As Object, _
                            ByVal pfx As String, ByVal mKeys As Variant) As Long
    Dim k As Variant
    Dim j As Long, first As Long
    first = r
    For Each k In SortedKeys(cats)
        ws.Cells(r, 1).Value = "  " & k
        For j = 0 To UBound(mKeys)
            If cell.Exists(pfx & k & "|" & mKeys(j)) Then ws.Cells(r, 2 + j).Value = cell(pfx & k & "|" & mKeys(j))
        Next j
        ws.Cells(r, 3 + UBound(mKeys)).Formula = "=SUM(" & ws.Cells(r, 2).Address(False, False) & ":" & _
                                                 ws.Cells(r, 2 + UBound(mKeys)).Address(False, False) & ")"
        r = r + 1
    Next k
    ws.Cells(r, 1).Value = "Subtotal"
    ws.Cells(r, 1).Font.Bold = True
    For j = 0 To UBound(mKeys) + 1
        If r > first Then
            ws.Cells(r, 2 + j).Formula = "=SUM(" & ws.Cells(first, 2 + j).Address(False, False) & ":" & _
                                         ws.Cells(r - 1, 2 + j).Address(False, False) & ")"
        Else
            ws.Cells(r, 2 + j).Value = 0
        End If
    Next j
    ws.Range(ws.Cells(r, 1), ws.Cells(r, 3 + UBound(mKeys))).Borders(xlEdgeTop).LineStyle = xlContinuous
    WriteBlock = r
End Function

Private Function SortedKeys(ByVal d As Object) As Variant
    Dim a As Variant, i As Long, j As Long, t As Variant
    If d.Count = 0 Then
        SortedKeys = Array()
        Exit Function
    End If
    a = d.Keys
    For i = LBound(a) To UBound(a) - 1
        For j = i + 1 To UBound(a)
            If CStr(a(j)) < CStr(a(i)) Then
                t = a(i): a(i) = a(j): a(j) = t
            End If
        Next j
    Next i
    SortedKeys = a
End Function

Private Function GetSheet(ByVal wb As Workbook, ByVal nm As String) As Worksheet
    On Error Resume Next
    Set GetSheet = wb.Worksheets(nm)
    On Error GoTo 0
End Function