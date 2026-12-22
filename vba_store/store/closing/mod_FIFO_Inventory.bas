Attribute VB_Name = "mod_FIFO_Inventory"
' @Title: 存貨 FIFO 批次扣減核對宏
' @Covers: vba2_acc_02
' @Summary: 按入貨日期順序自動扣減銷貨數量並計算剩餘存貨價值。
' @Category: closing
' @App: Excel
' @Macro: Run_FIFO_Costing
' @Updated: 2026-12-20
Option Explicit

'==============================================================
' Costs each stock issue (OUT) by FIFO and shows the stock left.
' ActiveSheet, row 1 = header, data from row 2, rows in date order
' (the macro warns if a date is earlier than the row above):
'   A = Date, B = Item, C = Type (IN / OUT), D = Qty,
'   E = Unit Cost (IN rows only)
' Output on the same sheet:
'   F = COGS of the row (OUT rows), G = Qty on hand after the row,
'   H = Value on hand after the row, I = Note ("SHORT" when an OUT
'   is bigger than the stock on hand).
' Sheet "FIFO_Closing": item, closing qty, closing value, unit cost,
'   and the FIFO layers that are left.
'==============================================================

' ---- Settings ----
Private Const FIRST_ROW As Long = 2
Private Const SH_OUT As String = "FIFO_Closing"
Private Const NUM_FMT As String = "#,##0.00;[Red]-#,##0.00"

Public Sub Run_FIFO_Costing()
    Dim prevScreen As Boolean
    Dim prevEvents As Boolean
    Dim prevCalc As XlCalculation
    Dim ws As Worksheet
    Dim wsOut As Worksheet
    Dim lastRow As Long, i As Long, nRows As Long
    Dim data As Variant
    Dim res() As Variant
    Dim layers As Object
    Dim item As String, typ As String
    Dim qty As Double, cost As Double, need As Double, take As Double, cogs As Double
    Dim col As Collection
    Dim lay As Variant
    Dim k As Variant
    Dim outRow As Long, nShort As Long, nOrder As Long
    Dim totQ As Double, totV As Double
    Dim j As Long
    Dim layRow As Long

    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevCalc = Application.Calculation
    On Error GoTo ErrHandler

    Set ws = ActiveSheet
    lastRow = ws.Cells(ws.Rows.Count, 2).End(xlUp).Row
    If lastRow < FIRST_ROW Then
        MsgBox "No movements found (Item in column B).", vbExclamation, "mod_FIFO_Inventory"
        GoTo CleanExit
    End If
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    data = ws.Range(ws.Cells(FIRST_ROW, 1), ws.Cells(lastRow, 5)).Value
    nRows = UBound(data, 1)
    ReDim res(1 To nRows, 1 To 4)
    Set layers = CreateObject("Scripting.Dictionary")
    layers.CompareMode = vbTextCompare

    For i = 1 To nRows
        If i > 1 Then
            If IsDate(data(i, 1)) And IsDate(data(i - 1, 1)) Then
                If CDate(data(i, 1)) < CDate(data(i - 1, 1)) Then nOrder = nOrder + 1
            End If
        End If
        item = Trim$(CStr(data(i, 2)))
        typ = UCase$(Trim$(CStr(data(i, 3))))
        qty = NumOrZero(data(i, 4))
        If Len(item) > 0 Then
            If Not layers.Exists(item) Then layers.Add item, New Collection
            Set col = layers(item)
            If Left$(typ, 2) = "IN" Then
                cost = NumOrZero(data(i, 5))
                col.Add Array(qty, cost)
                res(i, 1) = 0
            ElseIf Left$(typ, 3) = "OUT" Then
                need = qty
                cogs = 0
                Do While need > 0.0000001 And col.Count > 0
                    lay = col(1)
                    take = IIf(need < lay(0), need, lay(0))
                    cogs = cogs + take * lay(1)
                    need = need - take
                    col.Remove 1
                    If lay(0) - take > 0.0000001 Then
                        If col.Count = 0 Then
                            col.Add Array(lay(0) - take, lay(1))
                        Else
                            col.Add Array(lay(0) - take, lay(1)), Before:=1
                        End If
                    End If
                Loop
                res(i, 1) = Round(cogs, 2)
                If need > 0.0000001 Then
                    res(i, 4) = "SHORT " & need
                    nShort = nShort + 1
                End If
            Else
                res(i, 4) = "Type must be IN or OUT"
            End If
            totQ = 0
            totV = 0
            For j = 1 To col.Count
                totQ = totQ + col(j)(0)
                totV = totV + col(j)(0) * col(j)(1)
            Next j
            res(i, 2) = totQ
            res(i, 3) = Round(totV, 2)
        End If
    Next i

    ws.Range("F1:I1").Value = Array("COGS (FIFO)", "Qty on Hand", "Value on Hand", "Note")
    ws.Range("F1:I1").Font.Bold = True
    ws.Cells(FIRST_ROW, 6).Resize(nRows, 4).Value = res
    ws.Cells(FIRST_ROW, 6).Resize(nRows, 1).NumberFormat = NUM_FMT
    ws.Cells(FIRST_ROW, 8).Resize(nRows, 1).NumberFormat = NUM_FMT

    Set wsOut = GetOrCreateSheet(ActiveWorkbook, SH_OUT)
    wsOut.Cells.Clear
    wsOut.Range("A1:D1").Value = Array("Item", "Closing Qty", "Closing Value", "Unit Cost")
    wsOut.Range("F1:H1").Value = Array("Item", "Layer Qty", "Layer Unit Cost")
    wsOut.Range("A1:H1").Font.Bold = True
    outRow = 1
    layRow = 1
    For Each k In layers.Keys
        Set col = layers(k)
        totQ = 0
        totV = 0
        For j = 1 To col.Count
            totQ = totQ + col(j)(0)
            totV = totV + col(j)(0) * col(j)(1)
            layRow = layRow + 1
            wsOut.Cells(layRow, 6).Value = k
            wsOut.Cells(layRow, 7).Value = col(j)(0)
            wsOut.Cells(layRow, 8).Value = col(j)(1)
        Next j
        outRow = outRow + 1
        wsOut.Cells(outRow, 1).Value = k
        wsOut.Cells(outRow, 2).Value = totQ
        wsOut.Cells(outRow, 3).Value = Round(totV, 2)
        If totQ <> 0 Then wsOut.Cells(outRow, 4).Value = Round(totV / totQ, 4)
    Next k
    wsOut.Columns("C").NumberFormat = NUM_FMT
    wsOut.Columns("A:H").AutoFit
    ws.Activate

    MsgBox "Rows costed: " & nRows & vbCrLf & "Short issues: " & nShort & vbCrLf & _
           "Rows out of date order: " & nOrder & IIf(nOrder > 0, " (sort by date and run again)", ""), _
           IIf(nShort + nOrder > 0, vbExclamation, vbInformation), "mod_FIFO_Inventory"

CleanExit:
    Application.Calculation = prevCalc
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "mod_FIFO_Inventory"
    Resume CleanExit
End Sub

Private Function NumOrZero(ByVal v As Variant) As Double
    If IsError(v) Then Exit Function
    If IsEmpty(v) Then Exit Function
    If IsNumeric(v) Then NumOrZero = CDbl(v)
End Function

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