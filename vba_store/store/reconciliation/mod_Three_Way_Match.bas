Attribute VB_Name = "mod_Three_Way_Match"
' @Title: 三方對數 PO / GRN / Invoice 標差異
' @Covers: vba2_acc_07
' @Summary: 自動比對數量與單價差異並於獨立工作表列出例外項目。
' @Category: reconciliation
' @App: Excel
' @Macro: Run_Three_Way_Match
' @Updated: 2026-12-20
Option Explicit

'==============================================================
' Compares purchase orders, goods received notes and supplier
' invoices line by line (PO No. + Item). Three sheets, row 1 header:
'   "PO"   A = PO No., B = Item, C = Qty, D = Unit Price
'   "GRN"  A = PO No., B = Item, C = Qty          (several GRNs summed)
'   "INV"  A = PO No., B = Item, C = Qty, D = Unit Price (summed;
'          price = weighted average)
' Output sheet "3Way_Exceptions": every line that does not match,
'   with PO / GRN / invoice qty and price, invoice amount and the
'   reason (NOT ON PO, NO GRN, NO INVOICE, QTY INV>GRN, QTY GRN>PO,
'   PRICE DIFF). Tolerances are below.
'==============================================================

' ---- Settings ----
Private Const SH_PO As String = "PO"
Private Const SH_GRN As String = "GRN"
Private Const SH_INV As String = "INV"
Private Const SH_OUT As String = "3Way_Exceptions"
Private Const QTY_TOL As Double = 0          ' units
Private Const PRICE_TOL_PCT As Double = 0.5  ' percent

Public Sub Run_Three_Way_Match()
    Dim prevScreen As Boolean
    Dim prevEvents As Boolean
    Dim prevCalc As XlCalculation
    Dim wb As Workbook
    Dim po As Object, grn As Object, inv As Object, allKeys As Object
    Dim wsOut As Worksheet
    Dim k As Variant
    Dim r As Long, nOk As Long
    Dim pq As Variant, pp As Variant, gq As Variant, iq As Variant, ip As Variant
    Dim reason As String
    Dim parts() As String

    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevCalc = Application.Calculation
    On Error GoTo ErrHandler

    Set wb = ActiveWorkbook
    If GetSheet(wb, SH_PO) Is Nothing Or GetSheet(wb, SH_GRN) Is Nothing Or GetSheet(wb, SH_INV) Is Nothing Then
        MsgBox "Need sheets named " & SH_PO & ", " & SH_GRN & " and " & SH_INV & ".", vbExclamation, "mod_Three_Way_Match"
        GoTo CleanExit
    End If
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    Set po = LoadSheet(wb.Worksheets(SH_PO), True)
    Set grn = LoadSheet(wb.Worksheets(SH_GRN), False)
    Set inv = LoadSheet(wb.Worksheets(SH_INV), True)
    Set allKeys = CreateObject("Scripting.Dictionary")
    For Each k In po.Keys: allKeys(k) = 1: Next k
    For Each k In grn.Keys: allKeys(k) = 1: Next k
    For Each k In inv.Keys: allKeys(k) = 1: Next k

    Set wsOut = GetSheet(wb, SH_OUT)
    If wsOut Is Nothing Then
        Set wsOut = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
        wsOut.Name = SH_OUT
    End If
    wsOut.Cells.Clear
    wsOut.Range("A1:J1").Value = Array("PO No.", "Item", "PO Qty", "PO Price", "GRN Qty", "Inv Qty", "Inv Price", _
                                       "Inv Amount", "Price Var Amount", "Reason")
    wsOut.Range("A1:J1").Font.Bold = True
    r = 1
    For Each k In allKeys.Keys
        pq = Empty: pp = Empty: gq = Empty: iq = Empty: ip = Empty
        If po.Exists(k) Then pq = po(k)(0): pp = po(k)(1)
        If grn.Exists(k) Then gq = grn(k)(0)
        If inv.Exists(k) Then iq = inv(k)(0): ip = inv(k)(1)
        reason = ""
        If IsEmpty(pq) Then reason = reason & "NOT ON PO; "
        If IsEmpty(gq) Then reason = reason & "NO GRN; "
        If IsEmpty(iq) Then reason = reason & "NO INVOICE; "
        If Not IsEmpty(pq) And Not IsEmpty(gq) Then
            If gq - pq > QTY_TOL Then reason = reason & "QTY GRN>PO; "
        End If
        If Not IsEmpty(gq) And Not IsEmpty(iq) Then
            If iq - gq > QTY_TOL Then reason = reason & "QTY INV>GRN; "
        End If
        If Not IsEmpty(pp) And Not IsEmpty(ip) Then
            If pp <> 0 Then
                If Abs(ip - pp) / pp * 100 > PRICE_TOL_PCT Then reason = reason & "PRICE DIFF; "
            End If
        End If
        If Len(reason) = 0 Then
            nOk = nOk + 1
        Else
            r = r + 1
            parts = Split(CStr(k), "|")
            wsOut.Cells(r, 1).NumberFormat = "@"
            wsOut.Cells(r, 1).Value = parts(0)
            wsOut.Cells(r, 2).NumberFormat = "@"
            wsOut.Cells(r, 2).Value = parts(1)
            wsOut.Cells(r, 3).Value = pq
            wsOut.Cells(r, 4).Value = pp
            wsOut.Cells(r, 5).Value = gq
            wsOut.Cells(r, 6).Value = iq
            wsOut.Cells(r, 7).Value = ip
            If Not IsEmpty(iq) Then wsOut.Cells(r, 8).Value = Round(iq * ip, 2)
            If Not IsEmpty(iq) And Not IsEmpty(pp) Then wsOut.Cells(r, 9).Value = Round((ip - pp) * iq, 2)
            wsOut.Cells(r, 10).Value = Left$(reason, Len(reason) - 2)
        End If
    Next k
    wsOut.Range("D:D,G:I").NumberFormat = "#,##0.00;[Red]-#,##0.00"
    wsOut.Columns("A:J").AutoFit
    wsOut.Activate
    MsgBox allKeys.Count & " PO line(s): " & nOk & " matched, " & (r - 1) & " exception(s).", vbInformation, "mod_Three_Way_Match"

CleanExit:
    Application.Calculation = prevCalc
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "mod_Three_Way_Match"
    Resume CleanExit
End Sub

Private Function LoadSheet(ByVal ws As Worksheet, ByVal withPrice As Boolean) As Object
    Dim d As Object, amt As Object
    Dim data As Variant
    Dim lastRow As Long, i As Long
    Dim key As String
    Dim q As Double, p As Double
    Dim k As Variant
    Set d = CreateObject("Scripting.Dictionary")
    Set amt = CreateObject("Scripting.Dictionary")
    d.CompareMode = vbTextCompare
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    If lastRow >= 2 Then
        data = ws.Range("A2:D" & lastRow).Value
        For i = 1 To UBound(data, 1)
            key = Trim$(CStr(data(i, 1))) & "|" & Trim$(CStr(data(i, 2)))
            If Len(Trim$(CStr(data(i, 1)))) > 0 Then
                q = 0: p = 0
                If IsNumeric(data(i, 3)) And Not IsEmpty(data(i, 3)) Then q = CDbl(data(i, 3))
                If IsNumeric(data(i, 4)) And Not IsEmpty(data(i, 4)) Then p = CDbl(data(i, 4))
                If d.Exists(key) Then
                    d(key) = Array(d(key)(0) + q, 0)
                Else
                    d(key) = Array(q, 0)
                End If
                amt(key) = amt(key) + q * p
            End If
        Next i
        If withPrice Then
            For Each k In d.Keys
                If d(k)(0) <> 0 Then
                    d(k) = Array(d(k)(0), Round(amt(k) / d(k)(0), 4))
                End If
            Next k
        End If
    End If
    Set LoadSheet = d
End Function

Private Function GetSheet(ByVal wb As Workbook, ByVal nm As String) As Worksheet
    On Error Resume Next
    Set GetSheet = wb.Worksheets(nm)
    On Error GoTo 0
End Function