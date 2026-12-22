Attribute VB_Name = "mod_Bank_Outstanding"
' @Title: 銀行調節表未兌現支票自動篩選
' @Covers: vba2_acc_11
' @Summary: 抽出 GL 已入賬但 Bank 未出現項目並自動彙總。
' @Category: closing
' @App: Excel
' @Macro: Find_Unpresented_Items
' @Updated: 2026-12-20
Option Explicit

'==============================================================
' Finds items booked in the cash book (GL) that have not yet
' appeared on the bank statement.
' Sheet "GL"   : A = Date, B = Ref / Cheque No., C = Description,
'                D = Amount (receipt +, payment -)
' Sheet "Bank" : A = Date, B = Ref / Cheque No., C = Description,
'                D = Amount (credit +, debit -)        row 1 = headers
' Matching, one-to-one:
'   1) same Ref and same amount
'   2) otherwise same amount with bank date within DATE_WINDOW days
'      on or after the GL date
' Output sheet "Recon_Outstanding":
'   Unpresented cheques (GL payments not on bank), deposits in
'   transit (GL receipts not on bank), bank items not in GL
'   (bank charges, interest, direct debits), each with totals.
'==============================================================

' ---- Settings ----
Private Const SH_GL As String = "GL"
Private Const SH_BANK As String = "Bank"
Private Const SH_OUT As String = "Recon_Outstanding"
Private Const DATE_WINDOW As Long = 14
Private Const NUM_FMT As String = "#,##0.00;[Red](#,##0.00)"

Public Sub Find_Unpresented_Items()
    Dim prevScreen As Boolean
    Dim prevEvents As Boolean
    Dim prevCalc As XlCalculation
    Dim wb As Workbook
    Dim gl As Variant, bk As Variant
    Dim glUsed() As Boolean, bkUsed() As Boolean
    Dim i As Long, j As Long, nG As Long, nB As Long
    Dim wsOut As Worksheet
    Dim r As Long
    Dim totU As Double, totD As Double, totB As Double

    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevCalc = Application.Calculation
    On Error GoTo ErrHandler

    Set wb = ActiveWorkbook
    If GetSheet(wb, SH_GL) Is Nothing Or GetSheet(wb, SH_BANK) Is Nothing Then
        MsgBox "Need sheets named " & SH_GL & " and " & SH_BANK & ".", vbExclamation, "mod_Bank_Outstanding"
        GoTo CleanExit
    End If
    gl = ReadSheet(wb.Worksheets(SH_GL))
    bk = ReadSheet(wb.Worksheets(SH_BANK))
    If IsEmpty(gl) Or IsEmpty(bk) Then
        MsgBox "GL or Bank sheet has no data rows.", vbExclamation, "mod_Bank_Outstanding"
        GoTo CleanExit
    End If
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    nG = UBound(gl, 1)
    nB = UBound(bk, 1)
    ReDim glUsed(1 To nG)
    ReDim bkUsed(1 To nB)
    For i = 1 To nG
        For j = 1 To nB
            If Not bkUsed(j) Then
                If Len(Trim$(CStr(gl(i, 2)))) > 0 And Trim$(CStr(gl(i, 2))) = Trim$(CStr(bk(j, 2))) _
                   And Round(Amt(gl(i, 4)) - Amt(bk(j, 4)), 2) = 0 Then
                    glUsed(i) = True
                    bkUsed(j) = True
                    Exit For
                End If
            End If
        Next j
    Next i
    For i = 1 To nG
        If Not glUsed(i) Then
            For j = 1 To nB
                If Not bkUsed(j) Then
                    If Round(Amt(gl(i, 4)) - Amt(bk(j, 4)), 2) = 0 And IsDate(gl(i, 1)) And IsDate(bk(j, 1)) Then
                        If CDate(bk(j, 1)) >= CDate(gl(i, 1)) And CDate(bk(j, 1)) - CDate(gl(i, 1)) <= DATE_WINDOW Then
                            glUsed(i) = True
                            bkUsed(j) = True
                            Exit For
                        End If
                    End If
                End If
            Next j
        End If
    Next i

    Set wsOut = GetSheet(wb, SH_OUT)
    If wsOut Is Nothing Then
        Set wsOut = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
        wsOut.Name = SH_OUT
    End If
    wsOut.Cells.Clear
    r = 1
    r = Section(wsOut, r, "Unpresented cheques / payments (in GL, not on bank)", gl, glUsed, -1, totU)
    r = Section(wsOut, r + 1, "Deposits in transit (in GL, not on bank)", gl, glUsed, 1, totD)
    r = Section(wsOut, r + 1, "Bank items not in GL (charges, interest, direct debits)", bk, bkUsed, 0, totB)
    wsOut.Columns("D").NumberFormat = NUM_FMT
    wsOut.Columns("A:D").AutoFit
    wsOut.Activate
    MsgBox "Unpresented: " & Format$(totU, "#,##0.00") & vbCrLf & "In transit: " & Format$(totD, "#,##0.00") & vbCrLf & _
           "Bank not in GL: " & Format$(totB, "#,##0.00"), vbInformation, "mod_Bank_Outstanding"

CleanExit:
    Application.Calculation = prevCalc
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "mod_Bank_Outstanding"
    Resume CleanExit
End Sub

Private Function Section(ByVal ws As Worksheet, ByVal r As Long, ByVal title As String, ByVal data As Variant, _
                         ByRef used() As Boolean, ByVal sign As Long, ByRef total As Double) As Long
    Dim i As Long
    ws.Cells(r, 1).Value = title
    ws.Cells(r, 1).Font.Bold = True
    r = r + 1
    ws.Cells(r, 1).Resize(1, 4).Value = Array("Date", "Ref", "Description", "Amount")
    ws.Cells(r, 1).Resize(1, 4).Font.Italic = True
    total = 0
    For i = 1 To UBound(data, 1)
        If Not used(i) Then
            If sign = 0 Or (sign < 0 And Amt(data(i, 4)) < 0) Or (sign > 0 And Amt(data(i, 4)) >= 0) Then
                r = r + 1
                ws.Cells(r, 1).Value = data(i, 1)
                ws.Cells(r, 2).NumberFormat = "@"
                ws.Cells(r, 2).Value = CStr(data(i, 2))
                ws.Cells(r, 3).Value = data(i, 3)
                ws.Cells(r, 4).Value = Amt(data(i, 4))
                total = Round(total + Amt(data(i, 4)), 2)
            End If
        End If
    Next i
    r = r + 1
    ws.Cells(r, 3).Value = "Total"
    ws.Cells(r, 4).Value = total
    ws.Cells(r, 3).Resize(1, 2).Font.Bold = True
    Section = r + 1
End Function

Private Function ReadSheet(ByVal ws As Worksheet) As Variant
    Dim lastRow As Long
    lastRow = ws.Cells(ws.Rows.Count, 4).End(xlUp).Row
    If lastRow < 2 Then Exit Function
    ReadSheet = ws.Range("A2:D" & lastRow).Value
End Function

Private Function Amt(ByVal v As Variant) As Double
    If IsError(v) Then Exit Function
    If IsEmpty(v) Then Exit Function
    If IsNumeric(v) Then Amt = Round(CDbl(v), 2)
End Function

Private Function GetSheet(ByVal wb As Workbook, ByVal nm As String) As Worksheet
    On Error Resume Next
    Set GetSheet = wb.Worksheets(nm)
    On Error GoTo 0
End Function