Attribute VB_Name = "mod_Dup_Invoice"
' @Title: 重複發票偵測 (Vendor+Date+Amount)
' @Category: closing
' @App: Excel
' @Macro: Find_Duplicate_Invoices
' @Summary: 用 Dictionary 找出疑似重複入賬並標註來源列號。
' @Covers: vba_acc_08
' @Updated: 2026-12-20
Option Explicit

'==============================================================
' mod_Dup_Invoice  (covers vba_acc_08)
' Find possible duplicate AP invoices / expense claims.
'   ActiveSheet, row 1 = header, data from row 2:
'   col A = Vendor,  col B = Invoice No.,  col C = Invoice date,
'   col D = Amount
' Two tests (Dictionary based):
'   Test 1: same Vendor + same Invoice No. (spaces, "-" and case ignored)
'   Test 2: same Vendor + same Date + same Amount (rounded to 2 dp)
' Output: col F = "Dup Rule", col G = "Same as rows" (source row numbers)
'         Suspect rows are filled orange.
'==============================================================

Private Const FIRST_ROW As Long = 2
Private Const COL_VENDOR As Long = 1
Private Const COL_INV As Long = 2
Private Const COL_DATE As Long = 3
Private Const COL_AMT As Long = 4
Private Const COL_RULE As Long = 6     ' F
Private Const COL_ROWS As Long = 7     ' G
Private Const CLR_DUP As Long = 9420794    ' RGB(250,191,143)

Public Sub Find_Duplicate_Invoices()
    Dim prevScreen As Boolean
    Dim prevEvents As Boolean
    Dim prevCalc As XlCalculation
    Dim ws As Worksheet
    Dim lastRow As Long
    Dim data As Variant
    Dim byInv As Object
    Dim byVDA As Object
    Dim i As Long
    Dim k1 As String
    Dim k2 As String
    Dim ruleArr() As Variant
    Dim rowsArr() As Variant
    Dim nDup As Long

    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevCalc = Application.Calculation

    On Error GoTo ErrHandler

    Set ws = ActiveSheet
    lastRow = ws.Cells(ws.Rows.Count, COL_VENDOR).End(xlUp).Row
    If lastRow < FIRST_ROW + 1 Then
        MsgBox "Need at least two data rows.", vbExclamation, "mod_Dup_Invoice"
        GoTo CleanExit
    End If

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    data = ws.Range(ws.Cells(FIRST_ROW, 1), ws.Cells(lastRow, COL_AMT)).Value
    Set byInv = CreateObject("Scripting.Dictionary")
    Set byVDA = CreateObject("Scripting.Dictionary")
    byInv.CompareMode = vbTextCompare
    byVDA.CompareMode = vbTextCompare

    ' Pass 1: collect row numbers per key
    For i = 1 To UBound(data, 1)
        k1 = Key1(data, i)
        k2 = Key2(data, i)
        If Len(k1) > 0 Then byInv(k1) = byInv(k1) & "," & (FIRST_ROW + i - 1)
        If Len(k2) > 0 Then byVDA(k2) = byVDA(k2) & "," & (FIRST_ROW + i - 1)
    Next i

    ' Pass 2: mark rows whose key appears more than once
    ReDim ruleArr(1 To UBound(data, 1), 1 To 1)
    ReDim rowsArr(1 To UBound(data, 1), 1 To 1)
    ws.Range(ws.Cells(FIRST_ROW, 1), ws.Cells(lastRow, COL_ROWS)).Interior.Pattern = xlNone
    For i = 1 To UBound(data, 1)
        k1 = Key1(data, i)
        k2 = Key2(data, i)
        If Len(k1) > 0 Then
            If CountItems(byInv(k1)) > 1 Then
                ruleArr(i, 1) = "Same vendor + invoice no."
                rowsArr(i, 1) = OtherRows(byInv(k1), FIRST_ROW + i - 1)
            End If
        End If
        If Len(k2) > 0 Then
            If CountItems(byVDA(k2)) > 1 Then
                If Len(ruleArr(i, 1)) > 0 Then
                    ruleArr(i, 1) = ruleArr(i, 1) & " / same vendor+date+amount"
                    rowsArr(i, 1) = MergeRows(rowsArr(i, 1), OtherRows(byVDA(k2), FIRST_ROW + i - 1))
                Else
                    ruleArr(i, 1) = "Same vendor + date + amount"
                    rowsArr(i, 1) = OtherRows(byVDA(k2), FIRST_ROW + i - 1)
                End If
            End If
        End If
        If Len(ruleArr(i, 1)) > 0 Then
            nDup = nDup + 1
            ws.Range(ws.Cells(FIRST_ROW + i - 1, 1), ws.Cells(FIRST_ROW + i - 1, COL_ROWS)).Interior.Color = CLR_DUP
        End If
    Next i

    ws.Cells(1, COL_RULE).Value = "Dup Rule"
    ws.Cells(1, COL_ROWS).Value = "Same as rows"
    ws.Range(ws.Cells(1, COL_RULE), ws.Cells(1, COL_ROWS)).Font.Bold = True
    ws.Cells(FIRST_ROW, COL_ROWS).Resize(UBound(rowsArr, 1), 1).NumberFormat = "@"
    ws.Cells(FIRST_ROW, COL_RULE).Resize(UBound(ruleArr, 1), 1).Value = ruleArr
    ws.Cells(FIRST_ROW, COL_ROWS).Resize(UBound(rowsArr, 1), 1).Value = rowsArr
    ws.Range(ws.Cells(1, COL_RULE), ws.Cells(1, COL_ROWS)).EntireColumn.AutoFit

    MsgBox nDup & " row(s) look like duplicates (orange).", vbInformation, "mod_Dup_Invoice"

CleanExit:
    Application.Calculation = prevCalc
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "mod_Dup_Invoice"
    Resume CleanExit
End Sub

Private Function Key1(ByRef data As Variant, ByVal i As Long) As String
    Dim v As String
    Dim inv As String
    If IsError(data(i, COL_VENDOR)) Or IsError(data(i, COL_INV)) Then Exit Function
    v = NormText(CStr(data(i, COL_VENDOR)))
    inv = NormText(CStr(data(i, COL_INV)))
    If Len(v) = 0 Or Len(inv) = 0 Then Exit Function
    Key1 = v & "|" & inv
End Function

Private Function Key2(ByRef data As Variant, ByVal i As Long) As String
    Dim v As String
    If IsError(data(i, COL_VENDOR)) Or IsError(data(i, COL_DATE)) Or IsError(data(i, COL_AMT)) Then Exit Function
    v = NormText(CStr(data(i, COL_VENDOR)))
    If Len(v) = 0 Then Exit Function
    If Not IsDate(data(i, COL_DATE)) Then Exit Function
    If Not IsNumeric(data(i, COL_AMT)) Or IsEmpty(data(i, COL_AMT)) Then Exit Function
    Key2 = v & "|" & Format(CDate(data(i, COL_DATE)), "yyyymmdd") & "|" & Format(Round(CDbl(data(i, COL_AMT)), 2), "0.00")
End Function

Private Function NormText(ByVal s As String) As String
    s = UCase$(s)
    s = Replace(s, " ", "")
    s = Replace(s, Chr$(160), "")
    s = Replace(s, "-", "")
    s = Replace(s, "/", "")
    s = Replace(s, ".", "")
    NormText = s
End Function

Private Function CountItems(ByVal csv As String) As Long
    CountItems = UBound(Split(Mid$(csv, 2), ",")) + 1
End Function

Private Function OtherRows(ByVal csv As String, ByVal selfRow As Long) As String
    Dim parts() As String
    Dim j As Long
    Dim s As String
    parts = Split(Mid$(csv, 2), ",")
    For j = 0 To UBound(parts)
        If CLng(parts(j)) <> selfRow Then s = s & ", " & parts(j)
    Next j
    If Len(s) > 0 Then OtherRows = Mid$(s, 3)
End Function

Private Function MergeRows(ByVal a As String, ByVal b As String) As String
    Dim parts() As String
    Dim j As Long
    MergeRows = a
    If Len(b) = 0 Then Exit Function
    parts = Split(b, ", ")
    For j = 0 To UBound(parts)
        If InStr(", " & MergeRows & ",", ", " & parts(j) & ",") = 0 Then
            If Len(MergeRows) > 0 Then
                MergeRows = MergeRows & ", " & parts(j)
            Else
                MergeRows = parts(j)
            End If
        End If
    Next j
End Function