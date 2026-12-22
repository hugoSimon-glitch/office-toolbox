Attribute VB_Name = "mod_IC_Recon"
' @Title: Intercompany 對賬自動差異表
' @Category: reconciliation
' @App: Excel
' @Macro: Run_IC_Recon
' @Summary: 自動比對 A 公司同 B 公司嘅 Intercompany 明細（按 Entity + Reference + Amount），列出單邊入賬同金額差異。
' @Covers: sug-001, vba_acc_01
' @Updated: 2026-12-20
Option Explicit

'==============================================================
' mod_IC_Recon  (covers sug-001, vba_acc_01)
' Reconcile intercompany balances between sheets "CoA" and "CoB".
'   Ref    = column A, Amount = column D, data from row 2 (row 1 = header)
'   Duplicate Refs on the same sheet are summed before matching.
'   Output sheet "IC_Diff" lists unmatched Refs and amount differences.
'==============================================================

Private Const SH_A As String = "CoA"
Private Const SH_B As String = "CoB"
Private Const SH_OUT As String = "IC_Diff"
Private Const COL_REF As Long = 1          ' A
Private Const COL_AMT As Long = 4          ' D
Private Const FIRST_ROW As Long = 2
Private Const COB_SIGN As Double = 1       ' Set to -1 if CoB books the opposite sign

Public Sub Run_IC_Recon()
    Dim prevScreen As Boolean
    Dim prevEvents As Boolean
    Dim prevCalc As XlCalculation
    Dim wb As Workbook
    Dim dA As Object
    Dim dB As Object
    Dim skippedA As Long
    Dim skippedB As Long
    Dim wsOut As Worksheet
    Dim outArr() As Variant
    Dim k As Variant
    Dim nOut As Long
    Dim amtA As Double
    Dim amtB As Double
    Dim diff As Double
    Dim status As String

    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevCalc = Application.Calculation

    On Error GoTo ErrHandler

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    Set wb = ThisWorkbook
    Set dA = LoadSheet(wb.Worksheets(SH_A), skippedA)
    Set dB = LoadSheet(wb.Worksheets(SH_B), skippedB)

    ReDim outArr(1 To dA.Count + dB.Count + 1, 1 To 5)
    outArr(1, 1) = "Ref"
    outArr(1, 2) = "CoA Amount"
    outArr(1, 3) = "CoB Amount"
    outArr(1, 4) = "Difference"
    outArr(1, 5) = "Status"
    nOut = 1

    ' Pass 1: every Ref in CoA
    For Each k In dA.Keys
        amtA = Round(dA(k), 2)
        status = vbNullString
        If dB.Exists(k) Then
            amtB = Round(dB(k) * COB_SIGN, 2)
            diff = Round(amtA - amtB, 2)
            If diff <> 0 Then status = "Amount mismatch"
        Else
            amtB = 0
            diff = amtA
            status = "Unmatched - CoA only"
        End If

        If Len(status) > 0 Then
            nOut = nOut + 1
            outArr(nOut, 1) = k
            outArr(nOut, 2) = amtA
            If dB.Exists(k) Then outArr(nOut, 3) = amtB
            outArr(nOut, 4) = diff
            outArr(nOut, 5) = status
        End If
    Next k

    ' Pass 2: Refs only in CoB
    For Each k In dB.Keys
        If Not dA.Exists(k) Then
            amtB = Round(dB(k) * COB_SIGN, 2)
            nOut = nOut + 1
            outArr(nOut, 1) = k
            outArr(nOut, 3) = amtB
            outArr(nOut, 4) = Round(0 - amtB, 2)
            outArr(nOut, 5) = "Unmatched - CoB only"
        End If
    Next k

    ' Write output
    Set wsOut = GetOrCreateSheet(wb, SH_OUT)
    wsOut.Cells.Clear
    wsOut.Range("A1").Resize(nOut, 5).Value = outArr

    With wsOut
        .Range("A1:E1").Font.Bold = True
        .Columns("A").NumberFormat = "@"
        .Range("A2").Resize(Application.Max(nOut - 1, 1), 1).Value = .Range("A2").Resize(Application.Max(nOut - 1, 1), 1).Value
        .Columns("B:D").NumberFormat = "#,##0.00;[Red]-#,##0.00"
        .Columns("A:E").AutoFit
    End With

    MsgBox "IC reconciliation done." & vbCrLf & _
           "Exceptions listed: " & (nOut - 1) & vbCrLf & _
           "Refs in CoA: " & dA.Count & " | Refs in CoB: " & dB.Count & vbCrLf & _
           "Rows skipped (blank Ref / non-numeric Amount): CoA " & skippedA & ", CoB " & skippedB, _
           vbInformation, "mod_IC_Recon"

CleanExit:
    Application.Calculation = prevCalc
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "mod_IC_Recon"
    Resume CleanExit
End Sub

' Read Ref (col A) and Amount (col D) into a Dictionary, summing duplicate Refs.
Private Function LoadSheet(ByVal ws As Worksheet, ByRef skipped As Long) As Object
    Dim d As Object
    Dim lastRow As Long
    Dim data As Variant
    Dim i As Long
    Dim refVal As Variant
    Dim amtVal As Variant
    Dim key As String

    Set d = CreateObject("Scripting.Dictionary")
    d.CompareMode = vbTextCompare
    skipped = 0

    lastRow = ws.Cells(ws.Rows.Count, COL_REF).End(xlUp).Row
    If lastRow >= FIRST_ROW Then
        data = ws.Range(ws.Cells(FIRST_ROW, COL_REF), ws.Cells(lastRow, COL_AMT)).Value

        For i = 1 To UBound(data, 1)
            refVal = data(i, 1)
            amtVal = data(i, COL_AMT - COL_REF + 1)

            If IsError(refVal) Then
                skipped = skipped + 1
            Else
                key = Trim$(CStr(refVal))
                If Len(key) = 0 Then
                    If Not IsEmpty(amtVal) Then skipped = skipped + 1
                ElseIf IsError(amtVal) Then
                    skipped = skipped + 1
                ElseIf IsEmpty(amtVal) Then
                    skipped = skipped + 1
                ElseIf Not IsNumeric(amtVal) Then
                    skipped = skipped + 1
                Else
                    If d.Exists(key) Then
                        d(key) = Round(d(key) + CDbl(amtVal), 2)
                    Else
                        d.Add key, Round(CDbl(amtVal), 2)
                    End If
                End If
            End If
        Next i
    End If

    Set LoadSheet = d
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