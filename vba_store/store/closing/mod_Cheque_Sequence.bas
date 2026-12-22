Attribute VB_Name = "mod_Cheque_Sequence"
' @Title: 支票號碼連號斷號檢查
' @Category: closing
' @App: Excel
' @Macro: Check_Cheque_Sequence
' @Summary: 檢查付款清單嘅支票號碼有冇跳號或重複。
' @Covers: vba_acc_14
' @Updated: 2026-12-20
Option Explicit

'==============================================================
' mod_Cheque_Sequence  (covers vba_acc_14)
' Check a payment list for missing (skipped) or duplicate cheque numbers.
'   ActiveSheet, row 1 = header, data from row 2.
'   You are asked for the cheque-number column (default CHQ_COL).
'   Only the digits of each value are used (e.g. "CHQ-000123" -> 123).
' Output sheet "Cheque_Check":
'   Duplicates: cheque no., count, row numbers (rows also coloured
'               orange on the source sheet)
'   Gaps:       missing ranges between the lowest and highest number
'               (e.g. 000125 - 000127, 3 cheque(s) missing).
'==============================================================

Private Const CHQ_COL As String = "B"
Private Const FIRST_ROW As Long = 2
Private Const SH_OUT As String = "Cheque_Check"
Private Const CLR_DUP As Long = 9420794

Public Sub Check_Cheque_Sequence()
    Dim prevScreen As Boolean
    Dim prevEvents As Boolean
    Dim prevCalc As XlCalculation
    Dim ws As Worksheet
    Dim wsO As Worksheet
    Dim colTxt As String
    Dim col As Long
    Dim lastRow As Long
    Dim r As Long
    Dim d As Object
    Dim digits As String
    Dim n As Double
    Dim width As Long
    Dim keys As Variant
    Dim i As Long
    Dim j As Long
    Dim tmp As Variant
    Dim outRow As Long
    Dim nDup As Long
    Dim nMissing As Double
    Dim gapRows As Long
    Dim rowsTxt As Variant

    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevCalc = Application.Calculation

    On Error GoTo ErrHandler

    Set ws = ActiveSheet
    colTxt = InputBox("Cheque number column letter:", "mod_Cheque_Sequence", CHQ_COL)
    If Len(Trim$(colTxt)) = 0 Then GoTo CleanExit
    col = ws.Range(Trim$(colTxt) & "1").Column
    lastRow = ws.Cells(ws.Rows.Count, col).End(xlUp).Row
    If lastRow < FIRST_ROW Then GoTo CleanExit

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    Set d = CreateObject("Scripting.Dictionary")
    ws.Range(ws.Cells(FIRST_ROW, col), ws.Cells(lastRow, col)).Interior.Pattern = xlNone
    For r = FIRST_ROW To lastRow
        If Not IsError(ws.Cells(r, col).Value) Then
            digits = OnlyDigits(CellStr(ws.Cells(r, col)))
            If Len(digits) > 0 And Len(digits) <= 15 Then
                n = CDbl(digits)
                If Len(digits) > width Then width = Len(digits)
                d(n) = d(n) & "," & r
            End If
        End If
    Next r
    If d.Count = 0 Then
        MsgBox "No cheque numbers found.", vbExclamation, "mod_Cheque_Sequence"
        GoTo CleanExit
    End If

    ' sort keys ascending (insertion sort is fine for a payment list)
    keys = d.keys
    For i = 1 To UBound(keys)
        tmp = keys(i)
        j = i - 1
        Do While j >= 0
            If keys(j) <= tmp Then Exit Do
            keys(j + 1) = keys(j)
            j = j - 1
        Loop
        keys(j + 1) = tmp
    Next i

    Set wsO = GetOrCreateSheet(ActiveWorkbook, SH_OUT)
    wsO.Cells.Clear
    wsO.Range("A1").Value = "Range checked: " & Pad(keys(0), width) & " to " & Pad(keys(UBound(keys)), width)
    wsO.Range("A1").Font.Bold = True
    wsO.Range("A3:C3").Value = Array("Duplicate cheque no.", "Count", "Rows")
    wsO.Range("A3:C3").Font.Bold = True
    outRow = 3
    For i = 0 To UBound(keys)
        rowsTxt = Split(Mid$(d(keys(i)), 2), ",")
        If UBound(rowsTxt) > 0 Then
            outRow = outRow + 1
            nDup = nDup + 1
            wsO.Cells(outRow, 1).NumberFormat = "@"
            wsO.Cells(outRow, 1).Value = Pad(keys(i), width)
            wsO.Cells(outRow, 2).Value = UBound(rowsTxt) + 1
            wsO.Cells(outRow, 3).Value = Join(rowsTxt, ", ")
            For j = 0 To UBound(rowsTxt)
                ws.Cells(CLng(rowsTxt(j)), col).Interior.Color = CLR_DUP
            Next j
        End If
    Next i
    If nDup = 0 Then outRow = outRow + 1: wsO.Cells(outRow, 1).Value = "(none)"

    outRow = outRow + 2
    wsO.Cells(outRow, 1).Resize(1, 3).Value = Array("Missing from", "Missing to", "How many")
    wsO.Cells(outRow, 1).Resize(1, 3).Font.Bold = True
    For i = 1 To UBound(keys)
        If keys(i) - keys(i - 1) > 1 Then
            outRow = outRow + 1
            gapRows = gapRows + 1
            wsO.Cells(outRow, 1).Resize(1, 2).NumberFormat = "@"
            wsO.Cells(outRow, 1).Value = Pad(keys(i - 1) + 1, width)
            wsO.Cells(outRow, 2).Value = Pad(keys(i) - 1, width)
            wsO.Cells(outRow, 3).Value = keys(i) - keys(i - 1) - 1
            nMissing = nMissing + keys(i) - keys(i - 1) - 1
        End If
    Next i
    If gapRows = 0 Then outRow = outRow + 1: wsO.Cells(outRow, 1).Value = "(no gaps)"
    wsO.Columns("A:C").AutoFit
    wsO.Activate

    MsgBox "Duplicate numbers: " & nDup & vbCrLf & "Missing cheques: " & nMissing & " in " & gapRows & " gap(s).", _
           vbInformation, "mod_Cheque_Sequence"

CleanExit:
    Application.Calculation = prevCalc
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "mod_Cheque_Sequence"
    Resume CleanExit
End Sub

Private Function OnlyDigits(ByVal s As String) As String
    Dim i As Long
    Dim ch As String
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If ch >= "0" And ch <= "9" Then OnlyDigits = OnlyDigits & ch
    Next i
End Function

' Displayed text keeps leading zeros; fall back to the value if the
' column is too narrow and shows ####.
Private Function CellStr(ByVal c As Range) As String
    CellStr = c.Text
    If Len(Replace(CellStr, "#", "")) = 0 Then CellStr = CStr(c.Value)
End Function

Private Function Pad(ByVal n As Double, ByVal width As Long) As String
    Pad = Format(n, String$(width, "0"))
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