Attribute VB_Name = "mod_Card_Categorise"
' @Title: 信用卡帳單關鍵字自動分類
' @Covers: vba2_acc_06
' @Summary: 按 Keyword Mapping 表自動填入費用科目與備註。
' @Category: closing
' @App: Excel
' @Macro: Categorise_Card_Lines
' @Updated: 2026-12-20
Option Explicit

'==============================================================
' Codes credit card lines to expense accounts by keyword.
' Mapping sheet "Keyword_Map" (created with examples on first run):
'   A = Keyword (text found in the merchant description)
'   B = Account   C = Note (optional)        row 1 = header
'   Case-insensitive; when several keywords match, the LONGEST wins.
' ActiveSheet (statement), row 1 = header, data from row 2:
'   B = Description / merchant,  C = Amount
' Output: D = Account, E = Note, F = Matched Keyword.
'   Unmatched lines get "UNMATCHED" and a yellow fill.
' Sheet "Card_By_Account": total amount per account.
'==============================================================

' ---- Settings ----
Private Const SH_MAP As String = "Keyword_Map"
Private Const SH_SUM As String = "Card_By_Account"
Private Const COL_DESC As Long = 2
Private Const COL_AMT As Long = 3
Private Const COL_OUT As Long = 4
Private Const FIRST_ROW As Long = 2
Private Const CLR_NOHIT As Long = 10092543   ' light yellow

Public Sub Categorise_Card_Lines()
    Dim prevScreen As Boolean
    Dim prevEvents As Boolean
    Dim prevCalc As XlCalculation
    Dim ws As Worksheet, wsM As Worksheet, wsS As Worksheet
    Dim lastRow As Long, mLast As Long, i As Long, j As Long, n As Long
    Dim desc As Variant, amt As Variant, maps As Variant
    Dim res() As Variant
    Dim best As Long, bestLen As Long
    Dim d As String
    Dim tot As Object
    Dim k As Variant
    Dim r As Long, nMiss As Long

    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevCalc = Application.Calculation
    On Error GoTo ErrHandler

    Set ws = ActiveSheet
    Set wsM = GetSheet(ActiveWorkbook, SH_MAP)
    If wsM Is Nothing Then
        Set wsM = ActiveWorkbook.Worksheets.Add(After:=ActiveWorkbook.Worksheets(ActiveWorkbook.Worksheets.Count))
        wsM.Name = SH_MAP
        wsM.Range("A1:C1").Value = Array("Keyword", "Account", "Note")
        wsM.Range("A2:C5").Value = Examples()
        wsM.Columns("A:C").AutoFit
        ws.Activate
        MsgBox "Sheet '" & SH_MAP & "' was added with examples. Add your keywords and run again.", vbInformation, "mod_Card_Categorise"
        GoTo CleanExit
    End If
    lastRow = ws.Cells(ws.Rows.Count, COL_DESC).End(xlUp).Row
    mLast = wsM.Cells(wsM.Rows.Count, 1).End(xlUp).Row
    If lastRow < FIRST_ROW Or mLast < 2 Then
        MsgBox "No statement lines (column B) or no keywords in " & SH_MAP & ".", vbExclamation, "mod_Card_Categorise"
        GoTo CleanExit
    End If
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    maps = wsM.Range("A2:C" & mLast).Value
    desc = ws.Range(ws.Cells(FIRST_ROW, COL_DESC), ws.Cells(lastRow, COL_DESC)).Value
    amt = ws.Range(ws.Cells(FIRST_ROW, COL_AMT), ws.Cells(lastRow, COL_AMT)).Value
    n = UBound(desc, 1)
    ReDim res(1 To n, 1 To 3)
    Set tot = CreateObject("Scripting.Dictionary")
    ws.Range(ws.Cells(FIRST_ROW, COL_OUT), ws.Cells(lastRow, COL_OUT + 2)).Interior.Pattern = xlNone
    For i = 1 To n
        d = UCase$(CStr(desc(i, 1)))
        best = 0
        bestLen = 0
        For j = 1 To UBound(maps, 1)
            If Len(Trim$(CStr(maps(j, 1)))) > bestLen Then
                If InStr(1, d, UCase$(Trim$(CStr(maps(j, 1)))), vbBinaryCompare) > 0 Then
                    best = j
                    bestLen = Len(Trim$(CStr(maps(j, 1))))
                End If
            End If
        Next j
        If best > 0 Then
            res(i, 1) = maps(best, 2)
            res(i, 2) = maps(best, 3)
            res(i, 3) = maps(best, 1)
        Else
            res(i, 1) = "UNMATCHED"
            ws.Cells(FIRST_ROW + i - 1, COL_OUT).Interior.Color = CLR_NOHIT
            nMiss = nMiss + 1
        End If
        If IsNumeric(amt(i, 1)) And Not IsEmpty(amt(i, 1)) Then
            k = CStr(res(i, 1))
            tot(k) = Round(tot(k) + CDbl(amt(i, 1)), 2)
        End If
    Next i
    ws.Cells(1, COL_OUT).Resize(1, 3).Value = Array("Account", "Note", "Matched Keyword")
    ws.Cells(1, COL_OUT).Resize(1, 3).Font.Bold = True
    ws.Cells(FIRST_ROW, COL_OUT).Resize(n, 3).Value = res

    Set wsS = GetSheet(ActiveWorkbook, SH_SUM)
    If wsS Is Nothing Then
        Set wsS = ActiveWorkbook.Worksheets.Add(After:=ActiveWorkbook.Worksheets(ActiveWorkbook.Worksheets.Count))
        wsS.Name = SH_SUM
    End If
    wsS.Cells.Clear
    wsS.Range("A1:B1").Value = Array("Account", "Amount")
    wsS.Range("A1:B1").Font.Bold = True
    r = 1
    For Each k In tot.Keys
        r = r + 1
        wsS.Cells(r, 1).Value = k
        wsS.Cells(r, 2).Value = tot(k)
    Next k
    wsS.Cells(r + 1, 1).Value = "TOTAL"
    wsS.Cells(r + 1, 2).Formula = "=SUM(B2:B" & r & ")"
    wsS.Rows(r + 1).Font.Bold = True
    wsS.Columns("B").NumberFormat = "#,##0.00;[Red]-#,##0.00"
    wsS.Columns("A:B").AutoFit
    ws.Activate
    MsgBox n & " line(s) coded, " & nMiss & " unmatched (yellow).", IIf(nMiss > 0, vbExclamation, vbInformation), "mod_Card_Categorise"

CleanExit:
    Application.Calculation = prevCalc
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "mod_Card_Categorise"
    Resume CleanExit
End Sub

Private Function Examples() As Variant
    Dim a(1 To 4, 1 To 3) As Variant
    a(1, 1) = "UBER": a(1, 2) = "Travel - local transport": a(1, 3) = ""
    a(2, 1) = "AWS": a(2, 2) = "IT - cloud hosting": a(2, 3) = "Monthly"
    a(3, 1) = "APPLE.COM/BILL": a(3, 2) = "IT - software subscriptions": a(3, 3) = ""
    a(4, 1) = "CATHAY": a(4, 2) = "Travel - air fares": a(4, 3) = ""
    Examples = a
End Function

Private Function GetSheet(ByVal wb As Workbook, ByVal nm As String) As Worksheet
    On Error Resume Next
    Set GetSheet = wb.Worksheets(nm)
    On Error GoTo 0
End Function