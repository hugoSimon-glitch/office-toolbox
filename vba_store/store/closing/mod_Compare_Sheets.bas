Attribute VB_Name = "mod_Compare_Sheets"
' @Title: 兩張工作表逐格比對差異高亮
' @Category: closing
' @App: Excel
' @Macro: Compare_Two_Sheets
' @Summary: 比較 Old 與 New 工作表，將唔同嘅儲存格標黃列出。
' @Covers: vba_xl_07
' @Updated: 2026-12-20
Option Explicit

'==============================================================
' mod_Compare_Sheets  (covers vba_xl_07)
' Compare two worksheets cell by cell (values) and highlight changes.
'   You are asked for the two sheet names (defaults "Old" and "New").
'   The sheets may be in different open workbooks: type
'   [Book.xlsx]Sheet to point to another workbook.
' Output:
'   Changed cells on the NEW sheet are filled yellow (old colours on
'   that sheet are not restored - work on a copy if needed).
'   Sheet "Compare_Result" in the active workbook lists every change:
'   Cell, Old value, New value, Difference (when both are numbers).
' Numbers are equal if they differ by less than TOL.
'==============================================================

Private Const SH_OUT As String = "Compare_Result"
Private Const TOL As Double = 0.000001
Private Const MAX_LIST As Long = 100000

Public Sub Compare_Two_Sheets()
    Dim prevScreen As Boolean
    Dim prevEvents As Boolean
    Dim prevCalc As XlCalculation
    Dim wsOld As Worksheet
    Dim wsNew As Worksheet
    Dim wsO As Worksheet
    Dim txt As String
    Dim nR As Long
    Dim nC As Long
    Dim a As Variant
    Dim b As Variant
    Dim r As Long
    Dim c As Long
    Dim outArr() As Variant
    Dim n As Long
    Dim hl As Range

    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevCalc = Application.Calculation

    On Error GoTo ErrHandler

    txt = InputBox("OLD sheet name (or [Book.xlsx]Sheet):", "mod_Compare_Sheets", "Old")
    If Len(txt) = 0 Then GoTo CleanExit
    Set wsOld = ResolveSheet(txt)
    txt = InputBox("NEW sheet name (or [Book.xlsx]Sheet):", "mod_Compare_Sheets", "New")
    If Len(txt) = 0 Then GoTo CleanExit
    Set wsNew = ResolveSheet(txt)

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    nR = Application.Max(LastRow(wsOld), LastRow(wsNew), 1)
    nC = Application.Max(LastCol(wsOld), LastCol(wsNew), 1)
    a = wsOld.Range("A1").Resize(nR, nC).Value
    b = wsNew.Range("A1").Resize(nR, nC).Value
    If Not IsArray(a) Then a = One(a)
    If Not IsArray(b) Then b = One(b)

    ReDim outArr(1 To MAX_LIST, 1 To 4)
    For r = 1 To nR
        For c = 1 To nC
            If Not Same(a(r, c), b(r, c)) Then
                n = n + 1
                If n <= MAX_LIST Then
                    outArr(n, 1) = wsNew.Cells(r, c).Address(False, False)
                    outArr(n, 2) = Show(a(r, c))
                    outArr(n, 3) = Show(b(r, c))
                    If IsNum(a(r, c)) And IsNum(b(r, c)) Then outArr(n, 4) = CDbl(b(r, c)) - CDbl(a(r, c))
                End If
                If hl Is Nothing Then
                    Set hl = wsNew.Cells(r, c)
                ElseIf hl.Areas.Count < 2000 Then
                    Set hl = Union(hl, wsNew.Cells(r, c))
                Else
                    hl.Interior.Color = vbYellow
                    Set hl = wsNew.Cells(r, c)
                End If
            End If
        Next c
    Next r
    If Not hl Is Nothing Then hl.Interior.Color = vbYellow

    Set wsO = GetOrCreateSheet(ActiveWorkbook, SH_OUT)
    wsO.Cells.Clear
    wsO.Range("A1").Value = "Old: " & wsOld.Parent.Name & " / " & wsOld.Name & "    New: " & wsNew.Parent.Name & " / " & wsNew.Name
    wsO.Range("A2:D2").Value = Array("Cell", "Old value", "New value", "Difference")
    wsO.Range("A1:D2").Font.Bold = True
    If n > 0 Then wsO.Range("A3").Resize(Application.Min(n, MAX_LIST), 4).Value = outArr
    wsO.Columns("D").NumberFormat = "#,##0.00;[Red]-#,##0.00"
    wsO.Columns("A:D").AutoFit
    wsO.Activate

    MsgBox n & " different cell(s) found." & IIf(n > MAX_LIST, " (first " & MAX_LIST & " listed)", ""), _
           vbInformation, "mod_Compare_Sheets"

CleanExit:
    Application.Calculation = prevCalc
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "mod_Compare_Sheets"
    Resume CleanExit
End Sub

Private Function ResolveSheet(ByVal txt As String) As Worksheet
    Dim p As Long
    txt = Trim$(txt)
    If Left$(txt, 1) = "[" Then
        p = InStr(txt, "]")
        Set ResolveSheet = Workbooks(Mid$(txt, 2, p - 2)).Worksheets(Mid$(txt, p + 1))
    Else
        Set ResolveSheet = ActiveWorkbook.Worksheets(txt)
    End If
End Function

Private Function LastRow(ByVal ws As Worksheet) As Long
    Dim f As Range
    Set f = ws.Cells.Find(What:="*", LookIn:=xlFormulas, SearchOrder:=xlByRows, SearchDirection:=xlPrevious)
    If Not f Is Nothing Then LastRow = f.Row
End Function

Private Function LastCol(ByVal ws As Worksheet) As Long
    Dim f As Range
    Set f = ws.Cells.Find(What:="*", LookIn:=xlFormulas, SearchOrder:=xlByColumns, SearchDirection:=xlPrevious)
    If Not f Is Nothing Then LastCol = f.Column
End Function

Private Function One(ByVal v As Variant) As Variant
    Dim x(1 To 1, 1 To 1) As Variant
    x(1, 1) = v
    One = x
End Function

Private Function Same(ByVal x As Variant, ByVal y As Variant) As Boolean
    If IsError(x) Or IsError(y) Then
        If IsError(x) And IsError(y) Then Same = (CStr(x) = CStr(y))
        Exit Function
    End If
    If IsNum(x) And IsNum(y) Then
        Same = (Abs(CDbl(x) - CDbl(y)) < TOL)
    Else
        Same = (CStr(x) = CStr(y))
    End If
End Function

Private Function IsNum(ByVal v As Variant) As Boolean
    If IsError(v) Or IsEmpty(v) Then Exit Function
    If VarType(v) = vbString Then Exit Function
    IsNum = IsNumeric(v)
End Function

Private Function Show(ByVal v As Variant) As Variant
    If IsError(v) Then
        Show = "#ERROR"
    ElseIf VarType(v) = vbString Then
        Show = "'" & v
    Else
        Show = v
    End If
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