Attribute VB_Name = "mod_Header_Compare"
' @Title: 快速產生工作表欄位差異對照報告
' @Category: reconciliation
' @App: Excel
' @Macro: Compare_Headers
' @Summary: 比對兩份表嘅標題列，列出缺少或多出嘅欄位。
' @Covers: vba_xl_18
' @Updated: 2026-12-20
Option Explicit

'==============================================================
' mod_Header_Compare  (covers vba_xl_18)
' Compare the header rows of two sheets and report missing / extra /
' moved columns (e.g. this month's ERP export vs last month's).
'   You are asked for the two sheet names (defaults "Old" and "New";
'   use [Book.xlsx]Sheet for another open workbook) and the header row.
'   Matching ignores case and extra spaces.
' Output sheet "Header_Diff":
'   Header, Old column, New column, Status:
'   "Same position" / "Moved" / "Missing in New" / "New only"
'==============================================================

Private Const SH_OUT As String = "Header_Diff"

Public Sub Compare_Headers()
    Dim prevScreen As Boolean
    Dim wsA As Worksheet
    Dim wsB As Worksheet
    Dim wsO As Worksheet
    Dim txt As String
    Dim hRow As Long
    Dim dA As Object
    Dim dB As Object
    Dim k As Variant
    Dim r As Long
    Dim nMiss As Long
    Dim nNew As Long
    Dim nMoved As Long

    prevScreen = Application.ScreenUpdating
    On Error GoTo ErrHandler

    txt = InputBox("OLD / reference sheet:", "mod_Header_Compare", "Old")
    If Len(txt) = 0 Then GoTo CleanExit
    Set wsA = ResolveSheet(txt)
    txt = InputBox("NEW sheet:", "mod_Header_Compare", "New")
    If Len(txt) = 0 Then GoTo CleanExit
    Set wsB = ResolveSheet(txt)
    txt = InputBox("Header row number:", "mod_Header_Compare", "1")
    If Not IsNumeric(txt) Then GoTo CleanExit
    hRow = CLng(txt)

    Application.ScreenUpdating = False
    Set dA = Headers(wsA, hRow)
    Set dB = Headers(wsB, hRow)

    Set wsO = GetOrCreateSheet(ActiveWorkbook, SH_OUT)
    wsO.Cells.Clear
    wsO.Range("A1").Value = "Old: " & wsA.Parent.Name & " / " & wsA.Name & "   New: " & wsB.Parent.Name & " / " & wsB.Name
    wsO.Range("A3:D3").Value = Array("Header", "Old column", "New column", "Status")
    wsO.Range("A1:D3").Font.Bold = True
    r = 3

    For Each k In dA.Keys
        r = r + 1
        wsO.Cells(r, 1).Value = "'" & dA(k)(0)
        wsO.Cells(r, 2).Value = ColLetter(dA(k)(1))
        If dB.Exists(k) Then
            wsO.Cells(r, 3).Value = ColLetter(dB(k)(1))
            If dA(k)(1) = dB(k)(1) Then
                wsO.Cells(r, 4).Value = "Same position"
            Else
                wsO.Cells(r, 4).Value = "Moved"
                wsO.Range(wsO.Cells(r, 1), wsO.Cells(r, 4)).Interior.Color = 10284031
                nMoved = nMoved + 1
            End If
        Else
            wsO.Cells(r, 4).Value = "Missing in New"
            wsO.Range(wsO.Cells(r, 1), wsO.Cells(r, 4)).Interior.Color = 13551615
            nMiss = nMiss + 1
        End If
    Next k
    For Each k In dB.Keys
        If Not dA.Exists(k) Then
            r = r + 1
            wsO.Cells(r, 1).Value = "'" & dB(k)(0)
            wsO.Cells(r, 3).Value = ColLetter(dB(k)(1))
            wsO.Cells(r, 4).Value = "New only"
            wsO.Range(wsO.Cells(r, 1), wsO.Cells(r, 4)).Interior.Color = 13561798
            nNew = nNew + 1
        End If
    Next k
    wsO.Columns("A:D").AutoFit
    wsO.Activate

    MsgBox "Missing in New: " & nMiss & vbCrLf & "New only: " & nNew & vbCrLf & "Moved: " & nMoved, _
           vbInformation, "mod_Header_Compare"

CleanExit:
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "mod_Header_Compare"
    Resume CleanExit
End Sub

' normalised header -> Array(original text, column number). Duplicate
' headers get " (2)", " (3)" ... added so they are still compared.
Private Function Headers(ByVal ws As Worksheet, ByVal hRow As Long) As Object
    Dim d As Object
    Dim lastCol As Long
    Dim c As Long
    Dim raw As String
    Dim k As String
    Dim n As Long
    Set d = CreateObject("Scripting.Dictionary")
    lastCol = ws.Cells(hRow, ws.Columns.Count).End(xlToLeft).Column
    For c = 1 To lastCol
        If Not IsError(ws.Cells(hRow, c).Value) Then
            raw = Trim$(CStr(ws.Cells(hRow, c).Value))
            If Len(raw) > 0 Then
                k = Norm(raw)
                If d.Exists(k) Then
                    n = 2
                    Do While d.Exists(k & " (" & n & ")")
                        n = n + 1
                    Loop
                    k = k & " (" & n & ")"
                    raw = raw & " (" & n & ")"
                End If
                d.Add k, Array(raw, c)
            End If
        End If
    Next c
    Set Headers = d
End Function

Private Function Norm(ByVal s As String) As String
    s = UCase$(Trim$(Replace(s, Chr$(160), " ")))
    Do While InStr(s, "  ") > 0
        s = Replace(s, "  ", " ")
    Loop
    Norm = s
End Function

Private Function ColLetter(ByVal c As Long) As String
    ColLetter = Split(Cells(1, c).Address(True, False), "$")(0)
End Function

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