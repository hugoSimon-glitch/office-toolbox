Attribute VB_Name = "mod_Row_Multiplier"
' @Title: 測試列批量複製並自動換參考號
' @Covers: n300_vba_028
' @Summary: 將一列有效測試資料複製指定次數，自動增加參考號同日期，其餘欄保持一致。
' @Category: cleaning
' @App: Excel
' @Macro: Multiply_Row
' @Tags: UAT, 測試資料
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Select one good data row and run. It is copied as many times as you
' ask, below the data. The number at the end of the Reference goes up by
' one each time (INV-0099 becomes INV-0100) and the date moves by
' DAY_STEP days; all other columns stay the same.
'==============================================================

' ---- Settings ----
Private Const REF_COL As String = "Reference"
Private Const DATE_COL As String = "Date"
Private Const DAY_STEP As Long = 1
Private Const MAX_COPIES As Long = 2000

Private Const MOD_NAME As String = "mod_Row_Multiplier"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Multiply_Row()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Multiply_Row

CleanExit:
    Application.DisplayAlerts = prevAlerts
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    If Err.Number = USER_STOP Then
        If Len(Err.Description) > 0 Then MsgBox Err.Description, vbExclamation, MOD_NAME
    Else
        MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, MOD_NAME
    End If
    Resume CleanExit
End Sub

Private Sub Run_Multiply_Row()
    Dim ws As Worksheet, r As Long, n As Long, i As Long, cR As Long, cD As Long, last As Long, s As String, have As Object
    Set ws = ActiveSheet
    If SelRows(ws).Count <> 1 Then Fail "Select one row only."
    r = SelRows(ws)(1)
    cR = Col(ws, REF_COL)
    cD = Col(ws, DATE_COL, False)
    s = Ask("How many copies?", "10")
    If Not IsNumeric(s) Then Fail "Please type a number."
    n = CLng(s)
    If n < 1 Or n > MAX_COPIES Then Fail "The number must be 1 to " & MAX_COPIES & "."
    Set have = Dict()
    last = LastRow(ws)
    For i = 2 To last
        have(Txt(ws.Cells(i, cR).Value)) = 1
    Next i
    s = Txt(ws.Cells(r, cR).Value)
    ws.Rows(r).Copy ws.Rows(last + 1).Resize(n)
    For i = 1 To n
        Do
            s = Bump(s)
        Loop While have.Exists(s)
        have(s) = 1
        ws.Cells(last + i, cR).Value = s
        If cD > 0 Then
            If IsDate(ws.Cells(r, cD).Value) Then ws.Cells(last + i, cD).Value = ws.Cells(r, cD).Value + i * DAY_STEP
        End If
    Next i
    Say n & " row(s) added, the last reference is " & s & "."
End Sub

Private Function Bump(ByVal s As String) As String
    ' Adds 1 to the digits at the end, keeping leading zeros
    Dim i As Long, d As String
    i = Len(s)
    Do While i > 0
        If Not Mid$(s, i, 1) Like "#" Then Exit Do
        i = i - 1
    Loop
    d = Mid$(s, i + 1)
    If Len(d) = 0 Then
        Bump = s & "-1"
    Else
        Bump = Left$(s, i) & Format$(CDec(d) + 1, String$(Len(d), "0"))
    End If
End Function

' ---- Shared helpers ----

Private Sub Fail(ByVal msg As String)
    Err.Raise USER_STOP, MOD_NAME, msg
End Sub

Private Sub Say(ByVal msg As String)
    MsgBox msg, vbInformation, MOD_NAME
End Sub

Private Function Ask(ByVal msg As String, Optional ByVal def As String = "") As String
    ' Cancel stops the macro quietly
    Dim s As String
    s = InputBox(msg, MOD_NAME, def)
    If StrPtr(s) = 0 Then Fail ""
    Ask = Trim$(s)
End Function

Private Function Txt(ByVal v As Variant) As String
    If IsError(v) Or IsNull(v) Or IsEmpty(v) Then Exit Function
    Txt = Trim$(CStr(v))
End Function

Private Function Dict() As Object
    Set Dict = CreateObject("Scripting.Dictionary")
    Dict.CompareMode = vbTextCompare
End Function

Private Function LastRow(ByVal ws As Worksheet) As Long
    Dim c As Range
    Set c = ws.Cells.Find("*", ws.Cells(1, 1), xlFormulas, xlPart, xlByRows, xlPrevious)
    LastRow = 1
    If Not c Is Nothing Then LastRow = c.Row
End Function

Private Function LastCol(ByVal ws As Worksheet) As Long
    ' Counts hidden columns too, which End(xlToLeft) would skip
    Dim c As Range
    Set c = ws.Rows(1).Find("*", ws.Cells(1, 1), xlFormulas, xlPart, xlByColumns, xlPrevious)
    LastCol = 1
    If Not c Is Nothing Then LastCol = c.Column
End Function

Private Function Col(ByVal ws As Worksheet, ByVal head As String, Optional ByVal must As Boolean = True) As Long
    ' Column number of a header in row 1 (0 when it is optional and missing)
    Dim c As Long
    For c = 1 To LastCol(ws)
        If StrComp(Txt(ws.Cells(1, c).Value), head, vbTextCompare) = 0 Then
            Col = c
            Exit Function
        End If
    Next c
    If must Then Fail "Sheet """ & ws.Name & """ has no column named """ & head & """ in row 1."
End Function

Private Function SelRows(ByVal ws As Worksheet) As Collection
    ' Visible data rows covered by the selection on this sheet
    Dim a As Range, r As Long, n As Long, seen As Object
    Set SelRows = New Collection
    If TypeName(Selection) <> "Range" Then Fail "Select one or more rows on sheet """ & ws.Name & """ first."
    If Not Selection.Worksheet Is ws Then Fail "Go to sheet """ & ws.Name & """ and select the rows first."
    Set seen = Dict()
    n = LastRow(ws)
    For Each a In Selection.Areas
        For r = a.Row To WorksheetFunction.Min(a.Row + a.Rows.Count - 1, n)
            If r > 1 And Not seen.Exists(r) Then
                If Not ws.Rows(r).Hidden Then SelRows.Add r
                seen(r) = 1
            End If
        Next r
    Next a
    If SelRows.Count = 0 Then Fail "No data row is selected on sheet """ & ws.Name & """."
End Function
