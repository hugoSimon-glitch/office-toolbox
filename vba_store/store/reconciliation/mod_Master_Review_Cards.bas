Attribute VB_Name = "mod_Master_Review_Cards"
' @Title: 主檔人手抽查並排卡片
' @Covers: n300_vba_066
' @Summary: 一次顯示一筆舊新資料並排，方便按正確或錯誤，再自動跳下一筆。
' @Category: reconciliation
' @App: Excel
' @Macro: Start_Review_Cards / Card_Correct / Card_Wrong
' @Tags: UAT, 數據遷移與對數
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Shows one record at a time with old and new values side by side and
' differences in amber. Start_Review_Cards asks how many to pick at
' random (0 = all). Press Correct or Wrong: the answer is saved on the
' Card Results sheet and the next record appears.
'==============================================================

' ---- Settings ----
Private Const SHEET_OLD As String = "Old"
Private Const SHEET_NEW As String = "New"
Private Const KEY_COL As String = "Code"
Private Const SHEET_CARD As String = "Review Card"
Private Const SHEET_RES As String = "Card Results"

Private Const MOD_NAME As String = "mod_Master_Review_Cards"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Start_Review_Cards()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Start_Review_Cards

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

Private Sub Run_Start_Review_Cards()
    Dim a As Worksheet, rs As Worksheet, r As Long, n As Long, s As String, have As Object, pool As Collection, i As Long, k As Long, b As Object
    Set a = Sh(SHEET_OLD)
    s = Ask("How many records to check? (0 = all)", "25")
    If Not IsNumeric(s) Then Fail "Please type a number."
    Set rs = GetSh(SHEET_RES, "Key,Result,Checked By,Checked On")
    Set have = Dict()
    For r = 2 To LastRow(rs)
        have(Txt(rs.Cells(r, 1).Value)) = 1
    Next r
    Set pool = New Collection
    For r = 2 To LastRow(a)
        If Len(Txt(a.Cells(r, Col(a, KEY_COL)).Value)) > 0 And Not have.Exists(Txt(a.Cells(r, Col(a, KEY_COL)).Value)) Then pool.Add Txt(a.Cells(r, Col(a, KEY_COL)).Value)
    Next r
    n = CLng(s)
    If n <= 0 Or n > pool.Count Then n = pool.Count
    Randomize
    k = LastRow(rs)
    For i = 1 To n
        r = IIf(n = pool.Count, 1, Int(Rnd * pool.Count) + 1)
        k = k + 1
        PutRow rs, k, pool(r)
        pool.Remove r
        If n > 0 And pool.Count = n - i Then r = 1
    Next i
    If Not HasSh(SHEET_CARD) Then
        With NewSh(SHEET_CARD)
            .Columns(1).ColumnWidth = 24
            .Range("B:C").ColumnWidth = 42
            .Range("A:C").WrapText = True
            .Range("A:C").HorizontalAlignment = xlLeft
            Set b = .Buttons.Add(10, 4, 80, 22)
            b.Caption = "Correct"
            b.OnAction = "Card_Correct"
            Set b = .Buttons.Add(100, 4, 80, 22)
            b.Caption = "Wrong"
            b.OnAction = "Card_Wrong"
            .Rows(1).RowHeight = 30
        End With
    End If
    ShowNext
End Sub

Public Sub Card_Correct()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Card_Correct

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

Private Sub Run_Card_Correct()
    Mark "Correct"
End Sub

Public Sub Card_Wrong()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Card_Wrong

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

Private Sub Run_Card_Wrong()
    Mark "Wrong"
End Sub

Private Sub Mark(ByVal res As String)
    Dim rs As Worksheet, r As Long, k As String
    Set rs = Sh(SHEET_RES)
    k = Txt(Sh(SHEET_CARD).Range("B3").Value)
    For r = 2 To LastRow(rs)
        If Txt(rs.Cells(r, 1).Value) = k And Len(Txt(rs.Cells(r, 2).Value)) = 0 And Len(k) > 0 Then
            PutRow rs, r, k, res, Application.UserName, Now
            rs.Cells(r, 2).Interior.Color = IIf(res = "Correct", 13561798, 13551615)
            Exit For
        End If
    Next r
    ShowNext
End Sub

Private Sub ShowNext()
    Dim cd As Worksheet, rs As Worksheet, a As Worksheet, b As Worksheet, r As Long, k As String, x As Long, y As Long, c As Long, j As Long, n As Long, left_ As Long, u As String, v As String, bad As Long
    Set cd = Sh(SHEET_CARD)
    Set rs = Sh(SHEET_RES)
    Set a = Sh(SHEET_OLD)
    Set b = Sh(SHEET_NEW)
    cd.Range("A2:C500").Clear
    cd.Range("A:C").WrapText = True
    cd.Range("A:C").HorizontalAlignment = xlLeft
    For r = 2 To LastRow(rs)
        If Len(Txt(rs.Cells(r, 2).Value)) = 0 Then
            left_ = left_ + 1
            If Len(k) = 0 Then k = Txt(rs.Cells(r, 1).Value)
        ElseIf Txt(rs.Cells(r, 2).Value) = "Wrong" Then
            bad = bad + 1
        End If
    Next r
    If left_ = 0 Then Fail "All cards are checked. Wrong: " & bad & " of " & LastRow(rs) - 1 & "."
    x = FindKey(a, k)
    y = FindKey(b, k)
    Head cd, "Field,Old,New", 2
    PutRow cd, 3, KEY_COL, k, IIf(y > 0, k, "(missing in New)")
    If y = 0 Then cd.Range("C3").Interior.Color = 13551615
    n = 3
    For c = 1 To LastCol(a)
        If StrComp(Txt(a.Cells(1, c).Value), KEY_COL, vbTextCompare) <> 0 And x > 0 Then
            n = n + 1
            j = Col(b, Txt(a.Cells(1, c).Value), False)
            u = Txt(a.Cells(x, c).Value)
            v = ""
            If y > 0 Then v = Txt(Cel(b, y, j))
            PutRow cd, n, Txt(a.Cells(1, c).Value), u, v
            If u <> v Then cd.Range("B" & n & ":C" & n).Interior.Color = 10284031
        End If
    Next c
    cd.Range("A" & n + 2).Value = left_ & " card(s) left"
    cd.Range("A2:C" & n).Borders.Color = 12566463
    Application.Goto cd.Range("A2")
End Sub

Private Function FindKey(ByVal ws As Worksheet, ByVal k As String) As Long
    Dim r As Long, c As Long
    c = Col(ws, KEY_COL)
    For r = 2 To LastRow(ws)
        If StrComp(Txt(ws.Cells(r, c).Value), k, vbTextCompare) = 0 Then
            FindKey = r
            Exit Function
        End If
    Next r
End Function

' ---- Shared helpers ----

Private Sub Fail(ByVal msg As String)
    Err.Raise USER_STOP, MOD_NAME, msg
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

Private Function HasSh(ByVal shName As String) As Boolean
    Dim w As Worksheet
    For Each w In ActiveWorkbook.Worksheets
        If StrComp(w.Name, shName, vbTextCompare) = 0 Then HasSh = True
    Next w
End Function

Private Function Sh(ByVal shName As String) As Worksheet
    If Not HasSh(shName) Then Fail "Sheet """ & shName & """ was not found. Change the name under Settings if yours is different."
    Set Sh = ActiveWorkbook.Worksheets(shName)
End Function

Private Function NewSh(ByVal shName As String) As Worksheet
    ' Always a new sheet: an existing one is never overwritten
    Dim k As Long, s As String
    s = Left$(shName, 31)
    k = 1
    Do While HasSh(s)
        k = k + 1
        s = Left$(shName, 26) & " (" & k & ")"
    Loop
    Set NewSh = ActiveWorkbook.Worksheets.Add(After:=ActiveWorkbook.Sheets(ActiveWorkbook.Sheets.Count))
    NewSh.Name = s
End Function

Private Function GetSh(ByVal shName As String, ByVal heads As String) As Worksheet
    ' The existing sheet, or a new one with these headers
    If HasSh(shName) Then
        Set GetSh = ActiveWorkbook.Worksheets(shName)
    Else
        Set GetSh = NewSh(shName)
        Head GetSh, heads
    End If
End Function

Private Sub Head(ByVal ws As Worksheet, ByVal heads As String, Optional ByVal r As Long = 1)
    Dim a As Variant, i As Long
    a = Split(heads, ",")
    For i = 0 To UBound(a)
        ws.Cells(r, i + 1).Value = Trim$(a(i))
    Next i
    With ws.Cells(r, 1).Resize(1, UBound(a) + 1)
        .Font.Bold = True
        .Font.Color = vbWhite
        .Interior.Color = 7884319
        .VerticalAlignment = xlCenter
    End With
End Sub

Private Sub PutRow(ByVal ws As Worksheet, ByVal r As Long, ParamArray v() As Variant)
    ' Text that looks like a number, date or formula stays text
    Dim i As Long, x As Variant
    For i = 0 To UBound(v)
        x = v(i)
        If VarType(x) = vbString Then
            If Len(x) > 0 Then
                If IsNumeric(x) Or IsDate(x) Or InStr("=+-@'", Left$(x, 1)) > 0 Then x = "'" & x
            End If
        End If
        If Not IsEmpty(x) And Not IsNull(x) Then ws.Cells(r, i + 1).Value = x
    Next i
End Sub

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

Private Function Cel(ByVal ws As Worksheet, ByVal r As Long, ByVal c As Long) As Variant
    ' Cell value, or empty when the optional column is missing
    If c > 0 Then Cel = ws.Cells(r, c).Value
    If IsError(Cel) Then Cel = Empty
End Function
