Attribute VB_Name = "mod_Audit_Sample_Cards"
' @Title: 審計紀錄抽查卡片
' @Covers: n300_vba_100
' @Summary: 由審計紀錄隨機選交易，顯示改前改後、用戶同時間，記錄抽查結論。
' @Category: reconciliation
' @App: Excel
' @Macro: Start_Audit_Sample / Audit_OK / Audit_Query
' @Tags: UAT, 權限與控制
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Picks random rows from the Audit Trail sheet and shows them one at a
' time as a card (every column, before and after side by side when the
' columns Before and After exist). Audit_OK, Audit_Query and the next
' card: your conclusion and note are kept on Audit Sample.
'==============================================================

' ---- Settings ----
Private Const SHEET_TRAIL As String = "Audit Trail"
Private Const SHEET_CARD As String = "Audit Card"
Private Const SHEET_SAMPLE As String = "Audit Sample"

Private Const MOD_NAME As String = "mod_Audit_Sample_Cards"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Start_Audit_Sample()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Start_Audit_Sample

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

Private Sub Run_Start_Audit_Sample()
    Dim t As Worksheet, sm As Worksheet, s As String, n As Long, i As Long, j As Long, k As Long, a() As Long, m As Long, have As Object, r As Long, x As Long
    Set t = Sh(SHEET_TRAIL)
    s = Ask("How many rows to check?", "25")
    If Not IsNumeric(s) Then Fail "Please type a number."
    Set sm = GetSh(SHEET_SAMPLE, "Trail Row,Conclusion,Note,Checked By,Checked On")
    Set have = Dict()
    For r = 2 To LastRow(sm)
        have(CLng(Num(sm.Cells(r, 1).Value))) = 1
    Next r
    ReDim a(1 To LastRow(t))
    For r = 2 To LastRow(t)
        If Not have.Exists(r) And WorksheetFunction.CountA(t.Rows(r)) > 0 Then
            m = m + 1
            a(m) = r
        End If
    Next r
    n = WorksheetFunction.Min(CLng(s), m)
    Randomize
    k = LastRow(sm)
    For i = 1 To n
        j = i + Int(Rnd * (m - i + 1))
        x = a(i)
        a(i) = a(j)
        a(j) = x
        sm.Cells(k + i, 1).Value = a(i)
    Next i
    If Not HasSh(SHEET_CARD) Then
        With NewSh(SHEET_CARD)
            .Columns(1).ColumnWidth = 24
            .Range("B:C").ColumnWidth = 44
        End With
    End If
    ShowCard
End Sub

Public Sub Audit_OK()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Audit_OK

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

Private Sub Run_Audit_OK()
    Mark "OK", ""
End Sub

Public Sub Audit_Query()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Audit_Query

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

Private Sub Run_Audit_Query()
    Mark "Query", Ask("What is the question?")
End Sub

Private Sub Mark(ByVal res As String, ByVal note As String)
    Dim sm As Worksheet, r As Long, k As Long
    Set sm = Sh(SHEET_SAMPLE)
    k = Num(Sh(SHEET_CARD).Range("B1").Value)
    For r = 2 To LastRow(sm)
        If Num(sm.Cells(r, 1).Value) = k And k > 0 And Len(Txt(sm.Cells(r, 2).Value)) = 0 Then
            PutRow sm, r, k, res, note, Application.UserName, Now
            sm.Cells(r, 2).Interior.Color = IIf(res = "OK", 13561798, 10284031)
        End If
    Next r
    ShowCard
End Sub

Private Sub ShowCard()
    Dim t As Worksheet, sm As Worksheet, cd As Worksheet, r As Long, k As Long, left_ As Long, c As Long, n As Long, h As String, q As Long
    Set t = Sh(SHEET_TRAIL)
    Set sm = Sh(SHEET_SAMPLE)
    Set cd = Sh(SHEET_CARD)
    cd.Cells.Clear
    cd.Range("A:C").WrapText = True
    cd.Range("A:C").HorizontalAlignment = xlLeft
    For r = 2 To LastRow(sm)
        If Len(Txt(sm.Cells(r, 2).Value)) = 0 Then
            left_ = left_ + 1
            If k = 0 Then k = sm.Cells(r, 1).Value
        ElseIf sm.Cells(r, 2).Value = "Query" Then
            q = q + 1
        End If
    Next r
    If left_ = 0 Then Fail "The sample is finished: " & LastRow(sm) - 1 & " row(s), " & q & " with a question."
    cd.Range("A1").Value = "Trail row"
    cd.Range("B1").Value = k
    cd.Range("C1").Value = left_ & " card(s) left"
    n = 2
    If Col(t, "Before", False) > 0 And Col(t, "After", False) > 0 Then
        Head cd, "Change,Before,After", 3
        PutRow cd, 4, Cel(t, k, Col(t, "Field", False)), t.Cells(k, Col(t, "Before")).Value, t.Cells(k, Col(t, "After")).Value
        cd.Range("B4:C4").Interior.Color = 10284031
        n = 5
    End If
    For c = 1 To LastCol(t)
        h = LCase$(Txt(t.Cells(1, c).Value))
        If h <> "before" And h <> "after" Then
            n = n + 1
            PutRow cd, n, Txt(t.Cells(1, c).Value), t.Cells(k, c).Value
        End If
    Next c
    Application.Goto cd.Range("A1")
End Sub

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

Private Function Num(ByVal v As Variant) As Double
    If IsError(v) Or IsNull(v) Or IsEmpty(v) Then Exit Function
    If IsNumeric(v) Then Num = CDbl(v)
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
