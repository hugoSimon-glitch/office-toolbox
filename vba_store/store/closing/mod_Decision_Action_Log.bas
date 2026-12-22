Attribute VB_Name = "mod_Decision_Action_Log"
' @Title: 項目會議決定與行動編號登記
' @Covers: n300_vba_117
' @Summary: 會議表輸入決定或行動後自動配編號、日期同狀態，再彙總到總登記表。
' @Category: closing
' @App: Excel
' @Macro: Register_Notes / Show_Open_Actions
' @Tags: UAT, 匯報與簽收
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Write meeting notes on the Meeting Notes sheet: Type (Decision or
' Action), Text, Owner, Due. Register_Notes gives each line a number
' (DEC-001, ACT-001), copies it to the Decision Register with date and
' meeting name, and writes the number back. Numbered lines are skipped.
'==============================================================

' ---- Settings ----
Private Const SHEET_NOTES As String = "Meeting Notes"
Private Const SHEET_REG As String = "Decision Register"

Private Const MOD_NAME As String = "mod_Decision_Action_Log"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Register_Notes()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Register_Notes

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

Private Sub Run_Register_Notes()
    Dim ws As Worksheet, o As Worksheet, r As Long, k As Long, t As String, m As String, no As String, n As Long, w_ As String
    If Not HasSh(SHEET_NOTES) Then
        Set ws = GetSh(SHEET_NOTES, "Type,Text,Owner,Due,No.")
        Drop ws.Range("A2:A200"), "Decision,Action"
        ws.Columns(2).ColumnWidth = 70
        Fail "The sheet is ready. Write your notes there, then run again."
    End If
    Set ws = Sh(SHEET_NOTES)
    m = Ask("Meeting name:", "UAT meeting")
    Set o = GetSh(SHEET_REG, "No.,Date,Meeting,Type,Text,Owner,Due,Status,Closed On")
    For r = 2 To LastRow(ws)
        If Len(Txt(ws.Cells(r, 2).Value)) > 0 And Len(Txt(ws.Cells(r, 5).Value)) = 0 Then
            t = LCase$(Left$(Txt(ws.Cells(r, 1).Value), 3))
            If t <> "dec" And t <> "act" Then
                w_ = w_ & vbCrLf & "  Row " & r & ": Type must be Decision or Action"
            Else
                If t = "act" And (Len(Txt(ws.Cells(r, 3).Value)) = 0 Or Not IsDate(ws.Cells(r, 4).Value)) Then w_ = w_ & vbCrLf & "  Row " & r & ": action has no owner or due date"
                no = NextId(o, 1, UCase$(t) & "-", 3)
                k = LastRow(o) + 1
                PutRow o, k, no, Date, m, IIf(t = "dec", "Decision", "Action"), ws.Cells(r, 2).Value, ws.Cells(r, 3).Value, ws.Cells(r, 4).Value, IIf(t = "dec", "Decided", "Open")
                ws.Cells(r, 5).Value = no
                n = n + 1
            End If
        End If
    Next r
    o.Range("B:B,G:G,I:I").NumberFormat = "yyyy-mm-dd"
    Look o
    Say n & " line(s) registered." & IIf(Len(w_) > 0, vbCrLf & "Please check:" & w_, "")
End Sub

Public Sub Show_Open_Actions()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Show_Open_Actions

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

Private Sub Run_Show_Open_Actions()
    Dim o As Worksheet, r As Long, n As Long, late As Long, s As String
    Set o = Sh(SHEET_REG)
    For r = 2 To LastRow(o)
        If o.Cells(r, 4).Value = "Action" And Not IsClosed(o.Cells(r, 8).Value) Then
            n = n + 1
            o.Cells(r, 7).Interior.Pattern = xlNone
            If IsDate(o.Cells(r, 7).Value) Then
                If o.Cells(r, 7).Value < Date Then
                    late = late + 1
                    o.Cells(r, 7).Interior.Color = 13551615
                    If late <= 15 Then s = s & vbCrLf & "  " & o.Cells(r, 1).Value & " " & o.Cells(r, 6).Value & ": " & Left$(o.Cells(r, 5).Value, 60)
                End If
            End If
        End If
    Next r
    Say n & " open action(s), " & late & " overdue." & s
End Sub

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

Private Sub Look(ByVal ws As Worksheet)
    ' Column widths, wrapping and a filter on row 1
    Dim c As Long, n As Long
    n = LastCol(ws)
    ws.Range(ws.Columns(1), ws.Columns(n)).AutoFit
    For c = 1 To n
        If ws.Columns(c).ColumnWidth > 50 Then
            ws.Columns(c).ColumnWidth = 50
            ws.Columns(c).WrapText = True
        End If
    Next c
    If Not ws.AutoFilterMode And LastRow(ws) > 1 Then ws.Cells(1, 1).Resize(LastRow(ws), n).AutoFilter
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

Private Function NextId(ByVal ws As Worksheet, ByVal c As Long, ByVal prefix As String, Optional ByVal digits As Long = 3) As String
    ' Highest number already used with this prefix, plus one
    Dim r As Long, s As String, m As Double
    For r = 2 To LastRow(ws)
        s = Txt(ws.Cells(r, c).Value)
        If StrComp(Left$(s, Len(prefix)), prefix, vbTextCompare) = 0 Then
            s = Mid$(s, Len(prefix) + 1)
            If Len(s) > 0 And Len(s) < 10 And Not s Like "*[!0-9]*" Then
                If CDbl(s) > m Then m = CDbl(s)
            End If
        End If
    Next r
    NextId = prefix & Format$(m + 1, String$(digits, "0"))
End Function

Private Sub Drop(ByVal rng As Range, ByVal list As String)
    ' Drop-down list; existing values stay
    With rng.Validation
        .Delete
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Formula1:=list
        .IgnoreBlank = True
        .ErrorMessage = "Please choose a value from the list."
    End With
End Sub

Private Function IsClosed(ByVal v As Variant) As Boolean
    Select Case LCase$(Txt(v))
        Case "closed", "done", "completed", "complete", "resolved", "cancelled", "canceled", "rejected", ChrW(&H5DF2) & ChrW(&H95DC) & ChrW(&H9589), ChrW(&H95DC) & ChrW(&H9589), ChrW(&H5B8C) & ChrW(&H6210)
            IsClosed = True
    End Select
End Function
