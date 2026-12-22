Attribute VB_Name = "mod_GoNoGo_Votes"
' @Title: Go / No-Go 投票記錄表
' @Covers: n300_vba_112
' @Summary: 記錄每位決策人意見、條件同日期，未回覆或者有條件批准會清楚標示。
' @Category: closing
' @App: Excel
' @Macro: Make_Vote_Sheet / Record_Vote / Show_Vote_Result
' @Tags: UAT, 匯報與簽收
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Make_Vote_Sheet creates the Go / No-Go sheet; list the decision makers
' there. Record_Vote saves a vote with conditions and date.
' Show_Vote_Result gives the overall position: any No-Go = NO-GO,
' missing votes = WAITING, any condition = GO WITH CONDITIONS.
'==============================================================

' ---- Settings ----
Private Const SHEET_VOTE As String = "Go No-Go"

Private Const MOD_NAME As String = "mod_GoNoGo_Votes"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Make_Vote_Sheet()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Make_Vote_Sheet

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

Private Sub Run_Make_Vote_Sheet()
    Dim ws As Worksheet
    Set ws = GetSh(SHEET_VOTE, "Name,Role,Vote,Conditions,Condition Met,Voted On")
    Drop ws.Range("C2:C60"), "Go,Go with conditions,No-Go"
    Drop ws.Range("E2:E60"), "Yes,No"
    ws.Range("A:C").ColumnWidth = 22
    ws.Columns(4).ColumnWidth = 50
    ws.Range("E:F").ColumnWidth = 16
    Application.Goto ws.Range("A2")
End Sub

Public Sub Record_Vote()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Record_Vote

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

Private Sub Run_Record_Vote()
    Dim ws As Worksheet, r As Long, n As String, v As String, c As String, i As Long
    Set ws = Sh(SHEET_VOTE)
    n = Ask("Name of the decision maker:")
    For i = 2 To LastRow(ws)
        If StrComp(Txt(ws.Cells(i, 1).Value), n, vbTextCompare) = 0 And Len(n) > 0 Then r = i
    Next i
    If r = 0 Then Fail """" & n & """ is not on the list. Add the name to the sheet first."
    Select Case LCase$(Ask("Vote: 1 = Go, 2 = Go with conditions, 3 = No-Go"))
        Case "1", "go": v = "Go"
        Case "2": v = "Go with conditions"
        Case "3", "no-go", "no go": v = "No-Go"
        Case Else: Fail "Type 1, 2 or 3. Nothing was saved."
    End Select
    If v <> "Go" Then c = Ask(IIf(v = "No-Go", "Reason:", "Conditions:"))
    If v <> "Go" And Len(c) = 0 Then Fail "A reason or condition is needed. Nothing was saved."
    If Len(Txt(ws.Cells(r, 3).Value)) > 0 Then
        If Not Yes(n & " already voted """ & ws.Cells(r, 3).Value & """. Replace it?") Then Exit Sub
        c = c & IIf(Len(c) > 0, " ", "") & "(earlier vote: " & ws.Cells(r, 3).Value & ")"
    End If
    ws.Cells(r, 3).Value = v
    ws.Cells(r, 4).Value = c
    ws.Cells(r, 6).Value = Now
    ws.Cells(r, 6).NumberFormat = "yyyy-mm-dd hh:mm"
    Paint ws
End Sub

Public Sub Show_Vote_Result()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Show_Vote_Result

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

Private Sub Run_Show_Vote_Result()
    Dim ws As Worksheet, r As Long, g_ As Long, c As Long, x As Long, w_ As Long, s As String, wait_ As String, ncond As String
    Set ws = Sh(SHEET_VOTE)
    Paint ws
    For r = 2 To LastRow(ws)
        If Len(Txt(ws.Cells(r, 1).Value)) > 0 Then
            Select Case LCase$(Txt(ws.Cells(r, 3).Value))
                Case "go"
                    g_ = g_ + 1
                Case "no-go"
                    x = x + 1
                Case "go with conditions"
                    If LCase$(Txt(ws.Cells(r, 5).Value)) = "yes" Then
                        g_ = g_ + 1
                    Else
                        c = c + 1
                        ncond = ncond & vbCrLf & "  " & ws.Cells(r, 1).Value & ": " & Txt(ws.Cells(r, 4).Value)
                    End If
                Case Else
                    w_ = w_ + 1
                    wait_ = wait_ & " " & ws.Cells(r, 1).Value & ";"
            End Select
        End If
    Next r
    If g_ + x + c + w_ = 0 Then Fail "The list is empty."
    s = IIf(x > 0, "NO-GO", IIf(w_ > 0, "WAITING", IIf(c > 0, "GO WITH CONDITIONS", "GO")))
    Say "Position: " & s & vbCrLf & "Go " & g_ & ", with open conditions " & c & ", No-Go " & x & ", no answer " & w_ & IIf(Len(wait_) > 0, vbCrLf & "Waiting for:" & wait_, "") & IIf(Len(ncond) > 0, vbCrLf & "Open conditions:" & ncond, "")
End Sub

Private Sub Paint(ByVal ws As Worksheet)
    Dim r As Long, s As String
    For r = 2 To LastRow(ws)
        If Len(Txt(ws.Cells(r, 1).Value)) > 0 Then
            s = LCase$(Txt(ws.Cells(r, 3).Value))
            ws.Cells(r, 1).Resize(1, 6).Interior.Color = IIf(s = "go", 13561798, IIf(s = "no-go", 13551615, IIf(Len(s) = 0, 14277081, 10284031)))
        End If
    Next r
End Sub

' ---- Shared helpers ----

Private Sub Fail(ByVal msg As String)
    Err.Raise USER_STOP, MOD_NAME, msg
End Sub

Private Sub Say(ByVal msg As String)
    MsgBox msg, vbInformation, MOD_NAME
End Sub

Private Function Yes(ByVal msg As String) As Boolean
    Yes = (MsgBox(msg, vbYesNo + vbQuestion, MOD_NAME) = vbYes)
End Function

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

Private Function LastRow(ByVal ws As Worksheet) As Long
    Dim c As Range
    Set c = ws.Cells.Find("*", ws.Cells(1, 1), xlFormulas, xlPart, xlByRows, xlPrevious)
    LastRow = 1
    If Not c Is Nothing Then LastRow = c.Row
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
