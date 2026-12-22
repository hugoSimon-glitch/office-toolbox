Attribute VB_Name = "mod_Case_Entry_Form"
' @Title: 測試個案輸入表單 (UserForm)
' @Covers: n300_vba_005
' @Summary: 用一張輸入表格頁填模組、前置條件、步驟同預期結果，儲存前檢查必填再寫入個案表；因為 .bas 檔帶唔到 UserForm，所以用工作表做表單。
' @Category: closing
' @App: Excel
' @Macro: Open_Case_Form / Save_Case_Form
' @Tags: UAT, 計劃與個案
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Open_Case_Form makes a Case Form sheet: fill the yellow boxes and
' up to 15 steps, then run Save_Case_Form (or press its button).
' Missing fields turn red and nothing is saved until they are filled.
' A normal sheet is used instead of a UserForm, because a .bas file
' cannot carry a form; this also works where forms are blocked.
'==============================================================

' ---- Settings ----
Private Const SHEET_CASES As String = "Cases"
Private Const SHEET_STEPS As String = "Steps"
Private Const SHEET_FORM As String = "Case Form"
Private Const MAX_STEPS As Long = 15

Private Const MOD_NAME As String = "mod_Case_Entry_Form"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Open_Case_Form()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Open_Case_Form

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

Private Sub Run_Open_Case_Form()
    Dim ws As Worksheet, i As Long, a As Variant, b As Object
    If HasSh(SHEET_FORM) Then
        Application.Goto Sh(SHEET_FORM).Range("B2")
        Exit Sub
    End If
    Set ws = NewSh(SHEET_FORM)
    ws.Range("A1").Value = "New test case (* must be filled)"
    ws.Range("A1").Font.Size = 14
    a = Array("Module *", "Title *", "Req ID", "Precondition", "Priority *", "Tester")
    For i = 0 To 5
        ws.Cells(i + 2, 1).Value = a(i)
    Next i
    Head ws, "Step,Action *,Expected *", 9
    For i = 1 To MAX_STEPS
        ws.Cells(i + 9, 1).Value = i
    Next i
    ws.Range("B2:B7").Interior.Color = 13431551
    ws.Range("B10").Resize(MAX_STEPS, 2).Interior.Color = 13431551
    ws.Range("A1").Resize(MAX_STEPS + 9, 3).Borders.Color = 12566463
    ws.Columns(1).ColumnWidth = 16
    ws.Range("B:C").ColumnWidth = 48
    ws.Range("B:C").WrapText = True
    Drop ws.Range("B6"), "High,Medium,Low"
    Set b = ws.Buttons.Add(ws.Range("E2").Left, ws.Range("E2").Top, 110, 28)
    b.Caption = "Save case"
    b.OnAction = "Save_Case_Form"
    Application.Goto ws.Range("B2")
End Sub

Public Sub Save_Case_Form()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Save_Case_Form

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

Private Sub Run_Save_Case_Form()
    Dim f As Worksheet, cs As Worksheet, st As Worksheet, i As Long, r As Long, n As Long, bad As Long, id As String, k As Variant, c As Long
    Set f = Sh(SHEET_FORM)
    Set cs = GetSh(SHEET_CASES, "Case ID,Req ID,Module,Title,Precondition,Priority,Tester,Status")
    Set st = GetSh(SHEET_STEPS, "Case ID,Step,Action,Expected,Result")
    f.Range("B2:B7").Interior.Color = 13431551
    f.Range("B10").Resize(MAX_STEPS, 2).Interior.Color = 13431551
    For Each k In Array("B2", "B3", "B6")
        If Len(Txt(f.Range(k).Value)) = 0 Then
            f.Range(k).Interior.Color = 13551615
            bad = bad + 1
        End If
    Next k
    For i = 10 To 9 + MAX_STEPS
        If Len(Txt(f.Cells(i, 2).Value) & Txt(f.Cells(i, 3).Value)) > 0 Or i = 10 Then
            For c = 2 To 3
                If Len(Txt(f.Cells(i, c).Value)) = 0 Then
                    f.Cells(i, c).Interior.Color = 13551615
                    bad = bad + 1
                End If
            Next c
        End If
    Next i
    If bad > 0 Then Fail bad & " required box(es) are empty (red). Nothing was saved."
    id = NextId(cs, Col(cs, "Case ID"), "TC-", 4)
    r = LastRow(cs) + 1
    cs.Cells(r, Col(cs, "Case ID")).Value = id
    For i = 2 To 7
        c = Col(cs, Replace(f.Cells(i, 1).Value, " *", ""), False)
        If c > 0 Then cs.Cells(r, c).Value = f.Cells(i, 2).Value
    Next i
    If Col(cs, "Status", False) > 0 Then cs.Cells(r, Col(cs, "Status")).Value = "Not Run"
    r = LastRow(st)
    For i = 10 To 9 + MAX_STEPS
        If Len(Txt(f.Cells(i, 2).Value)) > 0 Then
            n = n + 1
            st.Cells(r + n, Col(st, "Case ID")).Value = id
            st.Cells(r + n, Col(st, "Step")).Value = n
            st.Cells(r + n, Col(st, "Action")).Value = f.Cells(i, 2).Value
            st.Cells(r + n, Col(st, "Expected")).Value = f.Cells(i, 3).Value
        End If
    Next i
    f.Range("B3").ClearContents
    f.Range("B10").Resize(MAX_STEPS, 2).ClearContents
    Say id & " saved with " & n & " step(s). The module and other details stay on the form for the next case."
End Sub

' ---- Shared helpers ----

Private Sub Fail(ByVal msg As String)
    Err.Raise USER_STOP, MOD_NAME, msg
End Sub

Private Sub Say(ByVal msg As String)
    MsgBox msg, vbInformation, MOD_NAME
End Sub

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
