Attribute VB_Name = "mod_Test_Account_Booking"
' @Title: 測試帳戶分配表
' @Covers: n300_vba_103
' @Summary: 登記帳戶名稱、角色、使用人同時段，避免同時重用；唔會儲存任何密碼。
' @Category: closing
' @App: Excel
' @Macro: Book_Test_Account / Check_Account_Bookings
' @Tags: UAT, 權限與控制
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Keeps who uses which test account and when, on the Test Accounts
' sheet. Book_Test_Account refuses a booking that overlaps another one;
' Check_Account_Bookings finds overlaps typed by hand.
' Never write passwords here. If a password column is found, the macro
' stops and asks you to remove it.
'==============================================================

' ---- Settings ----
Private Const SHEET_ACC As String = "Test Accounts"

Private Const MOD_NAME As String = "mod_Test_Account_Booking"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Book_Test_Account()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Book_Test_Account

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

Private Sub Run_Book_Test_Account()
    Dim ws As Worksheet, a As String, ro As String, u As String, f As String, t As String, r As Long, i As Long
    Set ws = GetSh(SHEET_ACC, "Account,Role,Used By,From,To")
    NoPw ws
    a = Ask("Account name:")
    ro = Ask("Role:")
    u = Ask("Used by:", Application.UserName)
    f = Ask("From (date and time):", Format$(Now, "yyyy-mm-dd hh:nn"))
    t = Ask("To (date and time):", Format$(Now + 1 / 6, "yyyy-mm-dd hh:nn"))
    If Len(a) = 0 Or Len(u) = 0 Then Fail "Account and user are needed."
    If Not IsDate(f) Or Not IsDate(t) Then Fail "The times are not valid."
    If CDate(t) <= CDate(f) Then Fail "The end must be after the start."
    For i = 2 To LastRow(ws)
        If StrComp(Txt(ws.Cells(i, 1).Value), a, vbTextCompare) = 0 And IsDate(ws.Cells(i, 4).Value) And IsDate(ws.Cells(i, 5).Value) Then
            If CDate(f) < ws.Cells(i, 5).Value And CDate(t) > ws.Cells(i, 4).Value Then Fail a & " is already booked by " & ws.Cells(i, 3).Value & " (" & ws.Cells(i, 4).Text & " to " & ws.Cells(i, 5).Text & ")."
        End If
    Next i
    r = LastRow(ws) + 1
    ws.Range("D:E").NumberFormat = "yyyy-mm-dd hh:mm"
    PutRow ws, r, a, ro, u, CDate(f), CDate(t)
    ws.Columns.AutoFit
    Say a & " is booked for " & u & "."
End Sub

Public Sub Check_Account_Bookings()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Check_Account_Bookings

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

Private Sub Run_Check_Account_Bookings()
    Dim ws As Worksheet, i As Long, j As Long, n As Long
    Set ws = Sh(SHEET_ACC)
    NoPw ws
    ws.Range("A2").Resize(LastRow(ws), 5).Interior.Pattern = xlNone
    For i = 2 To LastRow(ws) - 1
        For j = i + 1 To LastRow(ws)
            If Len(Txt(ws.Cells(i, 1).Value)) > 0 And StrComp(Txt(ws.Cells(i, 1).Value), Txt(ws.Cells(j, 1).Value), vbTextCompare) = 0 Then
                If Num(ws.Cells(i, 4).Value2) < Num(ws.Cells(j, 5).Value2) And Num(ws.Cells(i, 5).Value2) > Num(ws.Cells(j, 4).Value2) Then
                    ws.Cells(i, 1).Resize(1, 5).Interior.Color = 13551615
                    ws.Cells(j, 1).Resize(1, 5).Interior.Color = 13551615
                    n = n + 1
                End If
            End If
        Next j
    Next i
    Say n & " overlapping booking(s)" & IIf(n > 0, " (red).", ".")
End Sub

Private Sub NoPw(ByVal ws As Worksheet)
    Dim c As Long, h As String
    For c = 1 To LastCol(ws)
        h = LCase$(Txt(ws.Cells(1, c).Value))
        If InStr(h, "password") > 0 Or InStr(h, "pwd") > 0 Or InStr(h, ChrW(&H5BC6) & ChrW(&H78BC)) > 0 Then Fail "Please remove the column """ & ws.Cells(1, c).Value & """ first. Passwords must not be kept in this workbook."
    Next c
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

Private Function Num(ByVal v As Variant) As Double
    If IsError(v) Or IsNull(v) Or IsEmpty(v) Then Exit Function
    If IsNumeric(v) Then Num = CDbl(v)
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
