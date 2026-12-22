Attribute VB_Name = "mod_User_Permission_Compare"
' @Title: 兩個用戶權限並排比較
' @Covers: n300_vba_092
' @Summary: 揀兩個用戶後列出相同、獨有同衝突權限，方便按參考用戶開權限。
' @Category: reconciliation
' @App: Excel
' @Macro: Compare_Two_Users
' @Tags: UAT, 權限與控制
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Needs a User Permissions sheet (User, Permission). Type two users: a
' new sheet shows what both have, what only one has, and conflicts from
' the SoD Rules sheet (Permission A, Permission B) if that sheet exists.
'==============================================================

' ---- Settings ----
Private Const SHEET_PERM As String = "User Permissions"
Private Const SHEET_RULES As String = "SoD Rules"

Private Const MOD_NAME As String = "mod_User_Permission_Compare"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Compare_Two_Users()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Compare_Two_Users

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

Private Sub Run_Compare_Two_Users()
    Dim ws As Worksheet, ru As Worksheet, o As Worksheet, a As String, b As String, x As Object, y As Object, r As Long, k As Long, z As Variant, n(1 To 3) As Long, u As String, p As String, q As String
    Set ws = Sh(SHEET_PERM)
    a = Ask("First user (for example the person to copy):")
    b = Ask("Second user:")
    Set x = Dict()
    Set y = Dict()
    For r = 2 To LastRow(ws)
        u = Txt(ws.Cells(r, Col(ws, "User")).Value)
        p = Txt(ws.Cells(r, Col(ws, "Permission")).Value)
        If StrComp(u, a, vbTextCompare) = 0 And Len(p) > 0 Then x(p) = 1
        If StrComp(u, b, vbTextCompare) = 0 And Len(p) > 0 Then y(p) = 1
    Next r
    If x.Count = 0 Then Fail """" & a & """ has no permission in the list."
    If y.Count = 0 Then Fail """" & b & """ has no permission in the list."
    Set o = NewSh("User Compare")
    Head o, "Permission,First,Second,Result"
    o.Cells(1, 2).Value = a
    o.Cells(1, 3).Value = b
    k = 1
    For Each z In x.Keys
        k = k + 1
        If y.Exists(z) Then
            PutRow o, k, z, "Y", "Y", "Both"
            n(1) = n(1) + 1
        Else
            PutRow o, k, z, "Y", "", "Only " & a
            o.Cells(k, 4).Interior.Color = 10284031
            n(2) = n(2) + 1
        End If
    Next z
    For Each z In y.Keys
        If Not x.Exists(z) Then
            k = k + 1
            PutRow o, k, z, "", "Y", "Only " & b
            o.Cells(k, 4).Interior.Color = 16247773
            n(3) = n(3) + 1
        End If
    Next z
    If HasSh(SHEET_RULES) Then
        Set ru = Sh(SHEET_RULES)
        For r = 2 To LastRow(ru)
            p = Txt(ru.Cells(r, Col(ru, "Permission A")).Value)
            q = Txt(ru.Cells(r, Col(ru, "Permission B")).Value)
            If (x.Exists(p) And x.Exists(q)) Or (y.Exists(p) And y.Exists(q)) Then
                k = k + 1
                PutRow o, k, p & " + " & q, IIf(x.Exists(p) And x.Exists(q), "CONFLICT", ""), IIf(y.Exists(p) And y.Exists(q), "CONFLICT", ""), "Conflict"
                o.Cells(k, 4).Interior.Color = 13551615
            End If
        Next r
    End If
    Look o
    Say "Both: " & n(1) & vbCrLf & "Only " & a & ": " & n(2) & vbCrLf & "Only " & b & ": " & n(3) & vbCrLf & "Conflicts: " & k - 1 - n(1) - n(2) - n(3)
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
