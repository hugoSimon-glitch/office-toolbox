Attribute VB_Name = "mod_Signoff_Chaser"
' @Title: 簽收狀態追蹤與催辦草稿
' @Covers: n300_vba_110
' @Summary: 列出未簽收模組同逾期日數，為負責人建立提醒草稿供人手檢查。
' @Category: export
' @App: Excel + Outlook
' @Macro: Chase_Signoffs
' @Tags: UAT, 匯報與簽收
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Lists modules on the Sign-off sheet that are not signed, with days
' overdue (column Due, added when missing), then makes one Outlook draft
' per owner. Addresses come from Contacts (Name, Email). Drafts only:
' nothing is sent.
'==============================================================

' ---- Settings ----
Private Const SHEET_SIGN As String = "Sign-off"
Private Const SHEET_CONTACTS As String = "Contacts"

Private Const MOD_NAME As String = "mod_Signoff_Chaser"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Chase_Signoffs()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Chase_Signoffs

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

Private Sub Run_Chase_Signoffs()
    Dim ws As Worksheet, ct As Worksheet, o As Worksheet, r As Long, k As Long, d As Variant, late As Variant, own As String, mail As Object, txt_ As Object, x As Variant, a As Variant, m As Object, none As String, s As String, n As Long
    Set ws = Sh(SHEET_SIGN)
    Set mail = Dict()
    Set txt_ = Dict()
    r = AddCol(ws, "Due")
    If HasSh(SHEET_CONTACTS) Then
        Set ct = Sh(SHEET_CONTACTS)
        For r = 2 To LastRow(ct)
            mail(Txt(ct.Cells(r, Col(ct, "Name")).Value)) = Txt(ct.Cells(r, Col(ct, "Email")).Value)
        Next r
    End If
    Set o = NewSh("Waiting Sign-off")
    Head o, "Module,Owner,Due,Days Late,Open Defects,Decision"
    k = 1
    For r = 2 To LastRow(ws)
        If Len(Txt(ws.Cells(r, Col(ws, "Module")).Value)) > 0 And Len(Txt(ws.Cells(r, Col(ws, "Signed On")).Value)) = 0 Then
            d = ws.Cells(r, Col(ws, "Due")).Value
            late = Empty
            If IsDate(d) Then late = WorksheetFunction.Max(0, CLng(Date) - Int(CDbl(CDate(d)))) Else d = "(no date)"
            own = Txt(ws.Cells(r, Col(ws, "Owner")).Value)
            k = k + 1
            PutRow o, k, ws.Cells(r, Col(ws, "Module")).Value, own, d, late, Cel(ws, r, Col(ws, "Open Defects", False)), Cel(ws, r, Col(ws, "Decision", False))
            If Num(late) > 0 Then o.Cells(k, 4).Interior.Color = 13551615
            If Len(own) > 0 Then txt_(own) = txt_(own) & "<li>" & Html(ws.Cells(r, Col(ws, "Module")).Value) & IIf(IsDate(d), " - due " & Format$(d, "yyyy-mm-dd"), "") & IIf(Num(late) > 0, " <b style='color:#C00000'>(" & late & " days late)</b>", "") & "</li>"
            If Len(own) = 0 Then none = none & vbCrLf & "  " & ws.Cells(r, Col(ws, "Module")).Value & " has no owner"
        End If
    Next r
    Look o
    If k = 1 Then Fail "Every module is signed off."
    s = k - 1 & " module(s) are not signed."
    If txt_.Count > 0 Then
        If Yes(s & " Make " & txt_.Count & " reminder draft(s) in Outlook? Nothing will be sent.") Then
            For Each x In txt_.Keys
                Set m = OutlookApp().CreateItem(0)
                If Len(mail(x)) = 0 Then none = none & vbCrLf & "  No e-mail address for " & x
                For Each a In Split(mail(x), ";")
                    If Len(Trim$(a)) > 0 Then m.Recipients.Add Trim$(a)
                Next a
                m.Subject = "Reminder: UAT sign-off"
                m.HTMLBody = "<p>Dear " & Html(x) & ",</p><p>Please review and sign off these modules:</p><ul>" & txt_(x) & "</ul><p>Thank you.</p>"
                m.Save
                m.Display
                n = n + 1
            Next x
        End If
    End If
    Say s & " " & n & " draft(s) made." & none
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

Private Function AddCol(ByVal ws As Worksheet, ByVal head As String) As Long
    ' Like Col, but adds the header at the right when it is missing
    AddCol = Col(ws, head, False)
    If AddCol = 0 Then
        AddCol = LastCol(ws)
        If Len(Txt(ws.Cells(1, AddCol).Value)) > 0 Then AddCol = AddCol + 1
        ws.Cells(1, AddCol).Value = head
        ws.Cells(1, AddCol).Font.Bold = True
    End If
End Function

Private Function Cel(ByVal ws As Worksheet, ByVal r As Long, ByVal c As Long) As Variant
    ' Cell value, or empty when the optional column is missing
    If c > 0 Then Cel = ws.Cells(r, c).Value
    If IsError(Cel) Then Cel = Empty
End Function

Private Function OutlookApp() As Object
    On Error Resume Next
    Set OutlookApp = CreateObject("Outlook.Application")
    On Error GoTo 0
    If OutlookApp Is Nothing Then Fail "Outlook (desktop version) could not be started."
End Function

Private Function Html(ByVal v As Variant) As String
    Html = Replace(Replace(Replace(Replace(Txt(v), "&", "&amp;"), "<", "&lt;"), ">", "&gt;"), vbLf, "<br>")
End Function
