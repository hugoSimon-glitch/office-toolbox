Attribute VB_Name = "mod_Daily_Mail_Draft"
' @Title: UAT 日報 Outlook 草稿連圖表
' @Covers: n300_vba_108
' @Summary: 將今日數字、圖表同三項重點放入 Outlook 草稿，收件人由設定表讀取但唔會自動寄出。
' @Category: export
' @App: Excel + Outlook
' @Macro: Draft_Daily_Mail
' @Tags: UAT, 匯報與簽收
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Makes one Outlook draft with today's UAT figures, a bar chart by
' module and up to three points. Recipients and points are on the Daily
' Mail sheet, made on the first run. The draft is saved and shown; this
' macro has no send command.
'==============================================================

' ---- Settings ----
Private Const SHEET_CASES As String = "Cases"
Private Const SHEET_DEFECTS As String = "Defects"
Private Const SHEET_SET As String = "Daily Mail"

Private Const MOD_NAME As String = "mod_Daily_Mail_Draft"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Draft_Daily_Mail()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Draft_Daily_Mail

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

Private Sub Run_Draft_Daily_Mail()
    Dim st As Worksheet, ws As Worksheet, d As Worksheet, r As Long, i As Long, a As Variant, k As Variant, m As Object, n(0 To 4) As Long, x As Long, td As Long, opn As Long, nw As Long, s As String, b As String, ml As Object, p As String, j As Long
    If Not HasSh(SHEET_SET) Then
        Set st = NewSh(SHEET_SET)
        Head st, "Setting,Value"
        For i = 0 To 4
            st.Cells(i + 2, 1).Value = Array("To", "CC", "Point 1", "Point 2", "Point 3")(i)
        Next i
        st.Columns(1).ColumnWidth = 14
        st.Columns(2).ColumnWidth = 70
        st.Range("B2:B6").Interior.Color = 13431551
        Fail "Fill in the " & SHEET_SET & " sheet (separate addresses with ;), then run again."
    End If
    Set st = Sh(SHEET_SET)
    Set ws = Sh(SHEET_CASES)
    Set d = Sh(SHEET_DEFECTS)
    Set m = Dict()
    For r = 2 To LastRow(ws)
        If Len(Txt(ws.Cells(r, Col(ws, "Case ID")).Value)) > 0 Then
            Select Case Verdict(ws.Cells(r, Col(ws, "Status")).Value)
                Case "Pass": x = 1
                Case "Fail": x = 2
                Case "Blocked": x = 3
                Case Else: x = 4
            End Select
            n(x) = n(x) + 1
            n(0) = n(0) + 1
            If IsDate(Cel(ws, r, Col(ws, "Executed On", False))) Then
                If Int(CDbl(CDate(Cel(ws, r, Col(ws, "Executed On"))))) = CDbl(Date) Then td = td + 1
            End If
            k = Txt(ws.Cells(r, Col(ws, "Module")).Value)
            If Not m.Exists(k) Then m(k) = Array(0, 0, 0, 0, 0)
            a = m(k)
            a(x) = a(x) + 1
            a(0) = a(0) + 1
            m(k) = a
        End If
    Next r
    For r = 2 To LastRow(d)
        If Len(Txt(d.Cells(r, Col(d, "Defect ID")).Value)) > 0 Then
            If Not IsClosed(d.Cells(r, Col(d, "Status")).Value) Then opn = opn + 1
            If IsDate(Cel(d, r, Col(d, "Opened", False))) Then
                If Int(CDbl(CDate(Cel(d, r, Col(d, "Opened"))))) = CDbl(Date) Then nw = nw + 1
            End If
        End If
    Next r
    For i = 4 To 6
        p = Txt(st.Cells(i, 2).Value)
        If Len(p) > 0 Then s = s & "<li>" & Html(p) & "</li>"
    Next i
    For Each k In m.Keys
        a = m(k)
        b = b & "<tr><td style='padding:3px 10px 3px 0'>" & Html(k) & "</td><td><table cellspacing='0' cellpadding='0' width='300'><tr>"
        For j = 1 To 4
            If a(j) > 0 Then b = b & "<td height='14' width='" & Round(300 * a(j) / a(0)) & "' bgcolor='" & Choose(j, "#00B050", "#FF5050", "#FFC000", "#BFBFBF") & "'>&nbsp;</td>"
        Next j
        b = b & "</tr></table></td><td style='padding-left:10px'>" & a(1) & " / " & a(0) & "</td></tr>"
    Next k
    Set ml = OutlookApp().CreateItem(0)
    For Each k In Split(Txt(st.Cells(2, 2).Value), ";")
        If Len(Trim$(k)) > 0 Then ml.Recipients.Add Trim$(k)
    Next k
    ml.CC = Txt(st.Cells(3, 2).Value)
    ml.Subject = "UAT daily report " & Format$(Date, "yyyy-mm-dd")
    ml.HTMLBody = "<div style='font-family:Calibri'><p>Run today: <b>" & td & "</b>, new defects today: <b>" & nw & "</b>, open defects: <b>" & opn & "</b></p><p>All cases: " & n(0) & " (passed " & n(1) & ", failed " & n(2) & ", blocked " & n(3) & ", not run " & n(4) & ")</p>" & IIf(Len(s) > 0, "<p>Points:</p><ul>" & s & "</ul>", "") & "<table>" & b & "</table><p style='color:#666'>Green passed, red failed, amber blocked, grey not run.</p></div>"
    ml.Save
    ml.Display
    Say "The draft is ready in Outlook. Please check it before you send it."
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

Private Function Verdict(ByVal v As Variant) As String
    ' Pass / Fail / Blocked / Not Run, English or Chinese
    Dim s As String
    s = LCase$(Txt(v))
    Select Case s
        Case "pass", "passed", "ok", "p", ChrW(&H901A) & ChrW(&H904E): Verdict = "Pass"
        Case "fail", "failed", "f", ChrW(&H5931) & ChrW(&H6557): Verdict = "Fail"
        Case "blocked", "block", "b", ChrW(&H963B) & ChrW(&H585E): Verdict = "Blocked"
        Case Else: Verdict = "Not Run"
    End Select
End Function

Private Function IsClosed(ByVal v As Variant) As Boolean
    Select Case LCase$(Txt(v))
        Case "closed", "done", "completed", "complete", "resolved", "cancelled", "canceled", "rejected", ChrW(&H5DF2) & ChrW(&H95DC) & ChrW(&H9589), ChrW(&H95DC) & ChrW(&H9589), ChrW(&H5B8C) & ChrW(&H6210)
            IsClosed = True
    End Select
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
