Attribute VB_Name = "mod_Voucher_Attachments"
' @Title: 付款憑單編號與附件頁數登記
' @Covers: n300_vba_135
' @Summary: 登記每張付款憑單附件類型同頁數，未齊附件嘅項目變色，避免送批後先發現欠文件。
' @Category: closing
' @App: Excel
' @Macro: New_Voucher / Check_Vouchers
' @Tags: 會計與文件
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Keeps payment vouchers with their attachments. In Attachments write
' type:pages, for example Invoice:2; PO:1. Required Documents says which
' documents each payment type needs. Check_Vouchers adds the pages and
' turns vouchers with missing documents red. New_Voucher gives a number.
'==============================================================

' ---- Settings ----
Private Const SHEET_V As String = "Vouchers"
Private Const SHEET_REQ As String = "Required Documents"

Private Const MOD_NAME As String = "mod_Voucher_Attachments"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub New_Voucher()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_New_Voucher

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

Private Sub Run_New_Voucher()
    Dim ws As Worksheet, r As Long, no As String, p As String, a As String, t As String
    Setup
    Set ws = Sh(SHEET_V)
    p = Ask("Payee:")
    a = Replace(Ask("Amount:"), ",", "")
    If Not IsNumeric(a) Then Fail "The amount is not a number. Nothing was saved."
    t = Ask("Payment type (see " & SHEET_REQ & "):", "Supplier")
    no = NextId(ws, 1, "PV" & Format$(Date, "yyyymm") & "-", 3)
    r = LastRow(ws) + 1
    PutRow ws, r, no, Date, p, CDbl(a), t
    ws.Columns(2).NumberFormat = "yyyy-mm-dd"
    ws.Columns(4).NumberFormat = "#,##0.00"
    Application.Goto ws.Cells(r, 6)
    Say no & " is recorded. Fill in the attachments, then run Check_Vouchers."
End Sub

Public Sub Check_Vouchers()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Check_Vouchers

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

Private Sub Run_Check_Vouchers()
    Dim ws As Worksheet, rq As Worksheet, need As Object, r As Long, k As String, p As Variant, q As Variant, got As Object, s As String, pg As Long, n As Long, bad As Long, w_ As String
    Setup
    Set ws = Sh(SHEET_V)
    Set rq = Sh(SHEET_REQ)
    Set need = Dict()
    For r = 2 To LastRow(rq)
        need(Txt(rq.Cells(r, 1).Value)) = Txt(rq.Cells(r, 2).Value)
    Next r
    For r = 2 To LastRow(ws)
        If Len(Txt(ws.Cells(r, 1).Value)) > 0 Then
            n = n + 1
            Set got = Dict()
            pg = 0
            w_ = ""
            For Each p In Split(Replace(Txt(ws.Cells(r, 6).Value), ",", ";"), ";")
                If Len(Trim$(p)) > 0 Then
                    q = Split(p & ":", ":")
                    If Not IsNumeric(Trim$(q(1))) Then
                        w_ = w_ & ", pages of " & Trim$(q(0))
                    ElseIf CLng(q(1)) < 1 Then
                        w_ = w_ & ", pages of " & Trim$(q(0))
                    Else
                        got(Trim$(q(0))) = 1
                        pg = pg + CLng(q(1))
                    End If
                End If
            Next p
            k = Txt(ws.Cells(r, 5).Value)
            If Not need.Exists(k) Then
                w_ = w_ & ", payment type is not in " & SHEET_REQ
            Else
                For Each p In Split(Replace(need(k), ",", ";"), ";")
                    If Len(Trim$(p)) > 0 And Not got.Exists(Trim$(p)) Then w_ = w_ & ", " & Trim$(p)
                Next p
            End If
            ws.Cells(r, 7).Value = pg
            ws.Cells(r, 8).Value = IIf(Len(w_) > 0, "Missing: " & Mid$(w_, 3), "Complete")
            ws.Cells(r, 1).Resize(1, 8).Interior.Color = IIf(Len(w_) > 0, 13551615, 13561798)
            If Len(w_) > 0 Then bad = bad + 1
        End If
    Next r
    ws.Columns.AutoFit
    Say n & " voucher(s), " & bad & " not complete."
End Sub

Private Sub Setup()
    Dim ws As Worksheet
    Set ws = GetSh(SHEET_V, "Voucher No,Date,Payee,Amount,Payment Type,Attachments,Pages,Result")
    If Not HasSh(SHEET_REQ) Then
        Set ws = GetSh(SHEET_REQ, "Payment Type,Documents")
        PutRow ws, 2, "Supplier", "Invoice; PO; Receipt note"
        PutRow ws, 3, "Staff claim", "Claim form; Receipt"
        PutRow ws, 4, "Utility", "Invoice"
        ws.Columns.AutoFit
    End If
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
