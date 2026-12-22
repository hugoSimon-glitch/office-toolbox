Attribute VB_Name = "mod_Bank_Balance_View"
' @Title: 銀行多戶口日結餘一覽
' @Covers: n300_vba_138
' @Summary: 合併各戶口期初、存入、支出同期末，列出低於設定最低結餘嘅戶口。
' @Category: closing
' @App: Excel
' @Macro: Show_Bank_Balances
' @Tags: 會計與文件
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Needs Bank Accounts (Account, Currency, Opening, Minimum) and Bank
' Movements (Date, Account, In, Out). For a chosen period it shows
' opening, received, paid and closing per account, plus the lowest
' end-of-day balance. Accounts below their minimum turn red.
'==============================================================

' ---- Settings ----
Private Const SHEET_ACC As String = "Bank Accounts"
Private Const SHEET_MOV As String = "Bank Movements"

Private Const MOD_NAME As String = "mod_Bank_Balance_View"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Show_Bank_Balances()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Show_Bank_Balances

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

Private Sub Run_Show_Bank_Balances()
    Dim ac As Worksheet, mv As Worksheet, o As Worksheet, a As String, b As String, f As Double, t As Double, r As Long, i As Long, k As Long, no As String, op As Variant, x As Variant, inn As Variant, out_ As Variant, low As Variant, day_ As Object, d As Double, low_d As Double, bad As Long, unk As Object, known As Object
    Set ac = Sh(SHEET_ACC)
    Set mv = Sh(SHEET_MOV)
    a = Ask("From date:", Format$(Date - Day(Date) + 1, "yyyy-mm-dd"))
    b = Ask("To date:", Format$(Date, "yyyy-mm-dd"))
    If Not IsDate(a) Or Not IsDate(b) Then Fail "Please type dates such as 2026-01-31."
    f = CDbl(CDate(a))
    t = CDbl(CDate(b))
    If t < f Or t - f > 1100 Then Fail "The period is not valid."
    Set unk = Dict()
    Set known = Dict()
    Set o = NewSh("Bank Balances")
    Head o, "Account,Currency,Opening,In,Out,Closing,Lowest Day Balance,Lowest On,Minimum,Result"
    k = 1
    For r = 2 To LastRow(ac)
        no = Txt(ac.Cells(r, Col(ac, "Account")).Value)
        If Len(no) > 0 Then
            known(no) = 1
            op = CDec(Num(ac.Cells(r, Col(ac, "Opening")).Value))
            inn = CDec(0)
            out_ = CDec(0)
            Set day_ = Dict()
            For i = 2 To LastRow(mv)
                If StrComp(Txt(mv.Cells(i, Col(mv, "Account")).Value), no, vbTextCompare) = 0 And IsDate(mv.Cells(i, Col(mv, "Date")).Value) Then
                    d = Int(CDbl(CDate(mv.Cells(i, Col(mv, "Date")).Value)))
                    x = CDec(Num(mv.Cells(i, Col(mv, "In")).Value)) - CDec(Num(mv.Cells(i, Col(mv, "Out")).Value))
                    If d < f Then
                        op = op + x
                    ElseIf d <= t Then
                        inn = inn + CDec(Num(mv.Cells(i, Col(mv, "In")).Value))
                        out_ = out_ + CDec(Num(mv.Cells(i, Col(mv, "Out")).Value))
                        day_(CStr(d)) = CDec(day_(CStr(d))) + x
                    End If
                End If
            Next i
            x = op
            low = Empty
            For d = f To t
                If day_.Exists(CStr(d)) Then x = x + day_(CStr(d))
                If IsEmpty(low) Then
                    low = x
                    low_d = d
                ElseIf x < low Then
                    low = x
                    low_d = d
                End If
            Next d
            k = k + 1
            PutRow o, k, no, Txt(Cel(ac, r, Col(ac, "Currency", False))), CDbl(op), CDbl(inn), CDbl(out_), CDbl(op + inn - out_), CDbl(low), CDate(low_d), Num(ac.Cells(r, Col(ac, "Minimum")).Value)
            If op + inn - out_ < Num(ac.Cells(r, Col(ac, "Minimum")).Value) Then
                o.Cells(k, 10).Value = "Below minimum"
                o.Cells(k, 10).Interior.Color = 13551615
                bad = bad + 1
            ElseIf low < Num(ac.Cells(r, Col(ac, "Minimum")).Value) Then
                o.Cells(k, 10).Value = "Was below minimum"
                o.Cells(k, 10).Interior.Color = 10284031
            Else
                o.Cells(k, 10).Value = "OK"
            End If
        End If
    Next r
    For i = 2 To LastRow(mv)
        no = Txt(mv.Cells(i, Col(mv, "Account")).Value)
        If Len(no) > 0 And Not known.Exists(no) Then unk(no) = 1
    Next i
    o.Range("C:G,I:I").NumberFormat = "#,##0.00"
    o.Columns(8).NumberFormat = "yyyy-mm-dd"
    Look o
    Say k - 1 & " account(s), " & bad & " below the minimum at " & b & ". Different currencies are not added together." & IIf(unk.Count > 0, vbCrLf & "Movements for unknown accounts: " & Join(unk.Keys, ", "), "")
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

Private Function Cel(ByVal ws As Worksheet, ByVal r As Long, ByVal c As Long) As Variant
    ' Cell value, or empty when the optional column is missing
    If c > 0 Then Cel = ws.Cells(r, c).Value
    If IsError(Cel) Then Cel = Empty
End Function
