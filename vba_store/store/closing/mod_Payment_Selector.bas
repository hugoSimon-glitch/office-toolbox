Attribute VB_Name = "mod_Payment_Selector"
' @Title: 應付款付款週期選擇器
' @Covers: n300_vba_139
' @Summary: 按到期日、折扣日同可用現金建議今次付款清單，最後由用戶逐項確認。
' @Category: closing
' @App: Excel
' @Macro: Suggest_Payments / Finish_Payment_List
' @Tags: 會計與文件
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Needs Payables: Vendor, Document, Due Date, Amount, and if used
' Discount Date and Discount. Suggest_Payments picks what must be paid
' before the next run (oldest due date first), then early-payment
' discounts, within the cash you type. Change Y / blank in Pay, then run
' Finish_Payment_List for the final list. Nothing is paid.
'==============================================================

' ---- Settings ----
Private Const SHEET_AP As String = "Payables"

Private Const MOD_NAME As String = "mod_Payment_Selector"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Suggest_Payments()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Suggest_Payments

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

Private Sub Run_Suggest_Payments()
    Dim ws As Worksheet, o As Worksheet, a As String, b As String, c As String, pd As Double, nx As Double, cash As Variant, r As Long, k As Long, n As Long, due As Double, why As String, amt As Double, dis As Double, sort_ As Double, used As Variant, cut_ As Long
    Set ws = Sh(SHEET_AP)
    a = Ask("Payment date:", Format$(Date, "yyyy-mm-dd"))
    b = Ask("Date of the next payment run:", Format$(Date + 7, "yyyy-mm-dd"))
    c = Replace(Ask("Cash available:"), ",", "")
    If Not IsDate(a) Or Not IsDate(b) Or Not IsNumeric(c) Then Fail "Please check the two dates and the amount."
    pd = CDbl(CDate(a))
    nx = CDbl(CDate(b))
    If nx <= pd Then Fail "The next run must be after the payment date."
    cash = CDec(c)
    Set o = NewSh("Payment Proposal")
    Head o, "Pay,Vendor,Document,Due Date,Amount,Discount,To Pay,Reason,Order"
    k = 1
    For r = 2 To LastRow(ws)
        amt = Num(ws.Cells(r, Col(ws, "Amount")).Value)
        If Len(Txt(ws.Cells(r, Col(ws, "Document")).Value)) > 0 And amt <> 0 Then
            dis = 0
            If IsDate(Cel(ws, r, Col(ws, "Discount Date", False))) Then
                If CDbl(CDate(Cel(ws, r, Col(ws, "Discount Date")))) >= pd Then dis = Num(Cel(ws, r, Col(ws, "Discount", False)))
            End If
            due = 0
            If IsDate(ws.Cells(r, Col(ws, "Due Date")).Value) Then due = Int(CDbl(CDate(ws.Cells(r, Col(ws, "Due Date")).Value)))
            If amt < 0 Then
                why = "Credit note"
                sort_ = 0
            ElseIf due = 0 Then
                why = "No due date: check"
                sort_ = 900000
            ElseIf due < pd Then
                why = "Overdue " & pd - due & " day(s)"
                sort_ = due
            ElseIf due < nx Then
                why = "Due before the next run"
                sort_ = due
            ElseIf dis > 0 Then
                why = "Discount available"
                If CDbl(CDate(Cel(ws, r, Col(ws, "Discount Date")))) >= nx Then why = "Discount can wait for the next run"
                sort_ = IIf(why = "Discount available", 200000, 800000) + due / 1000
            Else
                why = "Can wait"
                sort_ = 800000 + due / 1000
            End If
            k = k + 1
            PutRow o, k, "", ws.Cells(r, Col(ws, "Vendor")).Value, ws.Cells(r, Col(ws, "Document")).Value, ws.Cells(r, Col(ws, "Due Date")).Value, amt, dis, Round(amt - dis, 2), why, sort_
        End If
    Next r
    If k = 1 Then Fail "There is nothing to pay."
    o.Range("A1").Resize(k, 9).Sort o.Range("I1"), xlAscending, Header:=xlYes
    used = CDec(0)
    For r = 2 To k
        If o.Cells(r, 9).Value > 0 And o.Cells(r, 9).Value < 800000 Then
            If used + CDec(o.Cells(r, 7).Value) <= cash Then
                o.Cells(r, 1).Value = "Y"
                used = used + CDec(o.Cells(r, 7).Value)
                n = n + 1
            Else
                o.Cells(r, 8).Value = o.Cells(r, 8).Value & " - NOT ENOUGH CASH"
                o.Cells(r, 8).Interior.Color = 13551615
                cut_ = cut_ + 1
            End If
        End If
    Next r
    o.Columns(9).Delete
    o.Range("A2:A" & k).Interior.Color = 13431551
    Drop o.Range("A2:A" & k), "Y"
    o.Columns(4).NumberFormat = "yyyy-mm-dd"
    o.Range("E:G").NumberFormat = "#,##0.00"
    Look o
    o.Range("K1").Value = "Cash available"
    o.Range("L1").Value = CDbl(cash)
    o.Range("K2").Value = "Selected"
    o.Range("L2").Formula = "=SUMIF(A2:A" & k & ",""Y"",G2:G" & k & ")"
    o.Range("K3").Value = "Cash left"
    o.Range("L3").Formula = "=L1-L2"
    o.Range("L1:L3").NumberFormat = "#,##0.00"
    o.Range("K:L").ColumnWidth = 18
    Say n & " item(s) suggested, " & Format$(used, "#,##0.00") & " in total. " & cut_ & " urgent item(s) do not fit the cash. Credit notes are listed first but not selected."
End Sub

Public Sub Finish_Payment_List()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Finish_Payment_List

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

Private Sub Run_Finish_Payment_List()
    Dim o As Worksheet, f As Worksheet, r As Long, k As Long, t As Variant, tb As Object, v As Variant
    Set o = ActiveSheet
    If Txt(o.Cells(1, 1).Value) <> "Pay" Then Fail "Go to the Payment Proposal sheet first."
    t = CDec(0)
    For r = 2 To LastRow(o)
        If UCase$(Txt(o.Cells(r, 1).Value)) = "Y" Then
            t = t + CDec(o.Cells(r, 7).Value)
            k = k + 1
        End If
    Next r
    If k = 0 Then Fail "No item is marked Y."
    If t > CDec(o.Range("L1").Value) Then
        If Not Yes("The selected items are more than the cash available. Make the list anyway?") Then Exit Sub
    End If
    Set f = NewSh("Payment List")
    Head f, "Vendor,Document,Due Date,To Pay,Reason"
    k = 1
    For r = 2 To LastRow(o)
        If UCase$(Txt(o.Cells(r, 1).Value)) = "Y" Then
            k = k + 1
            PutRow f, k, o.Cells(r, 2).Value, o.Cells(r, 3).Value, o.Cells(r, 4).Value, o.Cells(r, 7).Value, o.Cells(r, 8).Value
        End If
    Next r
    PutRow f, k + 1, "Total", "", Empty, CDbl(t)
    f.Rows(k + 1).Font.Bold = True
    PutRow f, k + 3, "Prepared by:"
    PutRow f, k + 4, "Approved by:"
    f.Columns(3).NumberFormat = "yyyy-mm-dd"
    f.Columns(4).NumberFormat = "#,##0.00"
    f.Columns.AutoFit
    Say k - 1 & " item(s), total " & Format$(t, "#,##0.00") & "."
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

Private Sub Drop(ByVal rng As Range, ByVal list As String)
    ' Drop-down list; existing values stay
    With rng.Validation
        .Delete
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Formula1:=list
        .IgnoreBlank = True
        .ErrorMessage = "Please choose a value from the list."
    End With
End Sub
