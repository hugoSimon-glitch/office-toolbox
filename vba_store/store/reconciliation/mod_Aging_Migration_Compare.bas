Attribute VB_Name = "mod_Aging_Migration_Compare"
' @Title: 未清單據帳齡遷移前後比較
' @Covers: n300_vba_069
' @Summary: 用同一截止日重新計算新舊帳齡，標示轉咗帳齡組別嘅單據。
' @Category: reconciliation
' @App: Excel
' @Macro: Compare_Aging
' @Tags: UAT, 數據遷移與對數
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Compares open items on the Old and New sheets (Document, Due Date,
' Amount) using the same cut-off date for both. Lists every document
' that changed ageing bucket, amount or is missing, and shows bucket
' totals before and after.
'==============================================================

' ---- Settings ----
Private Const SHEET_OLD As String = "Old"
Private Const SHEET_NEW As String = "New"

Private Const MOD_NAME As String = "mod_Aging_Migration_Compare"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Compare_Aging()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Compare_Aging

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

Private Sub Run_Compare_Aging()
    Dim a As Worksheet, b As Worksheet, o As Worksheet, x As Object, y As Object, s As String, cut As Double, k As Variant, n As Long, i As Long, u As Variant, v As Variant, why As String, nm As Variant
    Dim t(0 To 5, 0 To 1) As Double
    Set a = Sh(SHEET_OLD)
    Set b = Sh(SHEET_NEW)
    s = Ask("Cut-off date:", Format$(Date, "yyyy-mm-dd"))
    If Not IsDate(s) Then Fail "That is not a date."
    cut = CDbl(CDate(s))
    Set x = Items(a, cut)
    Set y = Items(b, cut)
    nm = Array("Not due", "1-30", "31-60", "61-90", "Over 90", "No due date")
    Set o = NewSh("Aging Compare")
    Head o, "Bucket,Old,New,Difference"
    For Each k In x.Keys
        t(x(k)(1), 0) = t(x(k)(1), 0) + x(k)(0)
    Next k
    For Each k In y.Keys
        t(y(k)(1), 1) = t(y(k)(1), 1) + y(k)(0)
    Next k
    For i = 0 To 5
        PutRow o, i + 2, nm(i), Round(t(i, 0), 2), Round(t(i, 1), 2), Round(t(i, 1) - t(i, 0), 2)
    Next i
    Head o, "Document,Old Amount,New Amount,Old Bucket,New Bucket,Problem", 10
    n = 10
    For Each k In x.Keys
        u = x(k)
        why = ""
        If Not y.Exists(k) Then
            n = n + 1
            PutRow o, n, k, u(0), Empty, nm(u(1)), "", "Missing in New"
        Else
            v = y(k)
            If u(1) <> v(1) Then why = "Bucket changed (due " & Show(u(2)) & " / " & Show(v(2)) & ")"
            If Abs(u(0) - v(0)) > 0.004 Then why = why & IIf(Len(why) > 0, "; ", "") & "Amount changed"
            If Len(why) > 0 Then
                n = n + 1
                PutRow o, n, k, u(0), v(0), nm(u(1)), nm(v(1)), why
            End If
        End If
    Next k
    For Each k In y.Keys
        If Not x.Exists(k) Then
            n = n + 1
            PutRow o, n, k, Empty, y(k)(0), "", nm(y(k)(1)), "Extra in New"
        End If
    Next k
    o.Range("B:C").NumberFormat = "#,##0.00"
    o.Range("D2:D7").NumberFormat = "#,##0.00"
    o.Columns.AutoFit
    Say n - 10 & " document(s) differ at " & Format$(cut, "yyyy-mm-dd") & "."
End Sub

Private Function Items(ByVal ws As Worksheet, ByVal cut As Double) As Object
    Dim r As Long, k As String, d As Variant, g_ As Long, late As Double, amt As Double, all_ As Object
    Set all_ = Dict()
    For r = 2 To LastRow(ws)
        k = Txt(ws.Cells(r, Col(ws, "Document")).Value)
        If Len(k) > 0 Then
            If all_.Exists(k) Then Fail "Document " & k & " is on sheet " & ws.Name & " more than once."
            d = ws.Cells(r, Col(ws, "Due Date")).Value
            amt = Num(ws.Cells(r, Col(ws, "Amount")).Value)
            If IsDate(d) Then
                late = cut - Int(CDbl(CDate(d)))
                g_ = IIf(late <= 0, 0, IIf(late <= 30, 1, IIf(late <= 60, 2, IIf(late <= 90, 3, 4))))
            Else
                g_ = 5
            End If
            all_(k) = Array(amt, g_, d)
        End If
    Next r
    Set Items = all_
End Function

Private Function Show(ByVal d As Variant) As String
    If IsDate(d) Then Show = Format$(CDate(d), "yyyy-mm-dd") Else Show = "blank"
End Function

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
