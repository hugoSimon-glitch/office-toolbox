Attribute VB_Name = "mod_Expense_Suggest"
' @Title: 雜項費用自動建議科目
' @Covers: n300_vba_136
' @Summary: 按可修改關鍵字表建議費用科目，附信心等級，冇把握項目留空。
' @Category: cleaning
' @App: Excel
' @Macro: Suggest_Accounts
' @Tags: 會計與文件
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Suggests an account for each line from the words in the Description
' column. Account Keywords (Keyword, Account, Weight) is yours to edit.
' High = clear winner, Medium = one weak match; when two accounts are
' equally likely the account is left blank for you to decide.
'==============================================================

' ---- Settings ----
Private Const SHEET_KEY As String = "Account Keywords"
Private Const COL_DESC As String = "Description"

Private Const MOD_NAME As String = "mod_Expense_Suggest"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Suggest_Accounts()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Suggest_Accounts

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

Private Sub Run_Suggest_Accounts()
    Dim ws As Worksheet, kw As Worksheet, r As Long, i As Long, s As String, d As Object, k As Variant, a As String, b1 As Double, b2 As Double, w_ As Double, n(0 To 2) As Long, cA As Long, cC As Long, cW As Long, hit As String, conf As String
    Set ws = ActiveSheet
    If Not HasSh(SHEET_KEY) Then
        Set kw = NewSh(SHEET_KEY)
        Head kw, "Keyword,Account,Weight"
        s = "taxi,Travelling,2;mtr,Travelling,2;flight,Travelling,2;hotel,Travelling,2;lunch,Entertainment,1;dinner,Entertainment,1;stationery,Office supplies,2;paper,Office supplies,1;courier,Postage,2;stamp,Postage,2;internet,Telephone and internet,2;mobile,Telephone and internet,1;cleaning,Office expenses,2;water,Office expenses,1;audit,Professional fees,2;training,Staff training,2"
        For Each k In Split(s, ";")
            i = i + 1
            PutRow kw, i + 1, Split(k, ",")(0), Split(k, ",")(1), CDbl(Split(k, ",")(2))
        Next k
        kw.Columns.AutoFit
        Application.Goto ws.Range("A1")
    End If
    Set kw = Sh(SHEET_KEY)
    If ws Is kw Then Fail "Go to the expense list first."
    i = Col(ws, COL_DESC)
    cA = AddCol(ws, "Suggested Account")
    cC = AddCol(ws, "Confidence")
    cW = AddCol(ws, "Matched Words")
    For r = 2 To LastRow(ws)
        s = " " & LCase$(Txt(ws.Cells(r, Col(ws, COL_DESC)).Value)) & " "
        If Len(Trim$(s)) > 0 Then
            Set d = Dict()
            hit = ""
            For i = 2 To LastRow(kw)
                a = LCase$(Txt(kw.Cells(i, 1).Value))
                If Len(a) > 0 Then
                    If Found(s, a) Then
                        w_ = Num(kw.Cells(i, 3).Value)
                        If w_ <= 0 Then w_ = 1
                        d(Txt(kw.Cells(i, 2).Value)) = d(Txt(kw.Cells(i, 2).Value)) + w_
                        hit = hit & ", " & a
                    End If
                End If
            Next i
            b1 = 0
            b2 = 0
            a = ""
            For Each k In d.Keys
                If d(k) > b1 Then
                    b2 = b1
                    b1 = d(k)
                    a = k
                ElseIf d(k) > b2 Then
                    b2 = d(k)
                End If
            Next k
            If b1 = 0 Then
                conf = "No match"
            ElseIf b1 = b2 Then
                conf = "Unsure"
                a = ""
            ElseIf b1 >= 2 And b1 >= b2 * 2 Then
                conf = "High"
            Else
                conf = "Medium"
            End If
            ws.Cells(r, cA).Value = a
            ws.Cells(r, cC).Value = conf
            ws.Cells(r, cW).Value = Mid$(hit, 3)
            ws.Cells(r, cC).Interior.Color = IIf(conf = "High", 13561798, IIf(conf = "Medium", 10284031, 13551615))
            n(IIf(conf = "High", 0, IIf(conf = "Medium", 1, 2))) = n(IIf(conf = "High", 0, IIf(conf = "Medium", 1, 2))) + 1
        End If
    Next r
    Say "High " & n(0) & ", medium " & n(1) & ", left blank " & n(2) & ". These are suggestions only; please review them."
End Sub

Private Function Found(ByVal s As String, ByVal k As String) As Boolean
    ' Whole words for Latin text, any position for Chinese
    Dim p As Long, a As String, b As String
    p = InStr(s, k)
    Do While p > 0
        a = Mid$(s, p - 1, 1)
        b = Mid$(s, p + Len(k), 1)
        If (AscW(k) And &HFFFF&) > 255 Or (Not a Like "[a-z0-9]" And Not b Like "[a-z0-9]") Then
            Found = True
            Exit Function
        End If
        p = InStr(p + 1, s, k)
    Loop
End Function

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
