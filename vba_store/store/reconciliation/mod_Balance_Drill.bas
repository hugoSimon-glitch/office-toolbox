Attribute VB_Name = "mod_Balance_Drill"
' @Title: 兩系統餘額按科目群組鑽取
' @Covers: n300_vba_074
' @Summary: 由群組差額雙擊展開科目，再展開單據，逐層搵出差額來源。
' @Category: reconciliation
' @App: Excel
' @Macro: Show_Group_Differences / Drill_Down
' @Tags: UAT, 數據遷移與對數
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Old and New sheets need Group, Account, Document and Amount.
' Show_Group_Differences lists each group with a difference. Select a
' line and run Drill_Down to open its accounts, and again on an account
' to open its documents. Running it on an open line closes it.
' For double-click, right-click the Balance Drill tab, View Code, paste:
'   Private Sub Worksheet_BeforeDoubleClick(ByVal Target As Range, Cancel As Boolean)
'       Cancel = True: Drill_Down
'   End Sub
'==============================================================

' ---- Settings ----
Private Const SHEET_OLD As String = "Old"
Private Const SHEET_NEW As String = "New"
Private Const SHEET_DRILL As String = "Balance Drill"

Private Const MOD_NAME As String = "mod_Balance_Drill"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Show_Group_Differences()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Show_Group_Differences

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

Private Sub Run_Show_Group_Differences()
    Dim o As Worksheet, n As Long
    If HasSh(SHEET_DRILL) Then
        Set o = Sh(SHEET_DRILL)
        o.Cells.Clear
    Else
        Set o = NewSh(SHEET_DRILL)
    End If
    Head o, "Level,Group,Account,Document,Old,New,Difference"
    n = Fill(o, 1, 1, "", "")
    o.Range("E:G").NumberFormat = "#,##0.00"
    o.Columns.AutoFit
    Application.Goto o.Range("A2")
    Say n & " group(s) have a difference."
End Sub

Public Sub Drill_Down()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Drill_Down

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

Private Sub Run_Drill_Down()
    Dim o As Worksheet, r As Long, lv As Long, n As Long
    Set o = Sh(SHEET_DRILL)
    r = SelRows(o)(1)
    lv = Num(o.Cells(r, 1).Value)
    If lv < 1 Then Fail "Select a line of the list."
    If Num(o.Cells(r + 1, 1).Value) > lv Then
        Do While Num(o.Cells(r + 1, 1).Value) > lv
            o.Rows(r + 1).Delete
        Loop
        Exit Sub
    End If
    If lv = 3 Then Fail "This is already the document level."
    n = Fill(o, r, lv + 1, Txt(o.Cells(r, 2).Value), Txt(o.Cells(r, 3).Value))
    Application.Goto o.Cells(r, 1)
End Sub

Private Function Fill(ByVal o As Worksheet, ByVal r As Long, ByVal lv As Long, ByVal grp As String, ByVal acc As String) As Long
    ' Inserts lines of the next level under row r
    Dim x As Object, i As Long, ws As Worksheet, k As String, a As String, b As String, z As Variant, v As Variant
    Set x = Dict()
    For i = 0 To 1
        Set ws = Sh(IIf(i = 0, SHEET_OLD, SHEET_NEW))
        z = 0
        For z = 2 To LastRow(ws)
            a = Txt(ws.Cells(z, Col(ws, "Group")).Value)
            b = Txt(ws.Cells(z, Col(ws, "Account")).Value)
            If lv = 1 Or (StrComp(a, grp, vbTextCompare) = 0 And (lv = 2 Or StrComp(b, acc, vbTextCompare) = 0)) Then
                k = a & vbTab & IIf(lv > 1, b, "") & vbTab
                If lv > 2 Then k = k & Txt(ws.Cells(z, Col(ws, "Document")).Value)
                If Not x.Exists(k) Then x(k) = Array(0#, 0#)
                v = x(k)
                v(i) = v(i) + Num(ws.Cells(z, Col(ws, "Amount")).Value)
                x(k) = v
            End If
        Next z
    Next i
    For Each z In x.Keys
        If Abs(x(z)(0) - x(z)(1)) > 0.004 Then
            Fill = Fill + 1
            If lv > 1 Then o.Rows(r + Fill).Insert
            PutRow o, r + Fill, lv, Split(z, vbTab)(0), Split(z, vbTab)(1), Split(z, vbTab)(2), Round(x(z)(0), 2), Round(x(z)(1), 2), Round(x(z)(1) - x(z)(0), 2)
            With o.Cells(r + Fill, 1).Resize(1, 7)
                .Font.Bold = (lv = 1)
                .Font.Color = vbBlack
                .Interior.Color = Choose(lv, 15921906, 16777215, 13431551)
            End With
            o.Cells(r + Fill, 2).IndentLevel = lv - 1
        End If
    Next z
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

Private Function SelRows(ByVal ws As Worksheet) As Collection
    ' Visible data rows covered by the selection on this sheet
    Dim a As Range, r As Long, n As Long, seen As Object
    Set SelRows = New Collection
    If TypeName(Selection) <> "Range" Then Fail "Select one or more rows on sheet """ & ws.Name & """ first."
    If Not Selection.Worksheet Is ws Then Fail "Go to sheet """ & ws.Name & """ and select the rows first."
    Set seen = Dict()
    n = LastRow(ws)
    For Each a In Selection.Areas
        For r = a.Row To WorksheetFunction.Min(a.Row + a.Rows.Count - 1, n)
            If r > 1 And Not seen.Exists(r) Then
                If Not ws.Rows(r).Hidden Then SelRows.Add r
                seen(r) = 1
            End If
        Next r
    Next a
    If SelRows.Count = 0 Then Fail "No data row is selected on sheet """ & ws.Name & """."
End Function
