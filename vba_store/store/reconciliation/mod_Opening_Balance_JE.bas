Attribute VB_Name = "mod_Opening_Balance_JE"
' @Title: 期初餘額差異分錄草稿
' @Covers: n300_vba_068
' @Summary: 由期初差異產生待覆核分錄草稿，檢查借貸相等，只輸出工作表而唔會過帳。
' @Category: reconciliation
' @App: Excel
' @Macro: Draft_Opening_JE
' @Tags: UAT, 數據遷移與對數
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Reads Opening Differences (Account, Old Balance, New Balance; debit is
' positive) and drafts the entry that brings the new system to the old
' balances. If the draft does not balance, the gap is shown in red and
' no plug is added. This only makes a sheet; nothing is posted.
'==============================================================

' ---- Settings ----
Private Const SHEET_DIFF As String = "Opening Differences"

Private Const MOD_NAME As String = "mod_Opening_Balance_JE"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Draft_Opening_JE()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Draft_Opening_JE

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

Private Sub Run_Draft_Opening_JE()
    Dim ws As Worksheet, o As Worksheet, r As Long, k As Long, d As Variant, dr As Variant, cr As Variant, g_ As Variant
    Set ws = Sh(SHEET_DIFF)
    Set o = NewSh("Opening JE Draft")
    Head o, "Line,Account,Name,Debit,Credit,Description"
    dr = CDec(0)
    cr = CDec(0)
    k = 1
    For r = 2 To LastRow(ws)
        If Len(Txt(ws.Cells(r, Col(ws, "Account")).Value)) > 0 Then
            d = Round(CDec(Num(ws.Cells(r, Col(ws, "Old Balance")).Value)) - CDec(Num(ws.Cells(r, Col(ws, "New Balance")).Value)), 2)
            If d <> 0 Then
                k = k + 1
                PutRow o, k, k - 1, ws.Cells(r, Col(ws, "Account")).Value, Cel(ws, r, Col(ws, "Name", False)), IIf(d > 0, CDbl(d), Empty), IIf(d < 0, CDbl(-d), Empty), "Opening balance correction (DRAFT)"
                If d > 0 Then dr = dr + d Else cr = cr - d
            End If
        End If
    Next r
    If k = 1 Then
        Application.DisplayAlerts = False
        o.Delete
        Fail "Old and new balances are equal. No entry is needed."
    End If
    g_ = dr - cr
    PutRow o, k + 2, "Total", "", "", CDbl(dr), CDbl(cr), IIf(g_ = 0, "Balanced", "NOT BALANCED: " & Format$(g_, "#,##0.00"))
    o.Cells(k + 2, 1).Resize(1, 6).Font.Bold = True
    If g_ <> 0 Then o.Cells(k + 2, 1).Resize(1, 6).Interior.Color = 13551615
    PutRow o, k + 4, "Prepared by:"
    PutRow o, k + 5, "Reviewed by:"
    o.Range("D:E").NumberFormat = "#,##0.00"
    o.Columns.AutoFit
    Say k - 1 & " line(s) drafted. " & IIf(g_ = 0, "Debit equals credit.", "NOT balanced: find the missing account before using it (" & Format$(g_, "#,##0.00") & ").")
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
