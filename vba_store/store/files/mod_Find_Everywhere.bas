Attribute VB_Name = "mod_Find_Everywhere"
' @Title: 多欄同時搜尋面板
' @Covers: n300_vba_123
' @Summary: 輸入一個或多個關鍵字，列出全活頁簿同一列齊晒所有關鍵字嘅結果，撳連結跳去原位置（用工作表做面板，唔係即打即搜表單）。
' @Category: files
' @App: Excel
' @Macro: Find_Everywhere
' @Tags: Excel 效率
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Type one or more words. Every row in the workbook that contains ALL
' the words (in any column) is listed on the Find Panel sheet with a
' link to the cell. Use quotes for a phrase: "north branch" paid.
' Hidden sheets are searched too and marked.
'==============================================================

' ---- Settings ----
Private Const SHEET_PANEL As String = "Find Panel"
Private Const MAX_HITS As Long = 1000

Private Const MOD_NAME As String = "mod_Find_Everywhere"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Find_Everywhere()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Find_Everywhere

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

Private Sub Run_Find_Everywhere()
    Dim o As Worksheet, ws As Worksheet, s As String, w_ As Collection, r As Long, c As Long, v As Variant, k As Long, t As String, x As Variant, all_ As Boolean, hit As Long, u As Range, i As Long, f As Long
    Static last As String
    s = Ask("Words to find:", last)
    If Len(s) = 0 Then Fail "Type something to find."
    last = s
    Set w_ = New Collection
    f = 0
    For Each x In Split(s, """")
        If f Mod 2 = 1 Then
            If Len(x) > 0 Then w_.Add LCase$(x)
        Else
            For Each v In Split(x, " ")
                If Len(v) > 0 Then w_.Add LCase$(v)
            Next v
        End If
        f = f + 1
    Next x
    If w_.Count = 0 Then Fail "Type something to find."
    If HasSh(SHEET_PANEL) Then
        Set o = Sh(SHEET_PANEL)
        o.Cells.Clear
    Else
        Set o = NewSh(SHEET_PANEL)
    End If
    o.Range("A1").Value = "Find: " & s
    o.Range("A1").Font.Bold = True
    Head o, "Go To,Sheet,Row", 3
    o.Cells(3, 4).Value = "Row Content"
    k = 3
    For Each ws In ActiveWorkbook.Worksheets
        If Not ws Is o And WorksheetFunction.CountA(ws.Cells) > 0 Then
            Set u = ws.UsedRange
            If u.Cells.Count = 1 Then
                ReDim v(1 To 1, 1 To 1)
                v(1, 1) = u.Value
            Else
                v = u.Value
            End If
            For r = 1 To UBound(v, 1)
                t = ""
                hit = 0
                For c = 1 To UBound(v, 2)
                    If Not IsError(v(r, c)) Then
                        If Len(v(r, c)) > 0 Then
                            t = t & IIf(Len(t) > 0, " | ", "") & v(r, c)
                            If hit = 0 And InStr(1, v(r, c), w_(1), vbTextCompare) > 0 Then hit = c
                        End If
                    End If
                Next c
                all_ = hit > 0
                For Each x In w_
                    If InStr(1, t, x, vbTextCompare) = 0 Then all_ = False
                Next x
                If all_ Then
                    i = i + 1
                    If i <= MAX_HITS Then
                        k = k + 1
                        o.Cells(k, 4).NumberFormat = "@"
                        PutRow o, k, "", ws.Name & IIf(ws.Visible = xlSheetVisible, "", " (hidden)"), u.Row + r - 1, Left$(Replace(t, vbLf, " "), 500)
                        o.Hyperlinks.Add o.Cells(k, 1), "", "'" & Replace(ws.Name, "'", "''") & "'!" & u.Cells(r, hit).Address(0, 0), , u.Cells(r, hit).Address(0, 0)
                    End If
                End If
            Next r
        End If
    Next ws
    o.Columns(2).ColumnWidth = 24
    o.Columns(4).ColumnWidth = 100
    Application.Goto o.Range("A4")
    Say i & " row(s) found." & IIf(i > MAX_HITS, " Only the first " & MAX_HITS & " are listed.", "")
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
