Attribute VB_Name = "mod_Duplicate_Merge_Table"
' @Title: 主檔重複後合併決定表
' @Covers: n300_vba_071
' @Summary: 列出疑似重複主檔，俾用戶選保留編號，並產生舊碼轉新碼清單。
' @Category: cleaning
' @App: Excel
' @Macro: Find_Duplicate_Masters / Make_Merge_List
' @Tags: UAT, 數據遷移與對數
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Go to the master sheet and run Find_Duplicate_Masters. Records with
' the same tax / BR number or the same name (ignoring case, spaces,
' punctuation and words like Ltd) are listed in groups. Type x in Keep
' for the one to keep in each group, then run Make_Merge_List to get
' old code to kept code. The master sheet is not changed.
'==============================================================

' ---- Settings ----
Private Const COL_CODE As String = "Code"
Private Const COL_NAME As String = "Name"
Private Const COL_TAX As String = "Tax No"
Private Const DROP_WORDS As String = "limited,ltd,company,co,inc,corp,corporation,the"

Private Const MOD_NAME As String = "mod_Duplicate_Merge_Table"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Find_Duplicate_Masters()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Find_Duplicate_Masters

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

Private Sub Run_Find_Duplicate_Masters()
    Dim ws As Worksheet, o As Worksheet, r As Long, par As Object, by As Object, n As Long, k As Long, s As String, g_ As Object, x As Variant, cT As Long, gp As Long, list As Variant, i As Long, root As Long
    Set ws = ActiveSheet
    n = LastRow(ws)
    cT = Col(ws, COL_TAX, False)
    Set par = Dict()
    Set by = Dict()
    For r = 2 To n
        par(r) = r
        s = "N:" & Norm(Txt(ws.Cells(r, Col(ws, COL_NAME)).Value))
        If Len(s) > 3 Then
            If by.Exists(s) Then Join_ par, by(s), r Else by(s) = r
        End If
        s = "T:" & UCase$(Replace(Replace(Txt(Cel(ws, r, cT)), "-", ""), " ", ""))
        If Len(s) > 4 Then
            If by.Exists(s) Then Join_ par, by(s), r Else by(s) = r
        End If
    Next r
    Set g_ = Dict()
    For r = 2 To n
        root = Top_(par, r)
        g_(root) = g_(root) & IIf(Len(g_(root)) > 0, ",", "") & r
    Next r
    Set o = NewSh("Merge Decisions")
    Head o, "Group,Code,Name,Tax No,Keep,Source Row"
    k = 1
    For Each x In g_.Keys
        list = Split(g_(x), ",")
        If UBound(list) > 0 Then
            gp = gp + 1
            For i = 0 To UBound(list)
                k = k + 1
                PutRow o, k, gp, ws.Cells(CLng(list(i)), Col(ws, COL_CODE)).Value, ws.Cells(CLng(list(i)), Col(ws, COL_NAME)).Value, Cel(ws, CLng(list(i)), cT), Empty, CLng(list(i))
                If gp Mod 2 = 1 Then o.Cells(k, 1).Resize(1, 6).Interior.Color = 15921906
            Next i
        End If
    Next x
    Look o
    Say gp & " possible duplicate group(s). Similar is not always the same: please check before choosing Keep."
End Sub

Public Sub Make_Merge_List()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Make_Merge_List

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

Private Sub Run_Make_Merge_List()
    Dim ws As Worksheet, o As Worksheet, keep_ As Object, cnt As Object, r As Long, k As Long, g_ As String, skip As Long, x As Variant
    Set ws = ActiveSheet
    If Col(ws, "Keep", False) = 0 Then Fail "Go to the Merge Decisions sheet first."
    Set keep_ = Dict()
    Set cnt = Dict()
    For r = 2 To LastRow(ws)
        g_ = Txt(ws.Cells(r, 1).Value)
        If Not cnt.Exists(g_) Then cnt(g_) = 0
        If Len(Txt(ws.Cells(r, Col(ws, "Keep")).Value)) > 0 Then
            cnt(g_) = cnt(g_) + 1
            keep_(g_) = ws.Cells(r, 2).Value
        End If
    Next r
    Set o = NewSh("Code Changes")
    Head o, "Old,New,Name"
    k = 1
    For r = 2 To LastRow(ws)
        g_ = Txt(ws.Cells(r, 1).Value)
        If cnt(g_) = 1 And Len(Txt(ws.Cells(r, Col(ws, "Keep")).Value)) = 0 Then
            k = k + 1
            PutRow o, k, ws.Cells(r, 2).Value, keep_(g_), ws.Cells(r, 3).Value
        End If
    Next r
    For Each x In cnt.Keys
        If cnt(x) <> 1 Then skip = skip + 1
    Next x
    o.Columns.AutoFit
    Say k - 1 & " code(s) to change. " & skip & " group(s) left out because Keep is not marked exactly once."
End Sub

Private Function Norm(ByVal s As String) As String
    Dim i As Long, ch As String, w_ As Variant
    s = LCase$(s)
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If ch Like "[a-z0-9]" Or (AscW(ch) And &HFFFF&) > 255 Then Norm = Norm & ch Else Norm = Norm & " "
    Next i
    Norm = " " & Norm & " "
    For Each w_ In Split(DROP_WORDS, ",")
        Norm = Replace(Norm, " " & w_ & " ", "  ")
    Next w_
    Norm = Replace(Norm, " ", "")
End Function

Private Function Top_(ByVal par As Object, ByVal r As Long) As Long
    Do While par(r) <> r
        r = par(r)
    Loop
    Top_ = r
End Function

Private Sub Join_(ByVal par As Object, ByVal a As Long, ByVal b As Long)
    par(Top_(par, b)) = Top_(par, a)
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
