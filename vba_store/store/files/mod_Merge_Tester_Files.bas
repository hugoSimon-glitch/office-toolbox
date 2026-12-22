Attribute VB_Name = "mod_Merge_Tester_Files"
' @Title: 離線結果檔合併與衝突提示
' @Covers: n300_vba_043
' @Summary: 合併多位測試員活頁簿，同一個案有兩個結果時並排顯示，由負責人選擇。
' @Category: files
' @App: Excel
' @Macro: Merge_Tester_Files / Apply_Conflict_Choices
' @Tags: UAT, 執行與證據
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Choose a folder of testers' workbooks. Results are read from their
' Cases sheets (opened read-only). A case with one result is written to
' your Cases sheet; if files or your sheet disagree, nothing is written
' and the Conflicts sheet shows the choices side by side.
' Fill in Use File there and run Apply_Conflict_Choices.
'==============================================================

' ---- Settings ----
Private Const SHEET_CASES As String = "Cases"
Private Const COPY_COLS As String = "Status,Tester,Executed On,Actual Result,Evidence,Defect ID"

Private Const MOD_NAME As String = "mod_Merge_Tester_Files"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Merge_Tester_Files()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Merge_Tester_Files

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

Private Sub Run_Merge_Tester_Files()
    Dim ws As Worksheet, src As Workbook, sw As Worksheet, me_ As Workbook, fd As String, f As String, r As Long, k As Long, id As String, rowOf As Object, got As Object, st As String, n As Long, files_ As Long, bad As String, x As Variant, cf As Worksheet, y As Variant, same_ As Boolean, i As Long
    Set me_ = ActiveWorkbook
    Set ws = Sh(SHEET_CASES)
    fd = PickFolder("Choose the folder with the testers' workbooks")
    Set rowOf = Dict()
    Set got = Dict()
    For r = 2 To LastRow(ws)
        id = Txt(ws.Cells(r, Col(ws, "Case ID")).Value)
        If Len(id) > 0 Then rowOf(id) = r
        If Len(id) > 0 And Verdict(ws.Cells(r, Col(ws, "Status")).Value) <> "Not Run" Then got(id) = "(this workbook)|" & Verdict(ws.Cells(r, Col(ws, "Status")).Value) & "|" & Pack(ws, r)
    Next r
    f = Dir$(fd & "*.xls*")
    Do While Len(f) > 0
        If StrComp(f, me_.Name, vbTextCompare) <> 0 And Left$(f, 2) <> "~$" Then
            Set src = Nothing
            Set sw = Nothing
            On Error Resume Next
            Set src = Workbooks.Open(fd & f, 0, True)
            Set sw = src.Worksheets(SHEET_CASES)
            On Error GoTo 0
            If sw Is Nothing Then
                bad = bad & vbCrLf & "  " & f
            Else
                files_ = files_ + 1
                For r = 2 To LastRow(sw)
                    id = Txt(sw.Cells(r, Col(sw, "Case ID")).Value)
                    st = Verdict(sw.Cells(r, Col(sw, "Status")).Value)
                    If Len(id) > 0 And st <> "Not Run" Then got(id) = got(id) & IIf(got.Exists(id) And Len(got(id)) > 0, vbNullChar, "") & f & "|" & st & "|" & Pack(sw, r)
                Next r
            End If
            If Not src Is Nothing Then src.Close False
        End If
        f = Dir$()
    Loop
    If files_ = 0 Then Fail "No workbook with a " & SHEET_CASES & " sheet was found." & bad
    For Each x In got.Keys
        y = Split(got(x), vbNullChar)
        same_ = True
        For i = 1 To UBound(y)
            If Split(y(i), "|")(1) <> Split(y(0), "|")(1) Then same_ = False
        Next i
        If same_ And rowOf.Exists(x) Then
            If Split(y(0), "|")(0) <> "(this workbook)" Then
                Unpack ws, rowOf(x), CStr(y(0))
                n = n + 1
            End If
        Else
            If cf Is Nothing Then
                Set cf = NewSh("Conflicts")
                Head cf, "Case ID,File,Status,Tester,Executed On,Actual Result,Evidence,Defect ID,Use File"
                k = 1
            End If
            For i = 0 To UBound(y)
                k = k + 1
                cf.Cells(k, 1).Value = x
                cf.Cells(k, 2).Value = Split(y(i), "|")(0)
                For r = 0 To 5
                    cf.Cells(k, r + 3).Value = UnEsc(Split(y(i), "|")(r + 2))
                Next r
                If Not rowOf.Exists(x) Then cf.Cells(k, 9).Value = "(case is not on your sheet)"
            Next i
        End If
    Next x
    If Not cf Is Nothing Then Look cf
    Say files_ & " file(s) read, " & n & " result(s) copied, " & IIf(k > 0, k - 1, 0) & " line(s) on Conflicts." & IIf(Len(bad) > 0, vbCrLf & "Could not use:" & bad, "")
End Sub

Public Sub Apply_Conflict_Choices()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Apply_Conflict_Choices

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

Private Sub Run_Apply_Conflict_Choices()
    Dim cf As Worksheet, ws As Worksheet, r As Long, k As Long, n As Long, i As Long, h As Variant
    Set cf = ActiveSheet
    Set ws = Sh(SHEET_CASES)
    If Col(cf, "Use File", False) = 0 Then Fail "Go to the Conflicts sheet first and type x in Use File on the row to keep."
    For r = 2 To LastRow(cf)
        If LCase$(Txt(cf.Cells(r, Col(cf, "Use File")).Value)) = "x" Then
            For k = 2 To LastRow(ws)
                If StrComp(Txt(ws.Cells(k, Col(ws, "Case ID")).Value), Txt(cf.Cells(r, 1).Value), vbTextCompare) = 0 Then
                    For Each h In Split(COPY_COLS, ",")
                        ws.Cells(k, AddCol(ws, h)).Value = cf.Cells(r, Col(cf, h)).Value
                    Next h
                    cf.Cells(r, Col(cf, "Use File")).Value = "applied"
                    n = n + 1
                End If
            Next k
        End If
    Next r
    Say n & " choice(s) applied."
End Sub

Private Function Pack(ByVal ws As Worksheet, ByVal r As Long) As String
    Dim h As Variant, v As Variant
    For Each h In Split(COPY_COLS, ",")
        v = Cel(ws, r, Col(ws, h, False))
        If VarType(v) = vbDate Then v = Format$(v, "yyyy-mm-dd hh:nn")
        Pack = Pack & IIf(Len(Pack) > 0, "|", "") & Replace(Txt(v), "|", vbVerticalTab)
    Next h
End Function

Private Function UnEsc(ByVal s As String) As String
    UnEsc = Replace(s, vbVerticalTab, "|")
End Function

Private Sub Unpack(ByVal ws As Worksheet, ByVal r As Long, ByVal s As String)
    Dim h As Variant, i As Long
    i = 2
    For Each h In Split(COPY_COLS, ",")
        If Len(Split(s, "|")(i)) > 0 Then ws.Cells(r, AddCol(ws, h)).Value = UnEsc(Split(s, "|")(i))
        i = i + 1
    Next h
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

Private Function PickFolder(ByVal title As String) As String
    With Application.FileDialog(4)
        .title = title
        If .Show <> -1 Then Fail ""
        PickFolder = .SelectedItems(1)
    End With
    If Right$(PickFolder, 1) <> "\" Then PickFolder = PickFolder & "\"
End Function
