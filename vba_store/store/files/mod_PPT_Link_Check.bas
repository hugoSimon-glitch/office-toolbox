Attribute VB_Name = "mod_PPT_Link_Check"
' @Title: PowerPoint 圖表連結更新檢查
' @Covers: n300_vba_150
' @Summary: 列出簡報連結 Excel 圖表嘅來源檔、更新時間同斷連項目，更新前先詢問。
' @Category: files
' @App: Excel + PowerPoint
' @Macro: List_PPT_Links / Update_PPT_Links
' @Tags: 會計與文件
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' List_PPT_Links reads a presentation without changing it and lists each
' linked chart or object: slide, source file, whether the file exists
' and when it was last saved. Update_PPT_Links asks first, refreshes the
' links that still work and saves the result as a new file.
'==============================================================

Private Const MOD_NAME As String = "mod_PPT_Link_Check"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub List_PPT_Links()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_List_PPT_Links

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

Private Sub Run_List_PPT_Links()
    Dim p As String, pp As Object, pr As Object, own As Boolean, o As Worksheet, sl As Object, sp As Object, k As Long, bad As Long, s As String, note As String, e As String
    p = PickFile("Choose the presentation", "*.pptx;*.pptm;*.ppt")
    Set o = NewSh("PPT Links")
    Head o, "Slide,Shape,Kind,Source File,Part,Source Saved On,Presentation Saved On,Result"
    k = 1
    Set pp = PptApp(own)
    On Error GoTo Tidy
    Set pr = pp.Presentations.Open(p, -1, 0, 0)
    For Each sl In pr.Slides
        For Each sp In sl.Shapes
            s = Source(sp)
            If Len(s) > 0 Then
                k = k + 1
                PutRow o, k, sl.SlideIndex, sp.Name, IIf(sp.HasChart, "Chart", IIf(sp.Type = 11, "Picture", "Object")), FileOf(s), Mid$(s, Len(FileOf(s)) + 2)
                o.Cells(k, 7).Value = FileDateTime(p)
                If LCase$(Left$(s, 4)) = "http" Then
                    o.Cells(k, 8).Value = "Online source, not checked"
                ElseIf Exists_(FileOf(s)) Then
                    o.Cells(k, 6).Value = FileDateTime(FileOf(s))
                    o.Cells(k, 8).Value = IIf(FileDateTime(FileOf(s)) > FileDateTime(p), "Source is newer", "OK")
                    If o.Cells(k, 8).Value <> "OK" Then o.Cells(k, 8).Interior.Color = 10284031
                Else
                    o.Cells(k, 8).Value = "SOURCE NOT FOUND"
                    o.Cells(k, 8).Interior.Color = 13551615
                    bad = bad + 1
                End If
            End If
        Next sp
    Next sl
    pr.Close
    If own Then PptQuit pp
    On Error GoTo 0
    o.Range("F:G").NumberFormat = "yyyy-mm-dd hh:mm"
    Look o
    Say k - 1 & " link(s), " & bad & " with a missing source file."
    Exit Sub
Tidy:
    e = Err.Description
    Drop_ pr, pp, own
    Fail "The presentation could not be read: " & e
End Sub

Public Sub Update_PPT_Links()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Update_PPT_Links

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

Private Sub Run_Update_PPT_Links()
    Dim p As String, q As String, pp As Object, pr As Object, own As Boolean, sl As Object, sp As Object, s As String, n As Long, f As Long, m As Long, e As String
    p = PickFile("Choose the presentation", "*.pptx;*.pptm;*.ppt")
    If Not Yes("Refresh the links of" & vbCrLf & p & vbCrLf & "and save the result as a new file? The original stays as it is.") Then Exit Sub
    q = FreePath(Left$(p, InStrRev(p, ".") - 1) & " updated" & Mid$(p, InStrRev(p, ".")))
    Set pp = PptApp(own)
    On Error GoTo Tidy
    Set pr = pp.Presentations.Open(p, -1, 0, 0)
    For Each sl In pr.Slides
        For Each sp In sl.Shapes
            s = Source(sp)
            If Len(s) > 0 Then
                If Exists_(FileOf(s)) Then
                    If Refresh_(sp) Then n = n + 1 Else f = f + 1
                Else
                    m = m + 1
                End If
            End If
        Next sp
    Next sl
    pr.SaveAs q
    pr.Close
    If own Then PptQuit pp
    Say n & " link(s) refreshed, " & f & " failed, " & m & " without a source file. Saved as" & vbCrLf & q
    Exit Sub
Tidy:
    e = Err.Description
    Drop_ pr, pp, own
    Fail "The presentation could not be updated: " & e
End Sub

Private Sub Drop_(ByVal pr As Object, ByVal pp As Object, ByVal own As Boolean)
    On Error Resume Next
    pr.Close
    If own Then PptQuit pp
End Sub

Private Function Refresh_(ByVal sp As Object) As Boolean
    On Error Resume Next
    sp.LinkFormat.Update
    Refresh_ = Err.Number = 0
End Function

Private Function Source(ByVal sp As Object) As String
    ' Empty for shapes that are not linked
    On Error Resume Next
    Source = sp.LinkFormat.SourceFullName
End Function

Private Function FileOf(ByVal s As String) As String
    ' File part of "C:\a\Book.xlsx!Sheet1!R1C1"
    Dim p As Long
    FileOf = s
    p = InStrRev(s, "\")
    If InStr(p + 1, s, "!") > 0 Then FileOf = Left$(s, InStr(p + 1, s, "!") - 1)
End Function

Private Function Exists_(ByVal p As String) As Boolean
    Exists_ = CreateObject("Scripting.FileSystemObject").FileExists(p)
End Function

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

Private Function PickFile(ByVal title As String, ByVal exts As String) As String
    ' exts like "*.xlsx;*.csv"
    With Application.FileDialog(3)
        .title = title
        .AllowMultiSelect = False
        .Filters.Clear
        .Filters.Add "Files", exts
        If .Show <> -1 Then Fail ""
        PickFile = .SelectedItems(1)
    End With
End Function

Private Function FreePath(ByVal p As String) As String
    ' Adds (2), (3)... so an existing file is never overwritten
    Dim k As Long, dot As Long, fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    FreePath = p
    dot = InStrRev(p, ".")
    If dot <= InStrRev(p, "\") Then dot = Len(p) + 1
    k = 1
    Do While fso.FileExists(FreePath) Or fso.FolderExists(FreePath)
        k = k + 1
        FreePath = Left$(p, dot - 1) & " (" & k & ")" & Mid$(p, dot)
    Loop
End Function

Private Function PptApp(ByRef own As Boolean) As Object
    ' own = True when this macro started PowerPoint
    On Error Resume Next
    Set PptApp = GetObject(, "PowerPoint.Application")
    On Error GoTo 0
    own = PptApp Is Nothing
    If own Then Set PptApp = CreateObject("PowerPoint.Application")
End Function

Private Sub PptQuit(ByVal pp As Object)
    ' Closes PowerPoint only when no presentation is open
    If pp.Presentations.Count = 0 Then pp.Quit
End Sub
