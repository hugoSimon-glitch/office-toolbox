Attribute VB_Name = "mod_Project_File_Index"
' @Title: 項目文件索引及最新版本連結
' @Covers: n300_vba_120
' @Summary: 掃描指定資料夾，按文件編號顯示最新版本、日期同超連結，保留舊版本清單。
' @Category: files
' @App: Excel
' @Macro: Index_Project_Files
' @Tags: UAT, 匯報與簽收
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Choose a folder: files are grouped by document name without version
' (v1.2 or a date like 20260131 at the end). The newest version of each
' is listed with a link; older ones go to a second sheet. Files are only
' listed, never moved or deleted.
'==============================================================

' ---- Settings ----
Private Const MAX_FILES As Long = 5000

Private Const MOD_NAME As String = "mod_Project_File_Index"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Index_Project_Files()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Index_Project_Files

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

Private Sub Run_Index_Project_Files()
    Dim fso As Object, fd As String, a As Collection, f As Variant, o As Worksheet, q As Worksheet, best As Object, k As String, v As String, n As Long, m As Long, x As Variant, cut_ As Boolean
    fd = PickFolder("Choose the project folder")
    Set fso = CreateObject("Scripting.FileSystemObject")
    Set a = New Collection
    Walk fso.GetFolder(fd), a
    If a.Count = 0 Then Fail "There are no files."
    cut_ = a.Count >= MAX_FILES
    Set best = Dict()
    For Each f In a
        Parts f.Name, k, v
        k = k & "|" & LCase$(fso.GetExtensionName(f.Name))
        If Not best.Exists(k) Then
            Set best(k) = f
        Else
            If Rank(f) > Rank(best(k)) Then Set best(k) = f
        End If
    Next f
    Set q = NewSh("Older Versions")
    Head q, "Document,Version,Modified,File,Folder"
    Set o = NewSh("Document Index")
    Head o, "Document,Version,Modified,File,Folder"
    n = 1
    m = 1
    For Each f In a
        Parts f.Name, k, v
        x = k & "|" & LCase$(fso.GetExtensionName(f.Name))
        If best(x).Path = f.Path Then
            n = n + 1
            Line_ o, n, k, v, f
        Else
            m = m + 1
            Line_ q, m, k, v, f
        End If
    Next f
    If n > 2 Then o.Range("A1").Resize(n, 5).Sort o.Range("A1"), xlAscending, Header:=xlYes
    If m > 2 Then q.Range("A1").Resize(m, 5).Sort q.Range("A1"), xlAscending, Header:=xlYes
    Look o
    Look q
    Application.Goto o.Range("A1")
    Say n - 1 & " document(s), " & m - 1 & " older version(s)." & IIf(cut_, " The limit of " & MAX_FILES & " files was reached.", "")
End Sub

Private Sub Walk(ByVal fd As Object, ByVal a As Collection)
    Dim x As Variant
    On Error Resume Next ' folders without permission are skipped
    For Each x In fd.Files
        If a.Count < MAX_FILES And Left$(x.Name, 2) <> "~$" Then a.Add x
    Next x
    For Each x In fd.SubFolders
        If a.Count < MAX_FILES Then Walk x, a
    Next x
End Sub

Private Sub Line_(ByVal ws As Worksheet, ByVal r As Long, ByVal k As String, ByVal v As String, ByVal f As Object)
    ws.Cells(r, 1).Resize(1, 2).NumberFormat = "@"
    PutRow ws, r, k, v, f.DateLastModified, f.Name, f.ParentFolder.Path
    ws.Cells(r, 3).NumberFormat = "yyyy-mm-dd hh:mm"
    ws.Hyperlinks.Add ws.Cells(r, 4), f.Path, , , f.Name
End Sub

Private Sub Parts(ByVal nm As String, ByRef k As String, ByRef v As String)
    ' Splits "Plan v1.2.docx" into "Plan" and "1.2"
    Dim i As Long, s As String, j As Long
    s = nm
    If InStrRev(s, ".") > 1 Then s = Left$(s, InStrRev(s, ".") - 1)
    k = s
    v = ""
    For i = Len(s) - 1 To 2 Step -1
        If LCase$(Mid$(s, i, 1)) = "v" And Mid$(s, i + 1, 1) Like "#" And InStr(" _-.(", Mid$(s, i - 1, 1)) > 0 Then
            j = i + 1
            Do While Mid$(s, j, 1) Like "[0-9.]" And j <= Len(s)
                j = j + 1
            Loop
            v = Mid$(s, i + 1, j - i - 1)
            If Right$(v, 1) = "." Then v = Left$(v, Len(v) - 1)
            k = Left$(s, i - 1)
            Exit For
        End If
    Next i
    If Len(v) = 0 And Right$(s, 8) Like "20######" And Len(s) > 9 Then
        v = Right$(s, 8)
        k = Left$(s, Len(s) - 8)
    End If
    Do While Len(k) > 1 And InStr(" _-.(", Right$(k, 1)) > 0
        k = Left$(k, Len(k) - 1)
    Loop
End Sub

Private Function Rank(ByVal f As Object) As String
    ' Text that sorts by version, then by modified time
    Dim k As String, v As String, p As Variant, i As Long
    Parts f.Name, k, v
    p = Split(v & "...", ".")
    For i = 0 To 3
        Rank = Rank & Right$("00000000" & p(i), 8)
    Next i
    Rank = Rank & Format$(f.DateLastModified, "yyyymmddhhnnss")
End Function

' ---- Shared helpers ----

Private Sub Fail(ByVal msg As String)
    Err.Raise USER_STOP, MOD_NAME, msg
End Sub

Private Sub Say(ByVal msg As String)
    MsgBox msg, vbInformation, MOD_NAME
End Sub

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

Private Function PickFolder(ByVal title As String) As String
    With Application.FileDialog(4)
        .title = title
        If .Show <> -1 Then Fail ""
        PickFolder = .SelectedItems(1)
    End With
    If Right$(PickFolder, 1) <> "\" Then PickFolder = PickFolder & "\"
End Function
