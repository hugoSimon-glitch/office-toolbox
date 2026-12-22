Attribute VB_Name = "mod_Evidence_Thumbnails"
' @Title: 截圖證據自動建立縮圖目錄
' @Covers: n300_vba_033
' @Summary: 由證據資料夾讀取圖片，建立縮圖、檔名同開啟原檔連結。
' @Category: files
' @App: Excel
' @Macro: Make_Thumbnail_Index
' @Tags: UAT, 執行與證據
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Choose the evidence folder. A new sheet shows a small picture of each
' image (sub-folders included) with its name, folder, size, date and a
' link that opens the original.
' Pictures are linked copies saved in the workbook, so keep MAX_PICS
' sensible for large folders.
'==============================================================

' ---- Settings ----
Private Const THUMB_HEIGHT As Long = 70
Private Const MAX_PICS As Long = 300

Private Const MOD_NAME As String = "mod_Evidence_Thumbnails"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Make_Thumbnail_Index()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Make_Thumbnail_Index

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

Private Sub Run_Make_Thumbnail_Index()
    Dim root As String, ws As Worksheet, r As Long, list As Collection, f As Variant, p As Shape, fso As Object, over As Long
    root = PickFolder("Choose the evidence folder")
    Set fso = CreateObject("Scripting.FileSystemObject")
    Set list = New Collection
    Walk fso.GetFolder(root), list
    If list.Count = 0 Then Fail "No picture was found in this folder."
    Set ws = NewSh("Evidence Index")
    Head ws, "Picture,File,Folder,KB,Modified"
    ws.Columns(1).ColumnWidth = 24
    r = 1
    For Each f In list
        If r > MAX_PICS Then
            over = over + 1
        Else
            r = r + 1
            ws.Rows(r).RowHeight = THUMB_HEIGHT + 6
            Set p = Nothing
            On Error Resume Next
            Set p = ws.Shapes.AddPicture(f, msoFalse, msoTrue, ws.Cells(r, 1).Left + 3, ws.Cells(r, 1).Top + 3, -1, -1)
            On Error GoTo 0
            If p Is Nothing Then
                ws.Cells(r, 1).Value = "(cannot be shown)"
            Else
                p.LockAspectRatio = msoTrue
                p.Height = THUMB_HEIGHT
                If p.Width > 125 Then p.Width = 125
                p.Placement = xlMove
            End If
            ws.Hyperlinks.Add ws.Cells(r, 2), f, , , fso.GetFileName(f)
            ws.Cells(r, 3).Value = "'" & Mid$(fso.GetParentFolderName(f), Len(root))
            ws.Cells(r, 4).Value = Round(fso.GetFile(f).Size / 1024, 1)
            ws.Cells(r, 5).Value = fso.GetFile(f).DateLastModified
        End If
    Next f
    ws.Columns(5).NumberFormat = "yyyy-mm-dd hh:mm"
    ws.Range("B:E").EntireColumn.AutoFit
    ws.Range("A:E").VerticalAlignment = xlCenter
    Say r - 1 & " picture(s) listed." & IIf(over > 0, " " & over & " more were left out (MAX_PICS).", "")
End Sub

Private Sub Walk(ByVal fd As Object, ByVal list As Collection)
    Dim f As Variant, d As Variant
    For Each f In fd.Files
        If InStr("|png|jpg|jpeg|gif|bmp|", "|" & LCase$(Mid$(f.Name, InStrRev(f.Name, ".") + 1)) & "|") > 0 Then list.Add f.Path
    Next f
    For Each d In fd.SubFolders
        Walk d, list
    Next d
End Sub

' ---- Shared helpers ----

Private Sub Fail(ByVal msg As String)
    Err.Raise USER_STOP, MOD_NAME, msg
End Sub

Private Sub Say(ByVal msg As String)
    MsgBox msg, vbInformation, MOD_NAME
End Sub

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

Private Function PickFolder(ByVal title As String) As String
    With Application.FileDialog(4)
        .title = title
        If .Show <> -1 Then Fail ""
        PickFolder = .SelectedItems(1)
    End With
    If Right$(PickFolder, 1) <> "\" Then PickFolder = PickFolder & "\"
End Function
