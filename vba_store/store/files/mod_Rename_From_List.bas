Attribute VB_Name = "mod_Rename_From_List"
' @Title: 檔案命名規則預覽及批量改名
' @Covers: n300_vba_134
' @Summary: 由清單產生新檔名，先檢查非法字元、重複同檔案存在，再逐個改名並保留紀錄。
' @Category: files
' @App: Excel
' @Macro: List_Files_To_Rename / Check_New_Names / Rename_Listed_Files / Undo_Renames
' @Tags: Excel 效率
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' 1. List_Files_To_Rename lists a folder. 2. Fill in New Name.
' 3. Check_New_Names looks for illegal characters, duplicates and files
' that already exist. 4. Rename_Listed_Files asks first, renames only
' lines marked OK and records the time. Undo_Renames changes them back.
'==============================================================

' ---- Settings ----
Private Const SHEET_LIST As String = "File Names"

Private Const MOD_NAME As String = "mod_Rename_From_List"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub List_Files_To_Rename()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_List_Files_To_Rename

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

Private Sub Run_List_Files_To_Rename()
    Dim fd As String, f As String, o As Worksheet, k As Long
    fd = PickFolder("Choose the folder")
    Set o = NewSh(SHEET_LIST)
    Head o, "Folder,Current Name,New Name,Check,Renamed On"
    k = 1
    f = Dir$(fd & "*.*")
    Do While Len(f) > 0
        k = k + 1
        o.Cells(k, 1).Resize(1, 3).NumberFormat = "@"
        PutRow o, k, fd, f
        f = Dir$()
    Loop
    o.Columns(3).Interior.Color = 13431551
    Look o
    o.Columns(3).ColumnWidth = 45
    Say k - 1 & " file(s) listed. Fill in New Name, then run Check_New_Names."
End Sub

Public Sub Check_New_Names()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Check_New_Names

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

Private Sub Run_Check_New_Names()
    Dim n As Long, b As Long
    Check ActiveSheet, n, b
    Say n & " name(s) are OK, " & b & " have a problem."
End Sub

Public Sub Rename_Listed_Files()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Rename_Listed_Files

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

Private Sub Run_Rename_Listed_Files()
    Dim o As Worksheet, r As Long, n As Long, b As Long, d As Long, f As Long
    Set o = ActiveSheet
    Check o, n, b
    If n = 0 Then Fail "No line is OK to rename."
    If Not Yes("Rename " & n & " file(s)?" & IIf(b > 0, " " & b & " line(s) with a problem are left alone.", "")) Then Exit Sub
    For r = 2 To LastRow(o)
        If Left$(Txt(o.Cells(r, 4).Value), 2) = "OK" Then
            On Error Resume Next
            Name o.Cells(r, 1).Value & o.Cells(r, 2).Value As o.Cells(r, 1).Value & Txt(o.Cells(r, 3).Value)
            If Err.Number = 0 Then
                o.Cells(r, 4).Value = "Renamed"
                o.Cells(r, 5).Value = Now
                d = d + 1
            Else
                o.Cells(r, 4).Value = "Failed: " & Err.Description
                f = f + 1
            End If
            On Error GoTo 0
        End If
    Next r
    o.Columns(5).NumberFormat = "yyyy-mm-dd hh:mm"
    Say d & " file(s) renamed, " & f & " failed. Keep this sheet if you may want to undo."
End Sub

Public Sub Undo_Renames()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Undo_Renames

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

Private Sub Run_Undo_Renames()
    Dim o As Worksheet, r As Long, d As Long, f As Long
    Set o = ActiveSheet
    If Txt(o.Cells(1, 3).Value) <> "New Name" Then Fail "Go to the File Names sheet first."
    If Not Yes("Change the renamed files back to their old names?") Then Exit Sub
    For r = LastRow(o) To 2 Step -1
        If Txt(o.Cells(r, 4).Value) = "Renamed" Then
            On Error Resume Next
            Name o.Cells(r, 1).Value & Txt(o.Cells(r, 3).Value) As o.Cells(r, 1).Value & o.Cells(r, 2).Value
            If Err.Number = 0 Then d = d + 1 Else f = f + 1
            If Err.Number = 0 Then o.Cells(r, 4).Value = "Changed back"
            On Error GoTo 0
        End If
    Next r
    Say d & " file(s) changed back, " & f & " failed."
End Sub

Private Sub Check(ByVal o As Worksheet, ByRef n As Long, ByRef b As Long)
    Dim r As Long, s As String, w_ As String, seen As Object, fso As Object, i As Long, p As String, e1 As String, e2 As String
    If Txt(o.Cells(1, 3).Value) <> "New Name" Then Fail "Go to the File Names sheet first."
    Set fso = CreateObject("Scripting.FileSystemObject")
    Set seen = Dict()
    n = 0
    b = 0
    For r = 2 To LastRow(o)
        s = Txt(o.Cells(r, 3).Value)
        p = Txt(o.Cells(r, 1).Value)
        w_ = Txt(o.Cells(r, 4).Value)
        If w_ <> "Renamed" And Len(p) > 0 Then
            w_ = ""
            If Len(s) > 0 And s <> CStr(o.Cells(r, 2).Value) Then
                For i = 1 To Len(s)
                    If InStr("\/:*?""<>|", Mid$(s, i, 1)) > 0 Then w_ = "Illegal character " & Mid$(s, i, 1)
                Next i
                e1 = LCase$(fso.GetExtensionName(o.Cells(r, 2).Value))
                e2 = LCase$(fso.GetExtensionName(s))
                If Len(w_) > 0 Then
                ElseIf Right$(s, 1) = "." Then
                    w_ = "Name ends with a dot"
                ElseIf InStr(",con,prn,aux,nul,com1,com2,com3,com4,lpt1,lpt2,lpt3,", "," & LCase$(fso.GetBaseName(s)) & ",") > 0 Then
                    w_ = "Windows does not allow this name"
                ElseIf seen.Exists(p & s) Then
                    w_ = "Same new name as row " & seen(p & s)
                ElseIf Not fso.FileExists(p & o.Cells(r, 2).Value) Then
                    w_ = "File not found"
                ElseIf fso.FileExists(p & s) And StrComp(s, o.Cells(r, 2).Value, vbTextCompare) <> 0 Then
                    w_ = "A file with this name already exists"
                Else
                    w_ = IIf(e1 = e2, "OK", "OK (file type changes!)")
                End If
                seen(p & s) = r
                If Left$(w_, 2) = "OK" Then n = n + 1 Else b = b + 1
            End If
            o.Cells(r, 4).Value = w_
            o.Cells(r, 4).Interior.Color = IIf(w_ = "OK", 13561798, IIf(Left$(w_, 2) = "OK", 10284031, IIf(Len(w_) = 0, 16777215, 13551615)))
        End If
    Next r
End Sub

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

Private Function PickFolder(ByVal title As String) As String
    With Application.FileDialog(4)
        .title = title
        If .Show <> -1 Then Fail ""
        PickFolder = .SelectedItems(1)
    End With
    If Right$(PickFolder, 1) <> "\" Then PickFolder = PickFolder & "\"
End Function
