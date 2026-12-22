Attribute VB_Name = "mod_Name_Cleaner"
' @Title: 活頁簿命名範圍清理助手
' @Covers: n300_vba_124
' @Summary: 列出失效、隱藏同重複命名範圍，先備份再由用戶選擇刪除。
' @Category: cleaning
' @App: Excel
' @Macro: List_Names / Delete_Marked_Names
' @Tags: Excel 效率
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' List_Names shows every defined name with its problem: broken (#REF!),
' hidden, or pointing to the same place as another. Type x beside the
' ones to remove, then run Delete_Marked_Names: a backup copy is saved
' first. Excel's own names (print areas, filters) are not listed.
'==============================================================

Private Const MOD_NAME As String = "mod_Name_Cleaner"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub List_Names()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_List_Names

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

Private Sub Run_List_Names()
    Dim nm As Object, o As Worksheet, k As Long, s As String, seen As Object, w_ As String, bad As Long, ref As String
    Set seen = Dict()
    Set o = NewSh("Name List")
    Head o, "Name,Refers To,Problem,Delete"
    k = 1
    For Each nm In ActiveWorkbook.Names
        s = nm.Name
        If Not Own(s) Then
            ref = nm.RefersTo
            w_ = ""
            If InStr(ref, "#REF!") > 0 Then w_ = "Broken"
            If Not nm.Visible Then w_ = w_ & IIf(Len(w_) > 0, ", ", "") & "Hidden"
            If InStr(ref, "[") > 0 And InStr(ref, ".xl") > 0 Then w_ = w_ & IIf(Len(w_) > 0, ", ", "") & "Points to another file"
            If InStr(ref, "#REF!") = 0 Then
                If seen.Exists(ref) Then w_ = w_ & IIf(Len(w_) > 0, ", ", "") & "Same as " & seen(ref) Else seen(ref) = s
            End If
            k = k + 1
            PutRow o, k, s, ref, w_
            If Len(w_) > 0 Then
                o.Cells(k, 3).Interior.Color = IIf(InStr(w_, "Broken") > 0, 13551615, 10284031)
                bad = bad + 1
            End If
        End If
    Next nm
    Look o
    Say k - 1 & " name(s), " & bad & " with something to check. Type x in the Delete column, then run Delete_Marked_Names."
End Sub

Public Sub Delete_Marked_Names()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Delete_Marked_Names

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

Private Sub Run_Delete_Marked_Names()
    Dim o As Worksheet, r As Long, n As Long, f As Long, c As Long, p As String, wb As Workbook, x As String
    Set o = ActiveSheet
    Set wb = ActiveWorkbook
    If Txt(o.Cells(1, 4).Value) <> "Delete" Or Txt(o.Cells(1, 2).Value) <> "Refers To" Then Fail "Go to the Name List sheet first."
    For r = 2 To LastRow(o)
        If LCase$(Txt(o.Cells(r, 4).Value)) = "x" Then c = c + 1
    Next r
    If c = 0 Then Fail "No name is marked with x."
    If Len(wb.Path) = 0 Then Fail "Save the workbook first."
    If Not Yes("Delete " & c & " name(s)? A backup copy is saved first. Formulas that use them will show #NAME?.") Then Exit Sub
    p = FreePath(OutFolder() & Left$(wb.Name, InStrRev(wb.Name, ".") - 1) & " before name clean-up" & Mid$(wb.Name, InStrRev(wb.Name, ".")))
    wb.SaveCopyAs p
    For r = 2 To LastRow(o)
        If LCase$(Txt(o.Cells(r, 4).Value)) = "x" Then
            x = Txt(o.Cells(r, 1).Value)
            On Error Resume Next
            wb.Names(x).Delete
            If Err.Number = 0 Then n = n + 1 Else f = f + 1
            o.Cells(r, 4).Value = IIf(Err.Number = 0, "deleted", "could not be deleted")
            On Error GoTo 0
        End If
    Next r
    Say n & " name(s) deleted, " & f & " could not be deleted." & vbCrLf & "Backup: " & p
End Sub

Private Function Own(ByVal s As String) As Boolean
    s = LCase$(s)
    Own = Left$(s, 3) = "_xl" Or InStr(s, "_filterdatabase") > 0 Or InStr(s, "print_area") > 0 Or InStr(s, "print_titles") > 0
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

Private Function OutFolder() As String
    ' Folder of this workbook; asks when it is unsaved or online
    OutFolder = ActiveWorkbook.Path
    If Len(OutFolder) = 0 Or LCase$(Left$(OutFolder, 4)) = "http" Then
        OutFolder = PickFolder("Choose the output folder")
    Else
        OutFolder = OutFolder & "\"
    End If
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
