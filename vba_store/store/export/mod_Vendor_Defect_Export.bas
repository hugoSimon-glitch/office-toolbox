Attribute VB_Name = "mod_Vendor_Defect_Export"
' @Title: 供應商缺陷清單匯出
' @Covers: n300_vba_051
' @Summary: 只匯出指定供應商同所需欄位，移除內部備註，另存有日期版本檔案。
' @Category: export
' @App: Excel
' @Macro: Export_Vendor_Defects
' @Tags: UAT, 缺陷 Defect
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Type a vendor name. A new workbook is saved next to this one with only
' that vendor's defects and only the columns in SEND_COLS. Internal
' Comments are never included. Closed defects are left out unless
' WITH_CLOSED is 1. Please look through the file before you send it.
'==============================================================

' ---- Settings ----
Private Const SHEET_DEFECTS As String = "Defects"
Private Const SEND_COLS As String = "Defect ID,Module,Title,Severity,Priority,Status,Opened,Due,Environment,Steps,Expected,Actual,Fix Version"
Private Const WITH_CLOSED As Long = 0

Private Const MOD_NAME As String = "mod_Vendor_Defect_Export"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Export_Vendor_Defects()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Export_Vendor_Defects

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

Private Sub Run_Export_Vendor_Defects()
    Dim ws As Worksheet, o As Worksheet, wb As Workbook, v As String, p As String, r As Long, k As Long, h As Variant, c As Long, fd As String, x As Variant
    Set ws = Sh(SHEET_DEFECTS)
    v = Ask("Vendor name:")
    For r = 2 To LastRow(ws)
        If StrComp(Txt(ws.Cells(r, Col(ws, "Vendor")).Value), v, vbTextCompare) = 0 And (WITH_CLOSED = 1 Or Not IsClosed(ws.Cells(r, Col(ws, "Status")).Value)) Then k = k + 1
    Next r
    If k = 0 Or Len(v) = 0 Then Fail "No defect to send for """ & v & """."
    fd = OutFolder()
    Set wb = Workbooks.Add(xlWBATWorksheet)
    Set o = wb.Worksheets(1)
    o.Name = "Defects"
    For Each h In Split(SEND_COLS, ",")
        If StrComp(h, "Comments", vbTextCompare) <> 0 And Col(ws, h, False) > 0 Then
            c = c + 1
            o.Cells(1, c).Value = h
            k = 1
            For r = 2 To LastRow(ws)
                If StrComp(Txt(ws.Cells(r, Col(ws, "Vendor")).Value), v, vbTextCompare) = 0 And (WITH_CLOSED = 1 Or Not IsClosed(ws.Cells(r, Col(ws, "Status")).Value)) Then
                    k = k + 1
                    x = ws.Cells(r, Col(ws, h)).Value
                    If VarType(x) = vbString Then o.Cells(k, c).NumberFormat = "@"
                    o.Cells(k, c).Value = x
                    If VarType(x) = vbDate Then o.Cells(k, c).NumberFormat = "yyyy-mm-dd"
                End If
            Next r
        End If
    Next h
    o.Cells(1, c + 1).Value = "Vendor Reply"
    o.Rows(1).Font.Bold = True
    Look o
    p = FreePath(fd & SafeName(v) & " Defects " & Format$(Date, "yyyy-mm-dd") & ".xlsx")
    wb.BuiltinDocumentProperties("Author").Value = ""
    wb.SaveAs p, 51
    wb.Close False
    Say k - 1 & " defect(s) saved to" & vbCrLf & p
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

Private Function Txt(ByVal v As Variant) As String
    If IsError(v) Or IsNull(v) Or IsEmpty(v) Then Exit Function
    Txt = Trim$(CStr(v))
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

Private Function IsClosed(ByVal v As Variant) As Boolean
    Select Case LCase$(Txt(v))
        Case "closed", "done", "completed", "complete", "resolved", "cancelled", "canceled", "rejected", ChrW(&H5DF2) & ChrW(&H95DC) & ChrW(&H9589), ChrW(&H95DC) & ChrW(&H9589), ChrW(&H5B8C) & ChrW(&H6210)
            IsClosed = True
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

Private Function SafeName(ByVal s As String) As String
    Dim c As Variant
    For Each c In Array("\", "/", ":", "*", "?", """", "<", ">", "|", "[", "]", vbCr, vbLf, vbTab)
        s = Replace(s, c, "_")
    Next c
    SafeName = Trim$(Left$(s, 100))
    If Len(SafeName) = 0 Then SafeName = "Untitled"
End Function
