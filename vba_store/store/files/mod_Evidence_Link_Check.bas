Attribute VB_Name = "mod_Evidence_Link_Check"
' @Title: 證據附件連結有效性檢查
' @Covers: n300_vba_035
' @Summary: 檢查個案表所有證據連結檔案是否存在，標示斷連同改名檔案。
' @Category: files
' @App: Excel
' @Macro: Check_Evidence_Links
' @Tags: UAT, 執行與證據
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Checks the Evidence column of the Cases sheet: every file path or link
' (several can be separated by ;) must exist. Relative paths start from
' this workbook's folder. Broken ones turn red, and if a file starting
' with the Case ID is in the same folder it is suggested as the new name.
'==============================================================

' ---- Settings ----
Private Const SHEET_CASES As String = "Cases"

Private Const MOD_NAME As String = "mod_Evidence_Link_Check"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Check_Evidence_Links()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Check_Evidence_Links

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

Private Sub Run_Check_Evidence_Links()
    Dim ws As Worksheet, r As Long, c As Long, k As Long, cR As Long, list As String, p As Variant, f As String, bad As String, n As Long, b As Long, fso As Object, none As Long, id As String, h As String
    Set ws = Sh(SHEET_CASES)
    c = Col(ws, "Evidence")
    cR = AddCol(ws, "Evidence Check")
    Set fso = CreateObject("Scripting.FileSystemObject")
    For r = 2 To LastRow(ws)
        id = Txt(ws.Cells(r, Col(ws, "Case ID")).Value)
        If ws.Cells(r, c).Hyperlinks.Count > 0 Then list = ws.Cells(r, c).Hyperlinks(1).Address Else list = Txt(ws.Cells(r, c).Value)
        bad = ""
        If Len(list) = 0 Then
            If Verdict(Cel(ws, r, Col(ws, "Status", False))) = "Fail" Or Verdict(Cel(ws, r, Col(ws, "Status", False))) = "Pass" Then none = none + 1
            ws.Cells(r, cR).Value = IIf(Len(id) > 0, "No evidence", "")
            ws.Cells(r, cR).Interior.Pattern = xlNone
        Else
            For Each p In Split(Replace(list, vbLf, ";"), ";")
                f = Replace(Trim$(p), "/", "\")
                If Len(f) > 0 And LCase$(Left$(Trim$(p), 4)) <> "http" Then
                    n = n + 1
                    If Mid$(f, 2, 1) <> ":" And Left$(f, 2) <> "\\" Then f = ActiveWorkbook.Path & "\" & f
                    If Not fso.FileExists(f) And Not fso.FolderExists(f) Then
                        b = b + 1
                        h = ""
                        If Len(id) > 0 And fso.FolderExists(fso.GetParentFolderName(f)) Then h = Dir$(fso.GetParentFolderName(f) & "\" & SafeName(id) & "*")
                        bad = bad & IIf(Len(bad) > 0, "; ", "") & "Missing: " & fso.GetFileName(f) & IIf(Len(h) > 0, " (maybe " & h & ")", "")
                    End If
                End If
            Next p
            ws.Cells(r, cR).Value = IIf(Len(bad) > 0, bad, "OK")
            ws.Cells(r, cR).Interior.Color = IIf(Len(bad) > 0, 13551615, 13561798)
        End If
    Next r
    Say n & " link(s) checked, " & b & " broken. " & none & " finished case(s) have no evidence." & vbCrLf & "Web links are not checked."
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

Private Function SafeName(ByVal s As String) As String
    Dim c As Variant
    For Each c In Array("\", "/", ":", "*", "?", """", "<", ">", "|", "[", "]", vbCr, vbLf, vbTab)
        s = Replace(s, c, "_")
    Next c
    SafeName = Trim$(Left$(s, 100))
    If Len(SafeName) = 0 Then SafeName = "Untitled"
End Function
