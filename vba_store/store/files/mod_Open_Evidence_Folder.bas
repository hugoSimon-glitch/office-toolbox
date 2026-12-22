Attribute VB_Name = "mod_Open_Evidence_Folder"
' @Title: 個案證據資料夾一鍵開啟
' @Covers: n300_vba_034
' @Summary: 按選取個案編號開啟對應資料夾，冇資料夾就先詢問再建立。
' @Category: files
' @App: Excel
' @Macro: Open_Evidence_Folder
' @Tags: UAT, 執行與證據
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Select a case and run. The folder Evidence\<Case ID> next to this
' workbook opens. If it does not exist you are asked before it is made.
'==============================================================

' ---- Settings ----
Private Const SHEET_CASES As String = "Cases"
Private Const ROOT_FOLDER As String = "Evidence" ' or a full path such as D:\UAT\Evidence

Private Const MOD_NAME As String = "mod_Open_Evidence_Folder"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Open_Evidence_Folder()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Open_Evidence_Folder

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

Private Sub Run_Open_Evidence_Folder()
    Dim ws As Worksheet, id As String, p As String, fso As Object
    Set ws = ActiveSheet
    id = Txt(ws.Cells(SelRows(ws)(1), Col(ws, "Case ID")).Value)
    If Len(id) = 0 Then Fail "This row has no Case ID."
    Set fso = CreateObject("Scripting.FileSystemObject")
    If InStr(ROOT_FOLDER, ":\") > 0 Or Left$(ROOT_FOLDER, 2) = "\\" Then p = ROOT_FOLDER Else p = OutFolder() & ROOT_FOLDER
    If Not fso.FolderExists(p & "\" & SafeName(id)) Then
        If Not Yes("No folder for " & id & " yet. Create it?" & vbCrLf & p & "\" & SafeName(id)) Then Exit Sub
        If Not fso.FolderExists(p) Then fso.CreateFolder p
        fso.CreateFolder p & "\" & SafeName(id)
    End If
    OpenPath p & "\" & SafeName(id)
End Sub

' ---- Shared helpers ----

Private Sub Fail(ByVal msg As String)
    Err.Raise USER_STOP, MOD_NAME, msg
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

Private Function SelRows(ByVal ws As Worksheet) As Collection
    ' Visible data rows covered by the selection on this sheet
    Dim a As Range, r As Long, n As Long, seen As Object
    Set SelRows = New Collection
    If TypeName(Selection) <> "Range" Then Fail "Select one or more rows on sheet """ & ws.Name & """ first."
    If Not Selection.Worksheet Is ws Then Fail "Go to sheet """ & ws.Name & """ and select the rows first."
    Set seen = Dict()
    n = LastRow(ws)
    For Each a In Selection.Areas
        For r = a.Row To WorksheetFunction.Min(a.Row + a.Rows.Count - 1, n)
            If r > 1 And Not seen.Exists(r) Then
                If Not ws.Rows(r).Hidden Then SelRows.Add r
                seen(r) = 1
            End If
        Next r
    Next a
    If SelRows.Count = 0 Then Fail "No data row is selected on sheet """ & ws.Name & """."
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

Private Function SafeName(ByVal s As String) As String
    Dim c As Variant
    For Each c In Array("\", "/", ":", "*", "?", """", "<", ">", "|", "[", "]", vbCr, vbLf, vbTab)
        s = Replace(s, c, "_")
    Next c
    SafeName = Trim$(Left$(s, 100))
    If Len(SafeName) = 0 Then SafeName = "Untitled"
End Function

Private Sub OpenPath(ByVal p As String)
    ' Opens a folder or file with its normal program
    CreateObject("Shell.Application").Open CVar(p)
End Sub
