Attribute VB_Name = "mod_Sheet_Rename"
' @Title: 工作表名稱批量加前綴 / 後綴 / 改日期
' @Category: closing
' @App: Excel
' @Macro: Add_Prefix_Suffix / Replace_In_Names
' @Summary: 快速將多張工作表統一加上 `202612_` 月份前綴。
' @Covers: vba_xl_11
' @Updated: 2026-12-20
Option Explicit

'==============================================================
' mod_Sheet_Rename  (covers vba_xl_11)
' Rename many sheets at once.
'   Add_Prefix_Suffix : asks for a prefix (default = yyyymm_ of today,
'                       e.g. 202612_) and an optional suffix, then
'                       applies them to the selected sheets (group-select
'                       with Ctrl+click) or, if only one sheet is
'                       selected, to every visible sheet.
'                       Sheets that already have the prefix are skipped.
'   Replace_In_Names  : replace text in sheet names, e.g. 202611 -> 202612
'                       (handy to roll a monthly file forward).
' Names are cut to 31 characters; illegal characters are removed;
' a clash with an existing name is reported and that sheet skipped.
'==============================================================

Public Sub Add_Prefix_Suffix()
    Dim prevScreen As Boolean
    Dim pre As String
    Dim suf As String
    Dim targets As Collection
    Dim ws As Object
    Dim newName As String
    Dim nOk As Long
    Dim fails As String

    prevScreen = Application.ScreenUpdating
    On Error GoTo ErrHandler

    pre = InputBox("Prefix (blank = none):", "mod_Sheet_Rename", Format(Date, "yyyymm") & "_")
    suf = InputBox("Suffix (blank = none):", "mod_Sheet_Rename", "")
    If Len(pre) = 0 And Len(suf) = 0 Then GoTo CleanExit

    Set targets = TargetSheets()
    Application.ScreenUpdating = False

    For Each ws In targets
        If Len(pre) > 0 And Left$(ws.Name, Len(pre)) = pre Then
            ' already prefixed
        Else
            newName = Clean(pre & ws.Name & suf)
            If TryRename(ws, newName) Then
                nOk = nOk + 1
            Else
                fails = fails & vbCrLf & "  " & ws.Name
            End If
        End If
    Next ws

    MsgBox nOk & " sheet(s) renamed." & IIf(Len(fails) > 0, vbCrLf & "Not renamed (name clash):" & fails, ""), _
           vbInformation, "mod_Sheet_Rename"

CleanExit:
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "mod_Sheet_Rename"
    Resume CleanExit
End Sub

Public Sub Replace_In_Names()
    Dim prevScreen As Boolean
    Dim findTxt As String
    Dim repTxt As String
    Dim ws As Object
    Dim newName As String
    Dim nOk As Long
    Dim fails As String

    prevScreen = Application.ScreenUpdating
    On Error GoTo ErrHandler

    findTxt = InputBox("Text to find in sheet names:", "mod_Sheet_Rename", Format(DateAdd("m", -1, Date), "yyyymm"))
    If Len(findTxt) = 0 Then GoTo CleanExit
    repTxt = InputBox("Replace with:", "mod_Sheet_Rename", Format(Date, "yyyymm"))

    Application.ScreenUpdating = False
    For Each ws In TargetSheets()
        If InStr(1, ws.Name, findTxt, vbTextCompare) > 0 Then
            newName = Clean(Replace(ws.Name, findTxt, repTxt, , , vbTextCompare))
            If TryRename(ws, newName) Then
                nOk = nOk + 1
            Else
                fails = fails & vbCrLf & "  " & ws.Name
            End If
        End If
    Next ws

    MsgBox nOk & " sheet(s) renamed." & IIf(Len(fails) > 0, vbCrLf & "Not renamed (name clash):" & fails, ""), _
           vbInformation, "mod_Sheet_Rename"

CleanExit:
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "mod_Sheet_Rename"
    Resume CleanExit
End Sub

Private Function TargetSheets() As Collection
    Dim col As New Collection
    Dim ws As Object
    If ActiveWindow.SelectedSheets.Count > 1 Then
        For Each ws In ActiveWindow.SelectedSheets
            col.Add ws
        Next ws
    Else
        For Each ws In ActiveWorkbook.Sheets
            If ws.Visible = xlSheetVisible Then col.Add ws
        Next ws
    End If
    Set TargetSheets = col
End Function

Private Function TryRename(ByVal ws As Object, ByVal newName As String) As Boolean
    If StrComp(ws.Name, newName, vbBinaryCompare) = 0 Then TryRename = True: Exit Function
    On Error Resume Next
    ws.Name = newName
    TryRename = (Err.Number = 0)
    Err.Clear
End Function

Private Function Clean(ByVal s As String) As String
    Dim bad As Variant
    Dim i As Long
    bad = Array("\", "/", ":", "*", "?", "[", "]")
    For i = LBound(bad) To UBound(bad)
        s = Replace(s, bad(i), "_")
    Next i
    If Left$(s, 1) = "'" Then s = "_" & Mid$(s, 2)
    Clean = Left$(s, 31)
End Function