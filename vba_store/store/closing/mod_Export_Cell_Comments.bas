Attribute VB_Name = "mod_Export_Cell_Comments"
' @Title: 自動將選定範圍儲存格註解匯出成新表
' @Covers: vba2_xl_07
' @Summary: 抽出所有 Cell Notes/Comments 連同地址與內容成清單。
' @Category: closing
' @App: Excel
' @Macro: Export_Cell_Comments
' @Updated: 2026-12-20
Option Explicit

'==============================================================
' Lists every note (old-style comment) and threaded comment in the
' selection; if only one cell is selected, the whole active sheet
' is used. With ALL_SHEETS = True every sheet in the workbook.
' Output sheet "Comments_List": Sheet, Cell (clickable link),
'   Cell value, Type (Note / Thread / Reply), Author, Date, Text.
' Threaded comments need Excel 365 / 2019+; in older Excel only
' notes are listed.
'==============================================================

' ---- Settings ----
Private Const SH_OUT As String = "Comments_List"
Private Const ALL_SHEETS As Boolean = False

Public Sub Export_Cell_Comments()
    Dim prevScreen As Boolean
    Dim prevEvents As Boolean
    Dim wsOut As Worksheet, ws As Worksheet
    Dim area As Range
    Dim r As Long
    Dim targets As Collection
    Dim item As Variant

    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False

    Set wsOut = GetOrCreateSheet(ActiveWorkbook, SH_OUT)
    wsOut.Cells.Clear
    wsOut.Range("A1:G1").Value = Array("Sheet", "Cell", "Cell Value", "Type", "Author", "Date", "Text")
    wsOut.Range("A1:G1").Font.Bold = True
    r = 1
    Set targets = New Collection
    If ALL_SHEETS Then
        For Each ws In ActiveWorkbook.Worksheets
            If ws.Name <> SH_OUT Then targets.Add Array(ws, Nothing)
        Next ws
    Else
        Set ws = ActiveSheet
        If ws.Name = SH_OUT Then GoTo CleanExit
        If TypeName(Selection) = "Range" Then
            If Selection.Cells.CountLarge > 1 Then
                targets.Add Array(ws, Selection)
            Else
                targets.Add Array(ws, Nothing)
            End If
        Else
            targets.Add Array(ws, Nothing)
        End If
    End If
    For Each item In targets
        Set ws = item(0)
        If item(1) Is Nothing Then Set area = ws.UsedRange Else Set area = item(1)
        r = ListOne(ws, area, wsOut, r)
    Next item
    wsOut.Columns("A:F").AutoFit
    wsOut.Columns("G").ColumnWidth = 70
    wsOut.Columns("G").WrapText = True
    wsOut.Activate
    MsgBox (r - 1) & " comment(s) / note(s) listed.", vbInformation, "mod_Export_Cell_Comments"

CleanExit:
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "mod_Export_Cell_Comments"
    Resume CleanExit
End Sub

Private Function ListOne(ByVal ws As Worksheet, ByVal area As Range, ByVal wsOut As Worksheet, ByVal r As Long) As Long
    Dim cm As Comment
    Dim tc As Object, rp As Object
    Dim wsObj As Object
    Dim i As Long
    For Each cm In ws.Comments
        If Not Intersect(cm.Parent, area) Is Nothing Then
            r = AddRow(wsOut, r, ws, cm.Parent, "Note", cm.Author, Empty, cm.Text)
        End If
    Next cm
    Set wsObj = ws          ' late bound: CommentsThreaded is not in Excel 2016 or older
    On Error Resume Next
    For Each tc In wsObj.CommentsThreaded
        If Err.Number <> 0 Then Exit For
        If Not Intersect(tc.Parent, area) Is Nothing Then
            r = AddRow(wsOut, r, ws, tc.Parent, "Thread", tc.Author.Name, tc.Date, tc.Text)
            For i = 1 To tc.Replies.Count
                Set rp = tc.Replies(i)
                r = AddRow(wsOut, r, ws, tc.Parent, "Reply", rp.Author.Name, rp.Date, rp.Text)
            Next i
        End If
    Next tc
    Err.Clear
    On Error GoTo 0
    ListOne = r
End Function

Private Function AddRow(ByVal wsOut As Worksheet, ByVal r As Long, ByVal ws As Worksheet, ByVal cell As Range, _
                        ByVal typ As String, ByVal author As String, ByVal dt As Variant, ByVal txt As String) As Long
    r = r + 1
    wsOut.Cells(r, 1).Value = ws.Name
    wsOut.Hyperlinks.Add Anchor:=wsOut.Cells(r, 2), Address:="", _
        SubAddress:="'" & Replace(ws.Name, "'", "''") & "'!" & cell.Address(False, False), TextToDisplay:=cell.Address(False, False)
    wsOut.Cells(r, 3).Value = "'" & Left$(cell.Text, 200)
    wsOut.Cells(r, 4).Value = typ
    wsOut.Cells(r, 5).Value = author
    If Not IsEmpty(dt) Then
        wsOut.Cells(r, 6).Value = dt
        wsOut.Cells(r, 6).NumberFormat = "dd/mm/yyyy hh:mm"
    End If
    wsOut.Cells(r, 7).Value = "'" & txt
    AddRow = r
End Function

Private Function GetOrCreateSheet(ByVal wb As Workbook, ByVal sheetName As String) As Worksheet
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = wb.Worksheets(sheetName)
    On Error GoTo 0
    If ws Is Nothing Then
        Set ws = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
        ws.Name = sheetName
    End If
    Set GetOrCreateSheet = ws
End Function