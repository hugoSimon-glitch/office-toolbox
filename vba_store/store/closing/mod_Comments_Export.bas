Attribute VB_Name = "mod_Comments_Export"
' @Title: Word 文件內註解 (Comments) 匯出 Excel
' @Category: closing
' @App: Word
' @Macro: Export_Comments_To_Excel
' @Summary: 將審閱意見、作者同頁數整理成 Excel 追蹤表。
' @Covers: vba_wd_08
' @Updated: 2026-12-20
Option Explicit

'==============================================================
' mod_Comments_Export  (covers vba_wd_08)   *** WORD module ***
' Export all review comments of the active document to a new Excel
' workbook as a tracking list:
'   No. | Page | Author | Date | Commented text | Comment | Replies |
'   Resolved? | Status (blank, for you to fill) | Response
' Replies (Word 2013+) are joined into the "Replies" column of their
' parent comment. The workbook is left open and unsaved for you.
' Excel is driven by late binding - no reference needed.
'==============================================================

Private Const xlOpenXMLWorkbook As Long = 51

Public Sub Export_Comments_To_Excel()
    Dim prevScreen As Boolean
    Dim doc As Document
    Dim xl As Object
    Dim wb As Object
    Dim ws As Object
    Dim cm As Comment
    Dim rp As Comment
    Dim r As Long
    Dim n As Long
    Dim replies As String
    Dim isReply As Boolean

    prevScreen = Application.ScreenUpdating
    On Error GoTo ErrHandler

    If Documents.Count = 0 Then Exit Sub
    Set doc = ActiveDocument
    If doc.Comments.Count = 0 Then
        MsgBox "This document has no comments.", vbInformation, "mod_Comments_Export"
        Exit Sub
    End If

    Application.ScreenUpdating = False
    Set xl = CreateObject("Excel.Application")
    Set wb = xl.Workbooks.Add
    Set ws = wb.Worksheets(1)
    ws.Name = "Comments"
    ws.Range("A1:J1").Value = Array("No.", "Page", "Author", "Date", "Commented text", "Comment", "Replies", "Resolved?", "Status", "Response")
    ws.Range("A1:J1").Font.Bold = True
    r = 1

    For Each cm In doc.Comments
        isReply = False
        On Error Resume Next
        isReply = Not (cm.Ancestor Is Nothing)      ' Word 2013+; older Word -> error -> False
        On Error GoTo ErrHandler
        If Not isReply Then
            r = r + 1
            n = n + 1
            replies = ""
            On Error Resume Next
            For Each rp In cm.Replies
                replies = replies & rp.Author & ": " & CleanText(rp.Range.Text) & vbLf
            Next rp
            On Error GoTo ErrHandler
            ws.Cells(r, 1).Value = n
            ws.Cells(r, 2).Value = cm.Scope.Information(wdActiveEndAdjustedPageNumber)
            ws.Cells(r, 3).Value = cm.Author
            ws.Cells(r, 4).Value = cm.Date
            ws.Cells(r, 5).Value = "'" & Left$(CleanText(cm.Scope.Text), 500)
            ws.Cells(r, 6).Value = "'" & CleanText(cm.Range.Text)
            If Len(replies) > 0 Then ws.Cells(r, 7).Value = "'" & Left$(replies, Len(replies) - 1)
            On Error Resume Next
            ws.Cells(r, 8).Value = IIf(cm.Done, "Yes", "No")
            On Error GoTo ErrHandler
        End If
    Next cm

    With ws
        .Columns(4).NumberFormat = "yyyy-mm-dd hh:mm"
        .Columns("A:D").AutoFit
        .Columns("E:G").ColumnWidth = 45
        .Columns("H:I").ColumnWidth = 10
        .Columns("J").ColumnWidth = 40
        .Range("E:G").WrapText = True
        .Range("J:J").WrapText = True
        .Rows(1).AutoFilter
        .Range("A2").Select
    End With
    xl.ActiveWindow.FreezePanes = True
    xl.Visible = True

    MsgBox n & " comment(s) exported. Save the Excel file where you want.", vbInformation, "mod_Comments_Export"

CleanExit:
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "mod_Comments_Export"
    If Not xl Is Nothing Then xl.Visible = True
    Resume CleanExit
End Sub

Private Function CleanText(ByVal s As String) As String
    s = Replace(s, vbCr, vbLf)
    s = Replace(s, Chr$(11), vbLf)
    s = Replace(s, Chr$(7), "")
    CleanText = Trim$(s)
End Function