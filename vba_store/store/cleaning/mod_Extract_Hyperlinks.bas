Attribute VB_Name = "mod_Extract_Hyperlinks"
' @Title: 工作表內所有超連結批量提取為網址欄
' @Covers: vba2_xl_11
' @Summary: 將超連結顯示文字背後嘅真實 URL 抽取至隔鄰欄位。
' @Category: cleaning
' @App: Excel
' @Macro: Extract_Hyperlink_URLs
' @Updated: 2026-12-20
Option Explicit

'==============================================================
' Select the cells with links (or one cell = whole sheet) and run.
' For every hyperlink (Insert > Link) and every =HYPERLINK("url",..)
' formula, the address is written into the first column to the
' right of the selection that is empty. Internal links (to a place
' in the workbook) are written as "#Sheet!A1". Email links keep
' "mailto:". Nothing else is changed.
'==============================================================

Public Sub Extract_Hyperlink_URLs()
    Dim prevScreen As Boolean
    Dim prevEvents As Boolean
    Dim ws As Worksheet
    Dim area As Range, c As Range
    Dim outCol As Long, n As Long
    Dim url As String, f As String
    Dim p1 As Long, p2 As Long

    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    On Error GoTo ErrHandler

    Set ws = ActiveSheet
    If TypeName(Selection) <> "Range" Then GoTo CleanExit
    If Selection.Cells.CountLarge = 1 Then Set area = ws.UsedRange Else Set area = Intersect(Selection, ws.UsedRange)
    If area Is Nothing Then GoTo CleanExit
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    outCol = area.Column + area.Columns.Count
    Do While Application.WorksheetFunction.CountA(ws.Columns(outCol)) > 0
        outCol = outCol + 1
    Loop
    ws.Cells(area.Row, outCol).Offset(-IIf(area.Row > 1, 1, 0), 0).Value = "Link Address"
    For Each c In area.Cells
        url = ""
        If c.Hyperlinks.Count > 0 Then
            url = c.Hyperlinks(1).Address
            If Len(c.Hyperlinks(1).SubAddress) > 0 Then url = url & "#" & c.Hyperlinks(1).SubAddress
        ElseIf c.HasFormula Then
            f = c.Formula
            If InStr(1, f, "HYPERLINK(", vbTextCompare) > 0 Then
                p1 = InStr(1, f, """")
                If p1 > 0 Then
                    p2 = InStr(p1 + 1, f, """")
                    If p2 > p1 Then url = Mid$(f, p1 + 1, p2 - p1 - 1) Else url = "(address from a cell reference)"
                Else
                    url = "(address from a cell reference)"
                End If
            End If
        End If
        If Len(url) > 0 Then
            ws.Cells(c.Row, outCol).NumberFormat = "@"
            ws.Cells(c.Row, outCol).Value = url
            n = n + 1
        End If
    Next c
    ws.Columns(outCol).AutoFit
    MsgBox n & " link address(es) written to column " & Split(ws.Cells(1, outCol).Address, "$")(1) & ".", _
           vbInformation, "mod_Extract_Hyperlinks"

CleanExit:
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "mod_Extract_Hyperlinks"
    Resume CleanExit
End Sub