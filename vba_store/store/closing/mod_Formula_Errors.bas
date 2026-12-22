Attribute VB_Name = "mod_Formula_Errors"
' @Title: 公式錯誤 (#REF/#DIV/0/#N/A) 總清單
' @Category: closing
' @App: Excel
' @Macro: List_Formula_Errors
' @Summary: 掃描所有工作表公式錯誤並輸出獨立索引清單。
' @Covers: vba_xl_13
' @Updated: 2026-12-20
Option Explicit

'==============================================================
' mod_Formula_Errors  (covers vba_xl_13)
' List every cell showing an error (#REF!, #DIV/0!, #N/A, #VALUE!,
' #NAME?, #NUM!, #NULL!, #SPILL!, ...) in all worksheets of the
' active workbook.
' Output sheet "Formula_Errors": Sheet, Cell (clickable link), Error,
' Formula. Summary count by error type at the top.
' Cells with IFERROR around them do not show an error, so they are
' (correctly) not listed. Hidden sheets are included.
'==============================================================

Private Const SH_OUT As String = "Formula_Errors"

Public Sub List_Formula_Errors()
    Dim prevScreen As Boolean
    Dim prevEvents As Boolean
    Dim wb As Workbook
    Dim ws As Worksheet
    Dim wsO As Worksheet
    Dim errs As Range
    Dim fe As Range
    Dim ce As Range
    Dim c As Range
    Dim r As Long
    Dim counts As Object
    Dim k As Variant
    Dim errTxt As String
    Dim sumRow As Long

    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents

    On Error GoTo ErrHandler

    Set wb = ActiveWorkbook
    Application.ScreenUpdating = False
    Application.EnableEvents = False

    Set wsO = GetOrCreateSheet(wb, SH_OUT)
    wsO.Cells.Clear
    wsO.Hyperlinks.Delete
    Set counts = CreateObject("Scripting.Dictionary")

    r = 12          ' leave room for the summary
    wsO.Range(wsO.Cells(r, 1), wsO.Cells(r, 4)).Value = Array("Sheet", "Cell", "Error", "Formula")
    wsO.Range(wsO.Cells(r, 1), wsO.Cells(r, 4)).Font.Bold = True

    For Each ws In wb.Worksheets
        If ws.Name <> SH_OUT Then
            Set fe = Nothing
            Set ce = Nothing
            On Error Resume Next
            Set fe = ws.UsedRange.SpecialCells(xlCellTypeFormulas, xlErrors)
            Set ce = ws.UsedRange.SpecialCells(xlCellTypeConstants, xlErrors)
            On Error GoTo ErrHandler
            Set errs = Union2(fe, ce)
            If Not errs Is Nothing Then
                For Each c In errs.Cells
                    r = r + 1
                    errTxt = c.Text
                    If Left$(errTxt, 1) <> "#" Then errTxt = CStr(c.Value)
                    wsO.Cells(r, 1).Value = ws.Name
                    wsO.Hyperlinks.Add Anchor:=wsO.Cells(r, 2), Address:="", _
                        SubAddress:="'" & Replace(ws.Name, "'", "''") & "'!" & c.Address(False, False), _
                        TextToDisplay:=c.Address(False, False)
                    wsO.Cells(r, 3).Value = "'" & errTxt
                    If c.HasFormula Then wsO.Cells(r, 4).Value = "'" & c.Formula
                    counts(errTxt) = counts(errTxt) + 1
                Next c
            End If
        End If
    Next ws

    wsO.Range("A1").Value = "Formula errors in " & wb.Name & " (" & Format(Now, "yyyy-mm-dd hh:nn") & ")"
    wsO.Range("A1").Font.Bold = True
    wsO.Range("A3:B3").Value = Array("Error type", "Count")
    wsO.Range("A3:B3").Font.Bold = True
    sumRow = 3
    For Each k In counts.Keys
        sumRow = sumRow + 1
        If sumRow < 11 Then
            wsO.Cells(sumRow, 1).Value = "'" & k
            wsO.Cells(sumRow, 2).Value = counts(k)
        End If
    Next k
    If counts.Count = 0 Then wsO.Range("A4").Value = "No errors found."
    wsO.Columns("A:D").AutoFit
    If wsO.Columns(4).ColumnWidth > 80 Then wsO.Columns(4).ColumnWidth = 80
    wsO.Activate

    MsgBox (r - 12) & " error cell(s) found.", vbInformation, "mod_Formula_Errors"

CleanExit:
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "mod_Formula_Errors"
    Resume CleanExit
End Sub

' Union that tolerates Nothing (SpecialCells finds nothing -> Nothing).
Private Function Union2(ByVal a As Range, ByVal b As Range) As Range
    If a Is Nothing Then
        Set Union2 = b
    ElseIf b Is Nothing Then
        Set Union2 = a
    Else
        Set Union2 = Union(a, b)
    End If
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