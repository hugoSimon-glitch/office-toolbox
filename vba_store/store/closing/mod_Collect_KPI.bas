Attribute VB_Name = "mod_Collect_KPI"
' @Title: 自動匯總多個活頁簿指定單一儲存格
' @Category: closing
' @App: Excel
' @Macro: Collect_KPI_From_Folder
' @Summary: 唔開成個檔案內容，快速抽取每份表固定 KPI 格子。
' @Covers: vba_xl_19
' @Updated: 2026-12-20
Option Explicit

'==============================================================
' mod_Collect_KPI  (covers vba_xl_19)
' Pull fixed KPI cells out of many workbooks WITHOUT opening them
' (reads the closed files with ExecuteExcel4Macro).
'   Sheet "KPI_Setup" (you fill it in):
'     A1 = folder path (blank = ask)
'     row 3 onwards: col A = label, col B = sheet name, col C = cell
'                    e.g.  Revenue | P&L | D25
'   Run Collect_KPI_From_Folder: every .xlsx / .xlsm / .xls in the
'   folder becomes one row on sheet "KPI_Summary":
'     File name | Modified | one column per label
' Notes: the sheet name must exist in every file (else "#N/A sheet");
' values are what was last SAVED in each file (no recalculation).
'==============================================================

Private Const SH_SETUP As String = "KPI_Setup"
Private Const SH_OUT As String = "KPI_Summary"
Private Const FIRST_ITEM_ROW As Long = 3

Public Sub Collect_KPI_From_Folder()
    Dim prevScreen As Boolean
    Dim prevEvents As Boolean
    Dim wsS As Worksheet
    Dim wsO As Worksheet
    Dim folder As String
    Dim lastRow As Long
    Dim nItems As Long
    Dim labels() As String
    Dim kSheets() As String
    Dim kCells() As String
    Dim i As Long
    Dim f As String
    Dim r As Long
    Dim v As Variant

    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents

    On Error GoTo ErrHandler

    Set wsS = ThisWorkbook.Worksheets(SH_SETUP)
    folder = Trim$(CStr(wsS.Range("A1").Value))
    If Len(folder) = 0 Or Len(Dir(folder, vbDirectory)) = 0 Then
        With Application.FileDialog(msoFileDialogFolderPicker)
            .Title = "Choose the folder with the workbooks"
            If .Show <> -1 Then GoTo CleanExit
            folder = .SelectedItems(1)
        End With
    End If
    If Right$(folder, 1) <> Application.PathSeparator Then folder = folder & Application.PathSeparator

    lastRow = wsS.Cells(wsS.Rows.Count, 1).End(xlUp).Row
    For i = FIRST_ITEM_ROW To lastRow
        If Len(Trim$(CStr(wsS.Cells(i, 1).Value))) > 0 Then
            ReDim Preserve labels(0 To nItems)
            ReDim Preserve kSheets(0 To nItems)
            ReDim Preserve kCells(0 To nItems)
            labels(nItems) = Trim$(CStr(wsS.Cells(i, 1).Value))
            kSheets(nItems) = Trim$(CStr(wsS.Cells(i, 2).Value))
            kCells(nItems) = Replace(Trim$(CStr(wsS.Cells(i, 3).Value)), "$", "")
            nItems = nItems + 1
        End If
    Next i
    If nItems = 0 Then
        MsgBox "Add at least one KPI from row " & FIRST_ITEM_ROW & " of " & SH_SETUP & ".", vbExclamation, "mod_Collect_KPI"
        GoTo CleanExit
    End If

    Application.ScreenUpdating = False
    Application.EnableEvents = False

    Set wsO = GetOrCreateSheet(ThisWorkbook, SH_OUT)
    wsO.Cells.Clear
    wsO.Cells(1, 1).Value = "File"
    wsO.Cells(1, 2).Value = "Modified"
    For i = 0 To nItems - 1
        wsO.Cells(1, 3 + i).Value = labels(i)
    Next i
    wsO.Rows(1).Font.Bold = True
    r = 1

    f = Dir(folder & "*.xls*")
    Do While Len(f) > 0
        If Left$(f, 2) <> "~$" And StrComp(folder & f, ThisWorkbook.FullName, vbTextCompare) <> 0 Then
            r = r + 1
            wsO.Cells(r, 1).Value = f
            wsO.Cells(r, 2).Value = FileDateTime(folder & f)
            For i = 0 To nItems - 1
                v = ReadClosedCell(folder, f, kSheets(i), kCells(i))
                wsO.Cells(r, 3 + i).Value = v
            Next i
        End If
        f = Dir()
    Loop

    wsO.Columns(2).NumberFormat = "yyyy-mm-dd hh:mm"
    wsO.Range(wsO.Cells(2, 3), wsO.Cells(Application.Max(r, 2), 2 + nItems)).NumberFormat = "#,##0.00;[Red]-#,##0.00"
    wsO.Columns.AutoFit
    wsO.Activate

    MsgBox (r - 1) & " file(s) read.", vbInformation, "mod_Collect_KPI"

CleanExit:
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "mod_Collect_KPI"
    Resume CleanExit
End Sub

' Read one cell of a closed workbook. Returns the value or a text note.
Private Function ReadClosedCell(ByVal folder As String, ByVal fileName As String, _
                                ByVal sheetName As String, ByVal addr As String) As Variant
    Dim ref As String
    Dim v As Variant
    On Error GoTo Fail
    ref = "'" & Replace(folder, "'", "''") & "[" & Replace(fileName, "'", "''") & "]" & _
          Replace(sheetName, "'", "''") & "'!" & Application.ConvertFormula(addr, xlA1, xlR1C1, xlAbsolute)
    v = Application.ExecuteExcel4Macro(ref)
    If IsError(v) Then
        ReadClosedCell = "#N/A sheet/cell"
    Else
        ReadClosedCell = v
    End If
    Exit Function
Fail:
    ReadClosedCell = "#ERR " & Err.Number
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