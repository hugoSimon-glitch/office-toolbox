Attribute VB_Name = "mod_Defect_Pivot"
' @Title: 缺陷熱點樞紐表一鍵刷新
' @Covers: n300_vba_056
' @Summary: 刷新缺陷樞紐表、模組圖同狀態切片器，並檢查資料範圍有冇漏列。
' @Category: closing
' @App: Excel
' @Macro: Refresh_Defect_Pivot
' @Tags: UAT, 缺陷 Defect
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Builds a pivot (module by severity), a chart and a Status slicer from
' the Defects sheet. Run it again any time: it refreshes, and if the
' data has grown beyond the pivot's range the range is corrected.
'==============================================================

' ---- Settings ----
Private Const SHEET_DEFECTS As String = "Defects"
Private Const SHEET_PIVOT As String = "Defect Pivot"

Private Const MOD_NAME As String = "mod_Defect_Pivot"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Refresh_Defect_Pivot()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Refresh_Defect_Pivot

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

Private Sub Run_Refresh_Defect_Pivot()
    Dim ws As Worksheet, o As Worksheet, pt As Object, rg As Range, src As String, c As Long, sc As Object, co As Object, note As String
    Set ws = Sh(SHEET_DEFECTS)
    For c = 1 To LastCol(ws)
        If Len(Txt(ws.Cells(1, c).Value)) = 0 Then Fail "Header in column " & c & " of " & SHEET_DEFECTS & " is blank."
    Next c
    c = Col(ws, "Module") + Col(ws, "Severity") + Col(ws, "Status") + Col(ws, "Defect ID")
    If LastRow(ws) < 2 Then Fail "There are no defects."
    Set rg = ws.Range("A1").Resize(LastRow(ws), LastCol(ws))
    src = "'" & Replace(ws.Name, "'", "''") & "'!" & rg.Address(True, True, xlR1C1)
    If HasSh(SHEET_PIVOT) Then
        Set o = Sh(SHEET_PIVOT)
        If o.PivotTables.Count = 0 Then Fail "Sheet """ & SHEET_PIVOT & """ has no pivot. Rename it and run again."
        Set pt = o.PivotTables(1)
        If Replace(CStr(pt.SourceData), "'", "") <> Replace(src, "'", "") Then
            pt.SourceData = src
            note = " The source range was corrected to " & rg.Address(0, 0) & "."
        End If
        pt.PivotCache.MissingItemsLimit = xlMissingItemsNone
        pt.RefreshTable
    Else
        Set o = NewSh(SHEET_PIVOT)
        Set pt = ActiveWorkbook.PivotCaches.Create(xlDatabase, src).CreatePivotTable(o.Range("A3"), "DefectPivot")
        pt.PivotFields("Module").Orientation = xlRowField
        pt.PivotFields("Severity").Orientation = xlColumnField
        pt.AddDataField pt.PivotFields("Defect ID"), "Defects", xlCount
        Set co = o.Shapes.AddChart2(201, xlColumnStacked, 380, 40, 460, 260)
        co.Chart.SetSourceData pt.TableRange1
        co.Chart.HasTitle = True
        co.Chart.ChartTitle.Text = "Defects by module and severity"
        On Error Resume Next ' slicers need Excel 2010 or later
        Set sc = ActiveWorkbook.SlicerCaches.Add2(pt, "Status")
        If Not sc Is Nothing Then sc.Slicers.Add o, , "Defect Status", "Status", 320, 380, 140, 150
        On Error GoTo 0
    End If
    Say "Pivot is up to date with " & rg.Rows.Count - 1 & " defect(s)." & note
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
