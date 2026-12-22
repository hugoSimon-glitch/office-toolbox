Attribute VB_Name = "mod_Break_Links"
' @Title: 批量清除所有外部連結 (Break Links)
' @Category: closing
' @App: Excel
' @Macro: List_External_Links / Break_All_Links / Break_Missing_Links
' @Summary: 找出並中斷失效外部檔案連結，解決開啟卡頓。
' @Covers: vba_xl_06
' @Updated: 2026-12-20
Option Explicit

'==============================================================
' mod_Break_Links  (covers vba_xl_06)
' Find and break external workbook links in the active workbook.
'   List_External_Links : writes every link source to sheet
'                         "Link_Report" with "Found" / "MISSING FILE"
'                         and lists defined Names that point outside.
'   Break_All_Links     : breaks every external Excel link (formulas
'                         become values) after you confirm. Names that
'                         refer to other files are deleted too.
'   Break_Missing_Links : breaks only links whose source file no
'                         longer exists (the usual cause of slow opening).
' Data-validation lists and chart series that point outside are not
' handled by Excel's BreakLink; they are reported, not changed.
'==============================================================

Private Const SH_REPORT As String = "Link_Report"

Public Sub List_External_Links()
    Dim prevScreen As Boolean
    Dim wb As Workbook
    Dim ws As Worksheet
    Dim links As Variant
    Dim i As Long
    Dim r As Long
    Dim nm As Name

    prevScreen = Application.ScreenUpdating
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False

    Set wb = ActiveWorkbook
    Set ws = GetOrCreateSheet(wb, SH_REPORT)
    ws.Cells.Clear
    ws.Range("A1:C1").Value = Array("Type", "Source / Name", "Status")
    ws.Range("A1:C1").Font.Bold = True
    r = 1

    links = wb.LinkSources(xlExcelLinks)
    If IsArray(links) Then
        For i = LBound(links) To UBound(links)
            r = r + 1
            ws.Cells(r, 1).Value = "Workbook link"
            ws.Cells(r, 2).Value = links(i)
            ws.Cells(r, 3).Value = IIf(FileExists(CStr(links(i))), "Found", "MISSING FILE")
        Next i
    End If

    For Each nm In wb.Names
        If InStr(nm.RefersTo, "[") > 0 Or InStr(nm.RefersTo, ".xls") > 0 Then
            r = r + 1
            ws.Cells(r, 1).Value = "Defined name"
            ws.Cells(r, 2).Value = nm.Name
            ws.Cells(r, 3).Value = "'" & nm.RefersTo
        End If
    Next nm

    If r = 1 Then ws.Range("A2").Value = "No external links found."
    ws.Columns("A:C").AutoFit
    ws.Activate

CleanExit:
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "mod_Break_Links"
    Resume CleanExit
End Sub

Public Sub Break_All_Links()
    RunBreak False
End Sub

Public Sub Break_Missing_Links()
    RunBreak True
End Sub

Private Sub RunBreak(ByVal onlyMissing As Boolean)
    Dim prevScreen As Boolean
    Dim prevAlerts As Boolean
    Dim prevCalc As XlCalculation
    Dim wb As Workbook
    Dim links As Variant
    Dim i As Long
    Dim nBroken As Long
    Dim nNames As Long
    Dim nm As Name
    Dim msg As String

    prevScreen = Application.ScreenUpdating
    prevAlerts = Application.DisplayAlerts
    prevCalc = Application.Calculation

    On Error GoTo ErrHandler

    Set wb = ActiveWorkbook
    msg = IIf(onlyMissing, "Break links to MISSING source files", "Break ALL external links") & _
          " in " & wb.Name & "?" & vbCrLf & "Formulas using them become values. Keep a backup."
    If MsgBox(msg, vbOKCancel + vbExclamation, "mod_Break_Links") <> vbOK Then GoTo CleanExit

    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    Application.Calculation = xlCalculationManual

    links = wb.LinkSources(xlExcelLinks)
    If IsArray(links) Then
        For i = LBound(links) To UBound(links)
            If Not onlyMissing Or Not FileExists(CStr(links(i))) Then
                wb.BreakLink Name:=links(i), Type:=xlLinkTypeExcelLinks
                nBroken = nBroken + 1
            End If
        Next i
    End If

    If Not onlyMissing Then
        For i = wb.Names.Count To 1 Step -1
            Set nm = wb.Names(i)
            If InStr(nm.RefersTo, "[") > 0 Then
                nm.Delete
                nNames = nNames + 1
            End If
        Next i
    End If

    MsgBox "Links broken: " & nBroken & vbCrLf & "External names deleted: " & nNames, vbInformation, "mod_Break_Links"

CleanExit:
    Application.Calculation = prevCalc
    Application.DisplayAlerts = prevAlerts
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "mod_Break_Links"
    Resume CleanExit
End Sub

Private Function FileExists(ByVal p As String) As Boolean
    On Error Resume Next
    If Left$(LCase$(p), 4) = "http" Then
        FileExists = True          ' cannot test web paths; assume present
    Else
        FileExists = (Len(Dir(p)) > 0)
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