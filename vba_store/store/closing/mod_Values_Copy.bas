Attribute VB_Name = "mod_Values_Copy"
' @Title: 全活頁簿所有公式轉純數值 (保留格式)
' @Category: closing
' @App: Excel
' @Macro: Save_Values_Copy
' @Summary: 複製另存對外發送版本，避免對方見到內部公式。
' @Covers: vba_xl_05
' @Updated: 2026-12-20
Option Explicit

'==============================================================
' mod_Values_Copy  (covers vba_xl_05)
' Make an "external" copy of the active workbook where every formula
' is replaced by its value (formats kept). The original file is not
' touched.
'   - copy saved next to the original as
'     <name>_VALUES_<yyyymmdd_hhnn>.xlsx  (macros removed)
'   - external links in the copy are broken
'   - protected sheets in the copy are listed (formulas there stay)
' Tip: check for hidden sheets / comments before sending out.
'==============================================================

Public Sub Save_Values_Copy()
    Dim prevScreen As Boolean
    Dim prevEvents As Boolean
    Dim prevAlerts As Boolean
    Dim prevCalc As XlCalculation
    Dim src As Workbook
    Dim cpy As Workbook
    Dim tmpPath As String
    Dim outPath As String
    Dim baseName As String
    Dim ext As String
    Dim ws As Worksheet
    Dim fRng As Range
    Dim area As Range
    Dim nFail As Long
    Dim prot As String
    Dim links As Variant
    Dim i As Long
    Dim c As Range

    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    prevCalc = Application.Calculation

    On Error GoTo ErrHandler

    Set src = ActiveWorkbook
    If Len(src.Path) = 0 Then
        MsgBox "Please save the workbook first.", vbExclamation, "mod_Values_Copy"
        GoTo CleanExit
    End If

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.DisplayAlerts = False
    src.Application.Calculate

    baseName = src.Name
    ext = Mid$(baseName, InStrRev(baseName, "."))
    baseName = Left$(baseName, InStrRev(baseName, ".") - 1)
    tmpPath = src.Path & Application.PathSeparator & "~tmp_" & Format(Now, "yyyymmddhhnnss") & ext
    outPath = src.Path & Application.PathSeparator & baseName & "_VALUES_" & Format(Now, "yyyymmdd_hhnn") & ".xlsx"

    src.SaveCopyAs tmpPath
    Set cpy = Workbooks.Open(Filename:=tmpPath, UpdateLinks:=0)
    Application.Calculation = xlCalculationManual

    For Each ws In cpy.Worksheets
        If ws.ProtectContents Then
            prot = prot & vbCrLf & "  " & ws.Name
        Else
            Set fRng = Nothing
            On Error Resume Next
            Set fRng = ws.UsedRange.SpecialCells(xlCellTypeFormulas)
            On Error GoTo ErrHandler
            If Not fRng Is Nothing Then
                For Each area In fRng.Areas
                    On Error Resume Next
                    area.Value = area.Value
                    If Err.Number <> 0 Then
                        Err.Clear
                        ' array formulas: convert cell by cell via CurrentArray
                        For Each c In area.Cells
                            If c.HasArray Then
                                c.CurrentArray.Value = c.CurrentArray.Value
                            ElseIf c.HasFormula Then
                                c.Value = c.Value
                            End If
                            If Err.Number <> 0 Then nFail = nFail + 1: Err.Clear
                        Next c
                    End If
                    On Error GoTo ErrHandler
                Next area
            End If
        End If
    Next ws

    links = cpy.LinkSources(xlExcelLinks)
    If IsArray(links) Then
        For i = LBound(links) To UBound(links)
            cpy.BreakLink Name:=links(i), Type:=xlLinkTypeExcelLinks
        Next i
    End If

    cpy.SaveAs Filename:=outPath, FileFormat:=xlOpenXMLWorkbook
    cpy.Close SaveChanges:=False
    Set cpy = Nothing
    Kill tmpPath

    MsgBox "Values-only copy saved:" & vbCrLf & outPath & _
           IIf(nFail > 0, vbCrLf & "Cells that could not be converted: " & nFail, "") & _
           IIf(Len(prot) > 0, vbCrLf & "Protected sheets (formulas kept):" & prot, ""), _
           vbInformation, "mod_Values_Copy"

CleanExit:
    On Error Resume Next
    If Not cpy Is Nothing Then cpy.Close SaveChanges:=False
    If Len(tmpPath) > 0 Then
        If Len(Dir(tmpPath)) > 0 Then Kill tmpPath
    End If
    Application.Calculation = prevCalc
    Application.DisplayAlerts = prevAlerts
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "mod_Values_Copy"
    Resume CleanExit
End Sub