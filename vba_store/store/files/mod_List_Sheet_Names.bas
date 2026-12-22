Attribute VB_Name = "mod_List_Sheet_Names"
' @Title: 一鍵複製所有工作表名稱到清單
' @Covers: vba2_xl_13
' @Summary: 快速列出活頁簿全部 Sheet 名稱與可見狀態。
' @Category: files
' @App: Excel
' @Macro: List_All_Sheets
' @Updated: 2026-12-20
Option Explicit

'==============================================================
' Writes a list of all sheets in the active workbook to a new sheet
' "Sheet_List" (placed first): No., Sheet Name (clickable for
' visible worksheets), Type (Worksheet / Chart), Visible
' (Visible / Hidden / Very Hidden), Used Range, Tab Colour.
' Useful before sending a workbook out (to spot hidden sheets) and
' as a contents page.
'==============================================================

' ---- Settings ----
Private Const SH_OUT As String = "Sheet_List"

Public Sub List_All_Sheets()
    Dim prevScreen As Boolean
    Dim prevEvents As Boolean
    Dim ws As Worksheet
    Dim sh As Object
    Dim r As Long, nHidden As Long
    Dim vis As String

    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False

    On Error Resume Next
    Set ws = ActiveWorkbook.Worksheets(SH_OUT)
    On Error GoTo ErrHandler
    If ws Is Nothing Then
        Set ws = ActiveWorkbook.Worksheets.Add(Before:=ActiveWorkbook.Sheets(1))
        ws.Name = SH_OUT
    End If
    ws.Cells.Clear
    ws.Range("A1:F1").Value = Array("No.", "Sheet Name", "Type", "Visible", "Used Range", "Tab Colour")
    ws.Range("A1:F1").Font.Bold = True
    r = 1
    For Each sh In ActiveWorkbook.Sheets
        If sh.Name <> SH_OUT Then
            r = r + 1
            ws.Cells(r, 1).Value = r - 1
            Select Case sh.Visible
                Case xlSheetVisible: vis = "Visible"
                Case xlSheetHidden: vis = "Hidden"
                Case Else: vis = "Very Hidden"
            End Select
            If vis <> "Visible" Then nHidden = nHidden + 1
            If TypeName(sh) = "Worksheet" And vis = "Visible" Then
                ws.Hyperlinks.Add Anchor:=ws.Cells(r, 2), Address:="", _
                    SubAddress:="'" & Replace(sh.Name, "'", "''") & "'!A1", TextToDisplay:=sh.Name
            Else
                ws.Cells(r, 2).NumberFormat = "@"
                ws.Cells(r, 2).Value = sh.Name
            End If
            ws.Cells(r, 3).Value = IIf(TypeName(sh) = "Worksheet", "Worksheet", TypeName(sh))
            ws.Cells(r, 4).Value = vis
            If TypeName(sh) = "Worksheet" Then ws.Cells(r, 5).Value = sh.UsedRange.Address(False, False)
            If sh.Tab.ColorIndex <> xlColorIndexNone Then ws.Cells(r, 6).Interior.Color = sh.Tab.Color
            If vis <> "Visible" Then ws.Cells(r, 4).Font.Color = RGB(192, 0, 0)
        End If
    Next sh
    ws.Columns("A:F").AutoFit
    ws.Activate
    MsgBox (r - 1) & " sheet(s) listed, " & nHidden & " hidden.", vbInformation, "mod_List_Sheet_Names"

CleanExit:
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "mod_List_Sheet_Names"
    Resume CleanExit
End Sub