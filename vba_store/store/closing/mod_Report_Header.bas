Attribute VB_Name = "mod_Report_Header"
' @Title: 一鍵建立標準會計表頭範本
' @Covers: vba2_xl_08
' @Summary: 自動寫入公司名稱、報表標題、期間同單位 (HKD)。
' @Category: closing
' @App: Excel
' @Macro: Insert_Report_Header
' @Updated: 2026-12-20
Option Explicit

'==============================================================
' Inserts 5 rows at the top of the active sheet:
'   Row 1  Company name           (bold, 14 pt)
'   Row 2  Report title           (bold)
'   Row 3  Period, e.g. "For the year ended 31 December 2026"
'   Row 4  "(Expressed in Hong Kong dollars)" / unit text
'   Row 5  blank
' You are asked for the title (default = sheet name) and the
' period. COMPANY_NAME below is the default company name.
' If row 1 already holds the same company name, the old header is
' replaced instead of adding a second one. Header rows are also set
' to print at the top of every page.
'==============================================================

' ---- Settings ----
Private Const COMPANY_NAME As String = "ABC Limited"
Private Const UNIT_TEXT As String = "(Expressed in Hong Kong dollars)"
Private Const HEADER_ROWS As Long = 5

Public Sub Insert_Report_Header()
    Dim prevScreen As Boolean
    Dim prevEvents As Boolean
    Dim ws As Worksheet
    Dim co As Variant, ttl As Variant, per As Variant

    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    On Error GoTo ErrHandler

    Set ws = ActiveSheet
    co = Application.InputBox("Company name:", "Report header", COMPANY_NAME, Type:=2)
    If VarType(co) = vbBoolean Then GoTo CleanExit
    ttl = Application.InputBox("Report title:", "Report header", ws.Name, Type:=2)
    If VarType(ttl) = vbBoolean Then GoTo CleanExit
    per = Application.InputBox("Period:", "Report header", "For the year ended 31 December " & Year(Date), Type:=2)
    If VarType(per) = vbBoolean Then GoTo CleanExit
    Application.ScreenUpdating = False
    Application.EnableEvents = False

    If StrComp(Trim$(CStr(ws.Range("A1").Value)), Trim$(CStr(co)), vbTextCompare) <> 0 Then
        ws.Rows("1:" & HEADER_ROWS).Insert Shift:=xlDown
    End If
    ws.Range("A1:A" & HEADER_ROWS).EntireRow.ClearFormats
    ws.Range("A1").Value = co
    ws.Range("A2").Value = ttl
    ws.Range("A3").Value = per
    ws.Range("A4").Value = UNIT_TEXT
    ws.Range("A5").ClearContents
    ws.Range("A1").Font.Size = 14
    ws.Range("A1:A2").Font.Bold = True
    ws.Range("A4").Font.Italic = True
    ws.PageSetup.PrintTitleRows = "$1:$" & HEADER_ROWS + 1
    ws.Range("A1").Select

CleanExit:
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "mod_Report_Header"
    Resume CleanExit
End Sub