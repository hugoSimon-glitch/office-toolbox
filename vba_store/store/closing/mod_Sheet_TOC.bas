Attribute VB_Name = "mod_Sheet_TOC"
' @Title: 一鍵建立目錄工作表 (Sheet TOC 超連結)
' @Category: closing
' @App: Excel
' @Macro: Build_Sheet_TOC
' @Summary: 掃描活頁簿所有工作表，生成可點擊跳轉嘅目錄頁。
' @Covers: vba_xl_03
' @Updated: 2026-12-20
Option Explicit

'==============================================================
' mod_Sheet_TOC  (covers vba_xl_03)
' Build a clickable table of contents as the first sheet.
'   Sheet "TOC": No., Sheet name (hyperlink), Visible?, Cell A1 text
'   Hidden sheets are listed but not linked.
'   Each linked sheet gets a "<< TOC" link in cell BACK_LINK_CELL
'   if that cell is empty (set ADD_BACK_LINKS = False to skip).
' Run again any time to refresh.
'==============================================================

Private Const SH_TOC As String = "TOC"
Private Const ADD_BACK_LINKS As Boolean = True
Private Const BACK_LINK_CELL As String = "A1"

Public Sub Build_Sheet_TOC()
    Dim prevScreen As Boolean
    Dim prevEvents As Boolean
    Dim wb As Workbook
    Dim toc As Worksheet
    Dim ws As Object
    Dim r As Long
    Dim n As Long

    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents

    On Error GoTo ErrHandler

    Set wb = ActiveWorkbook
    Application.ScreenUpdating = False
    Application.EnableEvents = False

    On Error Resume Next
    Set toc = wb.Worksheets(SH_TOC)
    On Error GoTo ErrHandler
    If toc Is Nothing Then
        Set toc = wb.Worksheets.Add(Before:=wb.Sheets(1))
        toc.Name = SH_TOC
    Else
        toc.Move Before:=wb.Sheets(1)
        toc.Cells.Clear
        toc.Hyperlinks.Delete
    End If

    toc.Range("A1").Value = "Contents - " & wb.Name
    toc.Range("A1").Font.Bold = True
    toc.Range("A1").Font.Size = 14
    toc.Range("A3:D3").Value = Array("No.", "Sheet", "Visible", "A1 text")
    toc.Range("A3:D3").Font.Bold = True
    r = 3

    For Each ws In wb.Sheets
        If ws.Name <> SH_TOC Then
            r = r + 1
            n = n + 1
            toc.Cells(r, 1).Value = n
            If ws.Visible = xlSheetVisible Then
                toc.Hyperlinks.Add Anchor:=toc.Cells(r, 2), Address:="", _
                    SubAddress:="'" & Replace(ws.Name, "'", "''") & "'!A1", TextToDisplay:=ws.Name
                toc.Cells(r, 3).Value = "Yes"
                If ADD_BACK_LINKS And TypeName(ws) = "Worksheet" Then AddBackLink ws
            Else
                toc.Cells(r, 2).Value = ws.Name
                toc.Cells(r, 3).Value = "Hidden"
            End If
            If TypeName(ws) = "Worksheet" Then
                If Not IsError(ws.Range("A1").Value) Then toc.Cells(r, 4).Value = "'" & Left$(CStr(ws.Range("A1").Value), 80)
            End If
        End If
    Next ws

    toc.Columns("A:D").AutoFit
    toc.Activate
    toc.Range("A1").Select
    MsgBox n & " sheet(s) listed in " & SH_TOC & ".", vbInformation, "mod_Sheet_TOC"

CleanExit:
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "mod_Sheet_TOC"
    Resume CleanExit
End Sub

Private Sub AddBackLink(ByVal ws As Worksheet)
    Dim c As Range
    Set c = ws.Range(BACK_LINK_CELL)
    If IsEmpty(c.Value) And Not c.HasFormula Then
        ws.Hyperlinks.Add Anchor:=c, Address:="", SubAddress:="'" & SH_TOC & "'!A1", TextToDisplay:="<< TOC"
    End If
End Sub