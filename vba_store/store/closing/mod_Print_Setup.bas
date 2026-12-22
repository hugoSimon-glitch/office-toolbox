Attribute VB_Name = "mod_Print_Setup"
' @Title: 一鍵自動設定所有工作表列印邊界
' @Category: closing
' @App: Excel
' @Macro: Setup_Print_All_Sheets
' @Summary: 統一 A4 橫向、頁尾頁碼、重複首行標題及一頁闊。
' @Covers: vba_xl_09
' @Updated: 2026-12-20
Option Explicit

'==============================================================
' mod_Print_Setup  (covers vba_xl_09)
' Apply one print layout to every visible worksheet:
'   A4, landscape, fit to 1 page wide (any number of pages tall),
'   repeat row 1 (TITLE_ROWS) on every page, narrow margins,
'   footer: file name (left), "Page x of y" (centre), date (right),
'   header: sheet name (centre).
' Change the constants to suit. PageSetup is slow in Excel because it
' talks to the printer driver; PrintCommunication is switched off
' while setting and restored afterwards.
'==============================================================

Private Const TITLE_ROWS As String = "$1:$1"
Private Const MARGIN_CM As Double = 1.5
Private Const HEADER_CM As Double = 0.8

Public Sub Setup_Print_All_Sheets()
    Dim prevScreen As Boolean
    Dim prevComm As Boolean
    Dim ws As Worksheet
    Dim n As Long

    prevScreen = Application.ScreenUpdating
    prevComm = Application.PrintCommunication

    On Error GoTo ErrHandler

    Application.ScreenUpdating = False
    Application.PrintCommunication = False

    For Each ws In ActiveWorkbook.Worksheets
        If ws.Visible = xlSheetVisible Then
            With ws.PageSetup
                .PaperSize = xlPaperA4
                .Orientation = xlLandscape
                .Zoom = False
                .FitToPagesWide = 1
                .FitToPagesTall = False
                .PrintTitleRows = TITLE_ROWS
                .LeftMargin = Application.CentimetersToPoints(MARGIN_CM)
                .RightMargin = Application.CentimetersToPoints(MARGIN_CM)
                .TopMargin = Application.CentimetersToPoints(MARGIN_CM)
                .BottomMargin = Application.CentimetersToPoints(MARGIN_CM)
                .HeaderMargin = Application.CentimetersToPoints(HEADER_CM)
                .FooterMargin = Application.CentimetersToPoints(HEADER_CM)
                .CenterHorizontally = True
                .CenterHeader = "&A"
                .LeftFooter = "&8&F"
                .CenterFooter = "Page &P of &N"
                .RightFooter = "&8&D"
            End With
            n = n + 1
        End If
    Next ws

    Application.PrintCommunication = True
    MsgBox "Print layout applied to " & n & " sheet(s).", vbInformation, "mod_Print_Setup"

CleanExit:
    Application.PrintCommunication = prevComm
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    Application.PrintCommunication = True
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "mod_Print_Setup"
    Resume CleanExit
End Sub