Attribute VB_Name = "mod_Export_BatchPDF"
' @Title: 批量匯出每張工作表為獨立 PDF
' @Category: export
' @Summary: 將目前活頁簿所有可見工作表，逐一按 A4 橫向一頁闊設定匯出成 PDF 至指定資料夾，檔名自動附日期。
' @Tags: PDF, Export, 匯出, Batch, 列印
' @Status: ready
' @Updated: 2026-12-20
Option Explicit

Public Sub Export_All_VisibleSheets_To_PDF()
    Dim fd As FileDialog
    Dim outFolder As String
    Dim ws As Worksheet
    Dim pdfPath As String
    Dim exportCount As Long
    Dim prevScreen As Boolean

    Set fd = Application.FileDialog(msoFileDialogFolderPicker)
    fd.Title = "請選擇 PDF 輸出資料夾"
    If fd.Show <> -1 Then Exit Sub

    outFolder = fd.SelectedItems(1)
    If Right$(outFolder, 1) <> "\" Then outFolder = outFolder & "\"

    prevScreen = Application.ScreenUpdating
    Application.ScreenUpdating = False
    On Error GoTo ErrHandler

    exportCount = 0
    For Each ws In ActiveWorkbook.Worksheets
        If ws.Visible = xlSheetVisible And Application.WorksheetFunction.CountA(ws.Cells) > 0 Then
            With ws.PageSetup
                .Orientation = xlLandscape
                .PaperSize = xlPaperA4
                .Zoom = False
                .FitToPagesWide = 1
                .FitToPagesTall = False
            End With

            pdfPath = outFolder & CleanFileName(ws.Name) & "_" & Format$(Date, "yyyymmdd") & ".pdf"
            ws.ExportAsFixedFormat Type:=xlTypePDF, Filename:=pdfPath, Quality:=xlQualityStandard, _
                                   IncludeDocProperties:=True, IgnorePrintAreas:=False, OpenAfterPublish:=False
            exportCount = exportCount + 1
        End If
    Next ws

    MsgBox "匯出完成！共輸出 " & exportCount & " 個 PDF 至：" & vbCrLf & outFolder, vbInformation, "批量匯出 PDF"

CleanExit:
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    MsgBox "匯出 PDF 失敗 (Error " & Err.Number & "): " & Err.Description, vbCritical, "PDF 匯出錯誤"
    Resume CleanExit
End Sub

Private Function CleanFileName(ByVal s As String) As String
    Dim badChars As Variant, ch As Variant
    badChars = Array("\", "/", ":", "*", "?", """", "<", ">", "|")
    For Each ch In badChars
        s = Replace$(s, CStr(ch), "_")
    Next ch
    CleanFileName = s
End Function
