Attribute VB_Name = "mod_Picture_Resize_Center"
' @Title: Word 文件內所有圖片統一設寬度並置中
' @Covers: vba2_wd_02
' @Summary: 一鍵調整長報告內幾十張截圖大細與置中對齊。
' @Category: export
' @App: Word
' @Macro: Resize_All_Pictures
' @Updated: 2026-12-20
Option Explicit

'==============================================================
' Run in the Word document. Every in-line picture (the normal
' kind, "In Line with Text") is resized to PIC_WIDTH_CM wide
' with its proportions kept, and its paragraph is centred.
' Pictures narrower than MIN_WIDTH_CM (icons, logos, signatures)
' are left as they are. Pictures inside tables are skipped unless
' INCLUDE_TABLES = True. Floating pictures are converted to in-line
' only when CONVERT_FLOATING = True.
' If the chosen width is wider than the text area, the text width
' is used instead.
'==============================================================

' ---- Settings ----
Private Const PIC_WIDTH_CM As Double = 15
Private Const MIN_WIDTH_CM As Double = 3
Private Const INCLUDE_TABLES As Boolean = False
Private Const CONVERT_FLOATING As Boolean = False

Public Sub Resize_All_Pictures()
    Dim prevScreen As Boolean
    Dim doc As Document
    Dim ish As InlineShape
    Dim shp As Shape
    Dim i As Long, n As Long
    Dim target As Single, textW As Single, ratio As Single

    prevScreen = Application.ScreenUpdating
    On Error GoTo ErrHandler
    Set doc = ActiveDocument
    Application.ScreenUpdating = False
    If CONVERT_FLOATING Then
        For i = doc.Shapes.Count To 1 Step -1
            Set shp = doc.Shapes(i)
            If shp.Type = msoPicture Or shp.Type = msoLinkedPicture Then shp.ConvertToInlineShape
        Next i
    End If
    For Each ish In doc.InlineShapes
        If ish.Type = wdInlineShapePicture Or ish.Type = wdInlineShapeLinkedPicture Then
            If INCLUDE_TABLES Or Not ish.Range.Information(wdWithInTable) Then
                If ish.Width >= CentimetersToPoints(MIN_WIDTH_CM) Then
                    With ish.Range.Sections(1).PageSetup
                        textW = .PageWidth - .LeftMargin - .RightMargin
                    End With
                    target = CentimetersToPoints(PIC_WIDTH_CM)
                    If target > textW Then target = textW
                    ratio = ish.Height / ish.Width
                    ish.LockAspectRatio = msoTrue
                    ish.Width = target
                    ish.Height = target * ratio
                    ish.Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
                    n = n + 1
                End If
            End If
        End If
    Next ish
    MsgBox n & " picture(s) resized to " & PIC_WIDTH_CM & " cm and centred.", vbInformation, "mod_Picture_Resize_Center"

CleanExit:
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "mod_Picture_Resize_Center"
    Resume CleanExit
End Sub