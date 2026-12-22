Attribute VB_Name = "mod_Resize_Pictures"
' @Title: 批量調整資料夾 Excel 所有圖片大小
' @Category: closing
' @App: Excel
' @Macro: Resize_Pictures_ActiveWorkbook / Resize_Pictures_InFolder
' @Summary: 將貼入表格嘅收據縮圖統一等比縮放對齊儲存格。
' @Covers: vba_xl_15
' @Updated: 2026-12-20
Option Explicit

'==============================================================
' mod_Resize_Pictures  (covers vba_xl_15)
' Resize pasted pictures (e.g. receipt thumbnails) to a uniform size,
' keep proportions, and snap each one to its top-left cell.
'   Resize_Pictures_ActiveWorkbook : every picture on every sheet
'   Resize_Pictures_InFolder       : every .xlsx / .xlsm in a folder
'                                    (opened, resized, saved, closed)
' Mode (FIT_TO_CELL):
'   True  -> picture is scaled to fit inside the cell it starts in
'            (minus PAD_PT on each side); set row heights / column
'            widths first if you want bigger thumbnails.
'   False -> every picture gets height TARGET_HEIGHT_PT (width follows).
' Pictures are also set to "move and size with cells".
'==============================================================

Private Const FIT_TO_CELL As Boolean = True
Private Const TARGET_HEIGHT_PT As Double = 120
Private Const PAD_PT As Double = 2

Public Sub Resize_Pictures_ActiveWorkbook()
    Dim prevScreen As Boolean
    Dim n As Long

    prevScreen = Application.ScreenUpdating
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    n = ResizeInWorkbook(ActiveWorkbook)
    MsgBox n & " picture(s) resized.", vbInformation, "mod_Resize_Pictures"

CleanExit:
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "mod_Resize_Pictures"
    Resume CleanExit
End Sub

Public Sub Resize_Pictures_InFolder()
    Dim prevScreen As Boolean
    Dim prevEvents As Boolean
    Dim prevAlerts As Boolean
    Dim folder As String
    Dim f As String
    Dim wb As Workbook
    Dim nFiles As Long
    Dim nPics As Long
    Dim files As Collection
    Dim item As Variant

    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts

    On Error GoTo ErrHandler

    With Application.FileDialog(msoFileDialogFolderPicker)
        .Title = "Choose the folder with the Excel files"
        If .Show <> -1 Then GoTo CleanExit
        folder = .SelectedItems(1)
    End With
    If MsgBox("Resize pictures in every Excel file in" & vbCrLf & folder & vbCrLf & _
              "and SAVE them? Keep a backup.", vbOKCancel + vbQuestion, "mod_Resize_Pictures") <> vbOK Then GoTo CleanExit

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.DisplayAlerts = False

    ' collect names first: Dir() must not be mixed with opening files
    Set files = New Collection
    f = Dir(folder & Application.PathSeparator & "*.xls*")
    Do While Len(f) > 0
        If LCase$(Right$(f, 5)) = ".xlsx" Or LCase$(Right$(f, 5)) = ".xlsm" Then
            If Left$(f, 2) <> "~$" And Not IsOpenWorkbook(f) Then files.Add f
        End If
        f = Dir()
    Loop

    For Each item In files
        Set wb = Workbooks.Open(folder & Application.PathSeparator & item, UpdateLinks:=0)
        nPics = nPics + ResizeInWorkbook(wb)
        wb.Close SaveChanges:=True
        Set wb = Nothing
        nFiles = nFiles + 1
    Next item

    MsgBox nFiles & " file(s) processed, " & nPics & " picture(s) resized.", vbInformation, "mod_Resize_Pictures"

CleanExit:
    On Error Resume Next
    If Not wb Is Nothing Then wb.Close SaveChanges:=False
    Application.DisplayAlerts = prevAlerts
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "mod_Resize_Pictures"
    Resume CleanExit
End Sub

Private Function ResizeInWorkbook(ByVal wb As Workbook) As Long
    Dim ws As Worksheet
    Dim shp As Shape
    Dim n As Long
    For Each ws In wb.Worksheets
        If Not ws.ProtectContents Then
            For Each shp In ws.Shapes
                If shp.Type = msoPicture Or shp.Type = msoLinkedPicture Then
                    FitPicture shp
                    n = n + 1
                End If
            Next shp
        End If
    Next ws
    ResizeInWorkbook = n
End Function

Private Sub FitPicture(ByVal shp As Shape)
    Dim c As Range
    Dim maxW As Double
    Dim maxH As Double
    Dim ratio As Double

    Set c = shp.TopLeftCell
    shp.LockAspectRatio = msoTrue
    If shp.Height <= 0 Then Exit Sub
    ratio = shp.Width / shp.Height

    If FIT_TO_CELL Then
        maxW = c.Width - 2 * PAD_PT
        maxH = c.Height - 2 * PAD_PT
        If maxW < 5 Or maxH < 5 Then Exit Sub
        If maxW / maxH > ratio Then
            shp.Height = maxH          ' height is the limit
        Else
            shp.Width = maxW           ' width is the limit
        End If
    Else
        shp.Height = TARGET_HEIGHT_PT
    End If

    shp.Top = c.Top + PAD_PT
    shp.Left = c.Left + PAD_PT
    shp.Placement = xlMoveAndSize
End Sub

' Skip files that are already open (including the one holding this macro).
Private Function IsOpenWorkbook(ByVal fileName As String) As Boolean
    Dim wb As Workbook
    For Each wb In Workbooks
        If StrComp(wb.Name, fileName, vbTextCompare) = 0 Then
            IsOpenWorkbook = True
            Exit Function
        End If
    Next wb
End Function