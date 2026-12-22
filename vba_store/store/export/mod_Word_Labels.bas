Attribute VB_Name = "mod_Word_Labels"
' @Title: Excel 批量產生 Word 標籤/信封地址
' @Covers: vba2_wd_10
' @Summary: 讀取客戶地址表自動排版並產生可列印 Word 檔。
' @Category: export
' @App: Excel
' @Macro: Build_Address_Labels
' @Updated: 2026-12-20
Option Explicit

'==============================================================
' Runs in EXCEL and drives Word (late binding, no reference needed).
' ActiveSheet, row 1 = header, data from row 2:
'   A = Name, B = Company, C = Address line 1, D = Address line 2,
'   E = District / City, F = Country (blank cells are skipped)
' MODE "LABELS": a new Word document with a label grid,
'   LABEL_COLS across x LABEL_ROWS down per A4 page, each label
'   LABEL_W x LABEL_H cm (defaults fit a common 3 x 8 A4 sheet,
'   70 x 33.9 mm). Change the sizes to match your label paper.
' MODE "ENVELOPE": one DL envelope (220 x 110 mm) per page with the
'   address placed at the right.
' The document is left open in Word for you to check and print.
' Only visible rows are used, so you can filter the list first.
'==============================================================

' ---- Settings ----
Private Const MODE As String = "LABELS"      ' LABELS or ENVELOPE
Private Const LABEL_COLS As Long = 3
Private Const LABEL_ROWS As Long = 8
Private Const LABEL_W As Double = 7#         ' cm
Private Const LABEL_H As Double = 3.39       ' cm
Private Const TOP_MARGIN As Double = 1.29    ' cm
Private Const SIDE_MARGIN As Double = 0.4    ' cm
Private Const FONT_NAME As String = "Arial"
Private Const FONT_SIZE As Double = 10
' Word constants (late binding)
Private Const wdPageBreak As Long = 7
Private Const wdCollapseEnd As Long = 0
Private Const wdCellAlignVerticalCenter As Long = 1
Private Const wdRowHeightExactly As Long = 2

Public Sub Build_Address_Labels()
    Dim prevScreen As Boolean
    Dim ws As Worksheet
    Dim lastRow As Long, r As Long, i As Long, n As Long
    Dim addrs As Collection
    Dim wd As Object, doc As Object, tbl As Object
    Dim cellText As String
    Dim perPage As Long, nTables As Long, t As Long, k As Long

    prevScreen = Application.ScreenUpdating
    On Error GoTo ErrHandler
    Set ws = ActiveSheet
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    Set addrs = New Collection
    For r = 2 To lastRow
        If Not ws.Rows(r).Hidden Then
            cellText = JoinLines(ws, r)
            If Len(cellText) > 0 Then addrs.Add cellText
        End If
    Next r
    If addrs.Count = 0 Then
        MsgBox "No addresses found (row 2 down, columns A to F).", vbExclamation, "mod_Word_Labels"
        GoTo CleanExit
    End If
    Set wd = CreateObject("Word.Application")
    Set doc = wd.Documents.Add
    doc.Content.Font.Name = FONT_NAME
    doc.Content.Font.Size = FONT_SIZE

    If UCase$(MODE) = "ENVELOPE" Then
        With doc.PageSetup
            .PageWidth = wd.CentimetersToPoints(22)
            .PageHeight = wd.CentimetersToPoints(11)
            .TopMargin = wd.CentimetersToPoints(5)
            .LeftMargin = wd.CentimetersToPoints(10)
            .RightMargin = wd.CentimetersToPoints(1)
            .BottomMargin = wd.CentimetersToPoints(1)
        End With
        For i = 1 To addrs.Count
            doc.Content.InsertAfter addrs(i)
            If i < addrs.Count Then AddPageBreak doc
        Next i
        n = addrs.Count
    Else
        With doc.PageSetup
            .TopMargin = wd.CentimetersToPoints(TOP_MARGIN)
            .BottomMargin = wd.CentimetersToPoints(0.5)
            .LeftMargin = wd.CentimetersToPoints(SIDE_MARGIN)
            .RightMargin = wd.CentimetersToPoints(SIDE_MARGIN)
        End With
        perPage = LABEL_COLS * LABEL_ROWS
        nTables = (addrs.Count + perPage - 1) \ perPage
        k = 0
        For t = 1 To nTables
            Set tbl = doc.Tables.Add(doc.Paragraphs(doc.Paragraphs.Count).Range, LABEL_ROWS, LABEL_COLS)
            tbl.Borders.Enable = False
            tbl.Rows.HeightRule = wdRowHeightExactly
            tbl.Rows.Height = wd.CentimetersToPoints(LABEL_H)
            tbl.Columns.Width = wd.CentimetersToPoints(LABEL_W)
            tbl.Range.Cells.VerticalAlignment = wdCellAlignVerticalCenter
            tbl.LeftPadding = wd.CentimetersToPoints(0.3)
            For i = 1 To perPage
                k = k + 1
                If k > addrs.Count Then Exit For
                tbl.Cell((i - 1) \ LABEL_COLS + 1, (i - 1) Mod LABEL_COLS + 1).Range.Text = addrs(k)
                n = n + 1
            Next i
            If t < nTables Then AddPageBreak doc
        Next t
    End If
    wd.Visible = True
    wd.Activate
    MsgBox n & " address(es) placed in a new Word document. Check alignment with a test print on plain paper first.", _
           vbInformation, "mod_Word_Labels"

CleanExit:
    Application.ScreenUpdating = prevScreen
    Set tbl = Nothing
    Set doc = Nothing
    Set wd = Nothing
    Exit Sub

ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "mod_Word_Labels"
    If Not wd Is Nothing Then wd.Visible = True
    Resume CleanExit
End Sub

Private Sub AddPageBreak(ByVal doc As Object)
    Dim rg As Object
    Set rg = doc.Content
    rg.Collapse wdCollapseEnd
    rg.InsertBreak wdPageBreak
End Sub

Private Function JoinLines(ByVal ws As Worksheet, ByVal r As Long) As String
    Dim c As Long, s As String, v As String
    For c = 1 To 6
        v = Trim$(CStr(ws.Cells(r, c).Value))
        If Len(v) > 0 Then s = s & IIf(Len(s) > 0, vbCr, "") & v
    Next c
    JoinLines = s
End Function