Attribute VB_Name = "mod_Picture_Markup"
' @Title: 截圖重點箭嘴與編號標註
' @Covers: n300_vba_044
' @Summary: 喺選取截圖上加紅框、箭嘴同順序編號，統一樣式並同圖片組合，方便指出問題位置。
' @Category: files
' @App: Excel
' @Macro: Mark_Picture / Group_Markup / Clear_Markup
' @Tags: UAT, 執行與證據
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Click a screenshot on the sheet, then run Mark_Picture. A red box, an
' arrow and the next number are placed on it. Drag them to the right
' spot, then select the picture and run Group_Markup to join them so
' they move together. Clear_Markup removes the marks of the sheet.
'==============================================================

' ---- Settings ----
Private Const CLR_MARK As Long = 255 ' red

Private Const MOD_NAME As String = "mod_Picture_Markup"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Mark_Picture()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Mark_Picture

CleanExit:
    Application.DisplayAlerts = prevAlerts
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    If Err.Number = USER_STOP Then
        If Len(Err.Description) > 0 Then MsgBox Err.Description, vbExclamation, MOD_NAME
    Else
        MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, MOD_NAME
    End If
    Resume CleanExit
End Sub

Private Sub Run_Mark_Picture()
    Dim ws As Worksheet, p As Shape, s As Shape, n As Long, x As Double, y As Double, a As String
    Set ws = ActiveSheet
    Set p = Pic()
    For Each s In ws.Shapes
        If s.Name Like "MK_*_box" And s.AlternativeText = p.Name Then n = n + 1
    Next s
    n = n + 1
    a = "MK_" & p.ID & "_" & n
    x = p.Left + p.Width * 0.35 + (n - 1) * 12
    y = p.Top + p.Height * 0.35 + (n - 1) * 12
    Set s = ws.Shapes.AddShape(msoShapeRectangle, x, y, p.Width * 0.3, p.Height * 0.2)
    s.Fill.Visible = msoFalse
    s.Line.ForeColor.RGB = CLR_MARK
    s.Line.Weight = 2.25
    s.Name = a & "_box"
    s.AlternativeText = p.Name
    Set s = ws.Shapes.AddConnector(msoConnectorStraight, x - 30, y - 24, x, y)
    s.Line.ForeColor.RGB = CLR_MARK
    s.Line.Weight = 2.25
    s.Line.EndArrowheadStyle = msoArrowheadTriangle
    s.Name = a & "_arrow"
    s.AlternativeText = p.Name
    Set s = ws.Shapes.AddShape(msoShapeOval, x - 46, y - 40, 20, 20)
    s.Fill.ForeColor.RGB = CLR_MARK
    s.Line.Visible = msoFalse
    With s.TextFrame2
        .MarginLeft = 0
        .MarginRight = 0
        .MarginTop = 0
        .MarginBottom = 0
        .VerticalAnchor = msoAnchorMiddle
        .TextRange.Text = CStr(n)
        .TextRange.ParagraphFormat.Alignment = msoAlignCenter
        .TextRange.Font.Size = 11
        .TextRange.Font.Bold = msoTrue
        .TextRange.Font.Fill.ForeColor.RGB = vbWhite
    End With
    s.Name = a & "_no"
    s.AlternativeText = p.Name
End Sub

Public Sub Group_Markup()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Group_Markup

CleanExit:
    Application.DisplayAlerts = prevAlerts
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    If Err.Number = USER_STOP Then
        If Len(Err.Description) > 0 Then MsgBox Err.Description, vbExclamation, MOD_NAME
    Else
        MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, MOD_NAME
    End If
    Resume CleanExit
End Sub

Private Sub Run_Group_Markup()
    Dim ws As Worksheet, p As Shape, s As Shape, a() As Variant, n As Long, g_ As Shape
    Set ws = ActiveSheet
    Set p = Pic()
    ReDim a(0 To 0)
    a(0) = p.Name
    For Each s In ws.Shapes
        If s.Name Like "MK_*" And s.AlternativeText = p.Name Then
            n = n + 1
            ReDim Preserve a(0 To n)
            a(n) = s.Name
        End If
    Next s
    If n = 0 Then Fail "This picture has no marks yet."
    Set g_ = ws.Shapes.Range(a).Group
    g_.Name = Left$("Marked " & a(0), 60)
End Sub

Public Sub Clear_Markup()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Clear_Markup

CleanExit:
    Application.DisplayAlerts = prevAlerts
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    If Err.Number = USER_STOP Then
        If Len(Err.Description) > 0 Then MsgBox Err.Description, vbExclamation, MOD_NAME
    Else
        MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, MOD_NAME
    End If
    Resume CleanExit
End Sub

Private Sub Run_Clear_Markup()
    Dim i As Long, n As Long
    For i = ActiveSheet.Shapes.Count To 1 Step -1
        If ActiveSheet.Shapes(i).Name Like "MK_*" Then
            ActiveSheet.Shapes(i).Delete
            n = n + 1
        End If
    Next i
    Say n & " mark(s) removed. Marks already grouped with a picture are kept."
End Sub

Private Function Pic() As Shape
    If TypeName(Selection) = "Range" Then Fail "Click a picture first."
    Set Pic = Selection.ShapeRange(1)
    If Pic.Type <> msoPicture And Pic.Type <> msoLinkedPicture Then Fail "Click the picture itself, not a mark."
End Function

' ---- Shared helpers ----

Private Sub Fail(ByVal msg As String)
    Err.Raise USER_STOP, MOD_NAME, msg
End Sub

Private Sub Say(ByVal msg As String)
    MsgBox msg, vbInformation, MOD_NAME
End Sub
