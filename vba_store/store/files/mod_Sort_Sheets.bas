Attribute VB_Name = "mod_Sort_Sheets"
' @Title: 工作表按字母或指定清單重新排序
' @Covers: vba2_xl_06
' @Summary: 快速整理有幾十張分頁嘅月結活頁簿。
' @Category: files
' @App: Excel
' @Macro: Sort_Sheets_AZ / Sort_Sheets_By_List
' @Updated: 2026-12-20
Option Explicit

'==============================================================
' Sort_Sheets_AZ: puts all sheets in A-Z order (numbers in names
'   are compared as numbers, so "Sheet 2" comes before "Sheet 10").
'   Sheets named in KEEP_FIRST stay at the front in that order.
' Sort_Sheets_By_List: order from sheet "Sheet_Order", column A
'   (one sheet name per row, from A1). Sheets not in the list go
'   to the end in their current order. "Sheet_Order" itself goes
'   last. The workbook structure must not be protected.
'==============================================================

' ---- Settings ----
Private Const KEEP_FIRST As String = "Cover,Contents,Summary,TOC"
Private Const SH_LIST As String = "Sheet_Order"

Public Sub Sort_Sheets_AZ()
    Dim names() As String
    Dim i As Long, j As Long, n As Long
    Dim t As String
    Dim front As Variant, f As Variant
    Dim order As Collection
    n = ActiveWorkbook.Sheets.Count
    ReDim names(1 To n)
    For i = 1 To n
        names(i) = ActiveWorkbook.Sheets(i).Name
    Next i
    For i = 1 To n - 1
        For j = i + 1 To n
            If NaturalLess(names(j), names(i)) Then
                t = names(i): names(i) = names(j): names(j) = t
            End If
        Next j
    Next i
    Set order = New Collection
    front = Split(KEEP_FIRST, ",")
    For Each f In front
        For i = 1 To n
            If StrComp(names(i), Trim$(f), vbTextCompare) = 0 Then order.Add names(i)
        Next i
    Next f
    For i = 1 To n
        If Not InColl(order, names(i)) Then order.Add names(i)
    Next i
    ApplyOrder order
End Sub

Public Sub Sort_Sheets_By_List()
    Dim ws As Worksheet
    Dim order As Collection
    Dim lastRow As Long, i As Long
    Dim nm As String
    On Error Resume Next
    Set ws = ActiveWorkbook.Worksheets(SH_LIST)
    On Error GoTo 0
    If ws Is Nothing Then
        MsgBox "Add a sheet '" & SH_LIST & "' with the sheet names in column A.", vbExclamation, "mod_Sort_Sheets"
        Exit Sub
    End If
    Set order = New Collection
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    For i = 1 To lastRow
        nm = Trim$(CStr(ws.Cells(i, 1).Value))
        If Len(nm) > 0 And SheetExists(nm) And Not InColl(order, nm) Then order.Add nm
    Next i
    For i = 1 To ActiveWorkbook.Sheets.Count
        nm = ActiveWorkbook.Sheets(i).Name
        If Not InColl(order, nm) And nm <> SH_LIST Then order.Add nm
    Next i
    order.Add SH_LIST
    ApplyOrder order
End Sub

Private Sub ApplyOrder(ByVal order As Collection)
    Dim prevScreen As Boolean
    Dim i As Long
    Dim activeName As String
    prevScreen = Application.ScreenUpdating
    On Error GoTo ErrHandler
    If ActiveWorkbook.ProtectStructure Then
        MsgBox "The workbook structure is protected. Unprotect it first (Review > Protect Workbook).", vbExclamation, "mod_Sort_Sheets"
        GoTo CleanExit
    End If
    activeName = ActiveSheet.Name
    Application.ScreenUpdating = False
    For i = order.Count To 1 Step -1
        ActiveWorkbook.Sheets(order(i)).Move Before:=ActiveWorkbook.Sheets(1)
    Next i
    ActiveWorkbook.Sheets(activeName).Activate
    MsgBox order.Count & " sheet(s) put in order.", vbInformation, "mod_Sort_Sheets"
CleanExit:
    Application.ScreenUpdating = prevScreen
    Exit Sub
ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "mod_Sort_Sheets"
    Resume CleanExit
End Sub

Private Function NaturalLess(ByVal a As String, ByVal b As String) As Boolean
    NaturalLess = (PadNums(LCase$(a)) < PadNums(LCase$(b)))
End Function

Private Function PadNums(ByVal s As String) As String
    Dim i As Long, ch As String, num As String, out As String
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If ch Like "#" Then
            num = num & ch
        Else
            If Len(num) > 0 Then out = out & Right$(String$(10, "0") & num, 10): num = ""
            out = out & ch
        End If
    Next i
    If Len(num) > 0 Then out = out & Right$(String$(10, "0") & num, 10)
    PadNums = out
End Function

Private Function InColl(ByVal c As Collection, ByVal s As String) As Boolean
    Dim v As Variant
    For Each v In c
        If StrComp(CStr(v), s, vbTextCompare) = 0 Then
            InColl = True
            Exit Function
        End If
    Next v
End Function

Private Function SheetExists(ByVal nm As String) As Boolean
    Dim sh As Object
    On Error Resume Next
    Set sh = ActiveWorkbook.Sheets(nm)
    On Error GoTo 0
    SheetExists = Not sh Is Nothing
End Function