Attribute VB_Name = "mod_Mask_Data"
' @Title: 一鍵敏感資料匿名化 (Masking)
' @Covers: vba2_xl_01
' @Summary: 將選定欄位真實名稱替換成 Vendor_001 / Client_001 方便外發或問 AI。
' @Category: cleaning
' @App: Excel
' @Macro: Mask_Selected_Columns
' @Updated: 2026-12-20
Option Explicit

'==============================================================
' Replaces the real values in the selected cells with codes, so a
' file can be sent out or shown to an AI tool. The same real value
' always gets the same code (also across several columns you
' select together). You are asked for the code prefix, e.g.
' Vendor, Client, Staff.
' Works on a COPY: the active sheet is copied into a new workbook
' first and the masking is done there, so your original is never
' changed. The key (real value -> code) is written into a second
' new workbook. Save the key somewhere private and never send it
' with the masked file.
' Only constants are masked; formulas and numbers are left alone
' unless MASK_NUMBERS = True.
'==============================================================

' ---- Settings ----
Private Const MASK_NUMBERS As Boolean = False
Private Const DIGITS As Long = 3

Public Sub Mask_Selected_Columns()
    Dim prevScreen As Boolean
    Dim prevEvents As Boolean
    Dim prevCalc As XlCalculation
    Dim src As Worksheet, ws As Worksheet
    Dim addr As String
    Dim pfx As Variant
    Dim map As Object
    Dim c As Range
    Dim v As String
    Dim keyWb As Workbook
    Dim k As Variant
    Dim r As Long, n As Long

    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevCalc = Application.Calculation
    On Error GoTo ErrHandler

    If TypeName(Selection) <> "Range" Then
        MsgBox "Select the cells or columns to mask first.", vbExclamation, "mod_Mask_Data"
        GoTo CleanExit
    End If
    Set src = ActiveSheet
    If Intersect(Selection, src.UsedRange) Is Nothing Then
        MsgBox "The selection has no data.", vbExclamation, "mod_Mask_Data"
        GoTo CleanExit
    End If
    addr = Intersect(Selection, src.UsedRange).Address
    pfx = Application.InputBox("Code prefix (e.g. Vendor, Client, Staff):", "mod_Mask_Data", "Client", Type:=2)
    If VarType(pfx) = vbBoolean Then GoTo CleanExit
    pfx = Trim$(CStr(pfx))
    If Len(pfx) = 0 Then pfx = "Item"
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    src.Copy
    Set ws = ActiveSheet
    Set map = CreateObject("Scripting.Dictionary")
    map.CompareMode = vbTextCompare
    For Each c In ws.Range(addr).Cells
        If Not c.HasFormula And Not IsEmpty(c.Value) And Not IsError(c.Value) Then
            If MASK_NUMBERS Or Not IsNumeric(c.Value) Then
                v = Trim$(CStr(c.Value))
                If Len(v) > 0 Then
                    If Not map.Exists(v) Then map(v) = pfx & "_" & Format$(map.Count + 1, String$(DIGITS, "0"))
                    c.Value = map(v)
                    n = n + 1
                End If
            End If
        End If
    Next c
    ws.Name = Left$(src.Name & "_masked", 31)

    Set keyWb = Workbooks.Add(xlWBATWorksheet)
    keyWb.Worksheets(1).Name = "Mask_Key"
    keyWb.Worksheets(1).Range("A1:B1").Value = Array("Real value", "Code")
    keyWb.Worksheets(1).Range("A1:B1").Font.Bold = True
    r = 1
    For Each k In map.Keys
        r = r + 1
        keyWb.Worksheets(1).Cells(r, 1).NumberFormat = "@"
        keyWb.Worksheets(1).Cells(r, 1).Value = k
        keyWb.Worksheets(1).Cells(r, 2).Value = map(k)
    Next k
    keyWb.Worksheets(1).Columns("A:B").AutoFit
    ws.Parent.Activate
    MsgBox n & " cell(s) masked with " & map.Count & " code(s) in a NEW workbook." & vbCrLf & _
           "The key is in another new workbook: save it privately and do not send it.", vbInformation, "mod_Mask_Data"

CleanExit:
    Application.Calculation = prevCalc
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "mod_Mask_Data"
    Resume CleanExit
End Sub