Attribute VB_Name = "mod_Vendor_Bank_Change"
' @Title: 供應商銀行戶口變更風險比對
' @Category: closing
' @App: Excel
' @Macro: Compare_Vendor_Banks
' @Summary: 比較新舊 Vendor Master 戶口號碼，高亮變更記錄。
' @Covers: vba_acc_20
' @Updated: 2026-12-20
Option Explicit

'==============================================================
' mod_Vendor_Bank_Change  (covers vba_acc_20)
' Compare an old and a new Vendor Master and list every change of
' bank account (a common payment-fraud risk).
'   Sheets "Vendor_Old" and "Vendor_New", row 1 = header, from row 2:
'   col A = Vendor code, col B = Vendor name,
'   col C = Bank name / code, col D = Account number
' Account numbers are compared after removing spaces, "-" and "."
' Output sheet "Bank_Changes": Vendor code, name, old bank, old a/c,
'   new bank, new a/c, Change type (BANK CHANGED / NEW VENDOR /
'   REMOVED). Changed rows on Vendor_New are coloured red.
' Please call the vendor on a number you already hold (not the one
' in the change request) before paying a changed account.
'==============================================================

Private Const SH_OLD As String = "Vendor_Old"
Private Const SH_NEW As String = "Vendor_New"
Private Const SH_OUT As String = "Bank_Changes"
Private Const FIRST_ROW As Long = 2
Private Const CLR_BAD As Long = 13551615
Private Const CLR_NEW As Long = 10284031

Public Sub Compare_Vendor_Banks()
    Dim prevScreen As Boolean
    Dim prevEvents As Boolean
    Dim prevCalc As XlCalculation
    Dim wb As Workbook
    Dim wsOld As Worksheet
    Dim wsNew As Worksheet
    Dim wsO As Worksheet
    Dim oldD As Object
    Dim newD As Object
    Dim lastRow As Long
    Dim r As Long
    Dim code As String
    Dim k As Variant
    Dim o As Variant
    Dim n As Variant
    Dim outRow As Long
    Dim nChg As Long
    Dim nNew As Long
    Dim nGone As Long

    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevCalc = Application.Calculation

    On Error GoTo ErrHandler

    Set wb = ActiveWorkbook
    Set wsOld = wb.Worksheets(SH_OLD)
    Set wsNew = wb.Worksheets(SH_NEW)

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    Set oldD = LoadMaster(wsOld)
    Set newD = LoadMaster(wsNew)

    Set wsO = GetOrCreateSheet(wb, SH_OUT)
    wsO.Cells.Clear
    wsO.Range("A1:G1").Value = Array("Vendor code", "Vendor name", "Old bank", "Old account", "New bank", "New account", "Change type")
    wsO.Range("A1:G1").Font.Bold = True
    wsO.Columns("A:G").NumberFormat = "@"
    outRow = 1

    lastRow = wsNew.Cells(wsNew.Rows.Count, 1).End(xlUp).Row
    wsNew.Range(wsNew.Cells(FIRST_ROW, 1), wsNew.Cells(Application.Max(lastRow, FIRST_ROW), 4)).Interior.Pattern = xlNone

    For Each k In newD.Keys
        n = newD(k)
        If oldD.Exists(k) Then
            o = oldD(k)
            If NormAcct(o(2)) <> NormAcct(n(2)) Or NormAcct(o(1)) <> NormAcct(n(1)) Then
                outRow = outRow + 1
                WriteRow wsO, outRow, CStr(k), n(0), o(1), o(2), n(1), n(2), "BANK CHANGED"
                wsNew.Range(wsNew.Cells(n(3), 1), wsNew.Cells(n(3), 4)).Interior.Color = CLR_BAD
                nChg = nChg + 1
            End If
        Else
            outRow = outRow + 1
            WriteRow wsO, outRow, CStr(k), n(0), "", "", n(1), n(2), "NEW VENDOR"
            wsNew.Range(wsNew.Cells(n(3), 1), wsNew.Cells(n(3), 4)).Interior.Color = CLR_NEW
            nNew = nNew + 1
        End If
    Next k

    For Each k In oldD.Keys
        If Not newD.Exists(k) Then
            o = oldD(k)
            outRow = outRow + 1
            WriteRow wsO, outRow, CStr(k), o(0), o(1), o(2), "", "", "REMOVED"
            nGone = nGone + 1
        End If
    Next k
    wsO.Columns("A:G").AutoFit
    wsO.Activate

    MsgBox "Bank account changes: " & nChg & vbCrLf & _
           "New vendors: " & nNew & vbCrLf & "Removed vendors: " & nGone, _
           IIf(nChg > 0, vbExclamation, vbInformation), "mod_Vendor_Bank_Change"

CleanExit:
    Application.Calculation = prevCalc
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "mod_Vendor_Bank_Change"
    Resume CleanExit
End Sub

' Dictionary: code -> Array(name, bank, account, rowNumber)
Private Function LoadMaster(ByVal ws As Worksheet) As Object
    Dim d As Object
    Dim lastRow As Long
    Dim r As Long
    Dim code As String
    Set d = CreateObject("Scripting.Dictionary")
    d.CompareMode = vbTextCompare
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    For r = FIRST_ROW To lastRow
        code = Trim$(CellText(ws.Cells(r, 1)))
        If Len(code) > 0 Then
            d(code) = Array(CellText(ws.Cells(r, 2)), CellText(ws.Cells(r, 3)), CellText(ws.Cells(r, 4)), r)
        End If
    Next r
    Set LoadMaster = d
End Function

' Text as shown (keeps leading zeros of account numbers).
Private Function CellText(ByVal c As Range) As String
    If IsError(c.Value) Then Exit Function
    CellText = c.Text
    If Len(Replace(CellText, "#", "")) = 0 Then CellText = CStr(c.Value)
End Function

Private Function NormAcct(ByVal s As Variant) As String
    Dim t As String
    t = UCase$(CStr(s))
    t = Replace(t, " ", "")
    t = Replace(t, "-", "")
    t = Replace(t, ".", "")
    t = Replace(t, Chr$(160), "")
    NormAcct = t
End Function

Private Sub WriteRow(ByVal ws As Worksheet, ByVal r As Long, ByVal code As String, ByVal nm As Variant, _
                     ByVal ob As Variant, ByVal oa As Variant, ByVal nb As Variant, ByVal na As Variant, ByVal typ As String)
    ws.Cells(r, 1).Resize(1, 7).Value = Array(code, CStr(nm), CStr(ob), CStr(oa), CStr(nb), CStr(na), typ)
    If typ = "BANK CHANGED" Then ws.Cells(r, 1).Resize(1, 7).Interior.Color = CLR_BAD
End Sub

Private Function GetOrCreateSheet(ByVal wb As Workbook, ByVal sheetName As String) As Worksheet
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = wb.Worksheets(sheetName)
    On Error GoTo 0
    If ws Is Nothing Then
        Set ws = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
        ws.Name = sheetName
    End If
    Set GetOrCreateSheet = ws
End Function