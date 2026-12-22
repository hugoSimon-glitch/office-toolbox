Attribute VB_Name = "mod_Thousand_Million"
' @Title: 董事會報表千元與百萬元切換
' @Covers: n300_vba_142
' @Summary: 一撳切換顯示單位同標題，只改數字格式，唔改真實金額。
' @Category: closing
' @App: Excel
' @Macro: Switch_Units
' @Tags: 會計與文件
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Each run switches the active report: full amounts, thousands, millions
' and back. Only the number format of cells with a #,##0 format changes;
' the real amounts stay the same. A cell that holds exactly one of the
' three unit labels below (or the label in brackets) is updated too.
' Note: totals in thousands may look 1 off because of rounding on screen.
'==============================================================

' ---- Settings ----
Private Const LABEL_0 As String = "HK$"
Private Const LABEL_1 As String = "HK$'000"
Private Const LABEL_2 As String = "HK$ million"

Private Const MOD_NAME As String = "mod_Thousand_Million"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Switch_Units()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Switch_Units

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

Private Sub Run_Switch_Units()
    Dim ws As Worksheet, c As Range, st As Long, nx As Long, n As Long, lb As String, s As String, i As Long, found_ As Boolean, L0 As Variant
    Set ws = ActiveSheet
    If ws.ProtectContents Then Fail "Unprotect the sheet first."
    st = -1
    For Each c In ws.UsedRange.Cells
        If InStr(c.NumberFormat, "#,##0") > 0 And InStr(c.NumberFormat, "%") = 0 And Not IsEmpty(c.Value) Then
            st = Scale_(c.NumberFormat)
            Exit For
        End If
    Next c
    If st < 0 Then Fail "No cell on this sheet has a #,##0 number format."
    nx = (st + 1) Mod 3
    lb = Choose(nx + 1, LABEL_0, LABEL_1, LABEL_2)
    For Each c In ws.UsedRange.Cells
        If InStr(c.NumberFormat, "#,##0") > 0 And InStr(c.NumberFormat, "%") = 0 Then
            c.NumberFormat = SetScale(c.NumberFormat, nx)
            n = n + 1
        End If
        If VarType(c.Value) = vbString And Not c.HasFormula Then
            s = c.Value
            For i = 2 To 0 Step -1
                L0 = Choose(i + 1, LABEL_0, LABEL_1, LABEL_2)
                If StrComp(Trim$(s), L0, vbTextCompare) = 0 Then
                    c.Value = lb
                    found_ = True
                    Exit For
                ElseIf InStr(1, s, "(" & L0 & ")", vbTextCompare) > 0 Then
                    c.Value = Replace(s, "(" & L0 & ")", "(" & lb & ")", , , vbTextCompare)
                    found_ = True
                    Exit For
                End If
            Next i
        End If
    Next c
    Application.StatusBar = "Units: " & lb & " (" & n & " cells)"
    If Not found_ Then Say "Now shown in " & lb & ", but no unit label was found on the sheet. Please add one so readers know the unit."
End Sub

Private Function Scale_(ByVal f As String) As Long
    ' Commas right after the last digit place of the first section
    Dim p As Long
    p = LastDigit(f, 1)
    Do While Mid$(f, p + 1 + Scale_, 1) = ","
        Scale_ = Scale_ + 1
    Loop
    If Scale_ > 2 Then Scale_ = 2
End Function

Private Function LastDigit(ByVal f As String, ByVal st As Long) As Long
    ' Last 0 or # of the section that starts at st; ignores [..], ".." and escaped characters
    Dim i As Long, ch As String
    i = st
    Do While i <= Len(f)
        ch = Mid$(f, i, 1)
        If ch = """" Then
            i = InStr(i + 1, f, """")
            If i = 0 Then Exit Do
        ElseIf ch = "[" Then
            i = InStr(i, f, "]")
            If i = 0 Then Exit Do
        ElseIf ch = "\" Or ch = "_" Or ch = "*" Then
            i = i + 1
        ElseIf ch = ";" Then
            Exit Do
        ElseIf ch = "0" Or ch = "#" Then
            LastDigit = i
        End If
        i = i + 1
    Loop
End Function

Private Function SetScale(ByVal f As String, ByVal n As Long) As String
    Dim st As Long, p As Long, e As Long
    st = 1
    Do
        p = LastDigit(f, st)
        If p > 0 Then
            Do While Mid$(f, p + 1, 1) = ","
                f = Left$(f, p) & Mid$(f, p + 2)
            Loop
            f = Left$(f, p) & String$(n, ",") & Mid$(f, p + 1)
        End If
        e = SecEnd(f, st)
        If e = 0 Then Exit Do
        st = e + 1
    Loop
    SetScale = f
End Function

Private Function SecEnd(ByVal f As String, ByVal st As Long) As Long
    ' Position of the ; that ends this section (0 = last section)
    Dim i As Long, q As Boolean
    For i = st To Len(f)
        If Mid$(f, i, 1) = """" Then q = Not q
        If Mid$(f, i, 1) = ";" And Not q Then
            SecEnd = i
            Exit Function
        End If
    Next i
End Function

' ---- Shared helpers ----

Private Sub Fail(ByVal msg As String)
    Err.Raise USER_STOP, MOD_NAME, msg
End Sub

Private Sub Say(ByVal msg As String)
    MsgBox msg, vbInformation, MOD_NAME
End Sub
