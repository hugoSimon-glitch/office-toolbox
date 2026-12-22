Attribute VB_Name = "mod_Outlook_DraftReminder"
' @Title: 批量建立 Outlook 追數 / 月結提醒草稿
' @Category: export
' @Summary: 讀取表格內 To / CC / Subject / Body / Attachment 欄位，批量建立 Outlook 草稿 (.Display / Save)，安全唔會誤發。
' @Tags: Outlook, Email, Draft, 追數, Reminder, Export
' @Status: ready
' @Updated: 2026-12-20
Option Explicit

Public Sub Outlook_Create_Drafts_FromSheet()
    Dim ws As Worksheet
    Dim lastRow As Long, i As Long, draftCount As Long
    Dim olApp As Object, olMail As Object
    Dim toAddr As String, ccAddr As String, subj As String, bodyTxt As String, attachPath As String

    ' === 預設欄位：A=To, B=CC, C=Subject, D=Body, E=Attachment Path (可留空) ===
    On Error GoTo ErrHandler
    Set ws = ActiveSheet
    lastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    If lastRow < 2 Then
        MsgBox "找不到收件人資料（請確保 A 欄係 To Email，第 2 列起）。", vbExclamation, "Outlook 草稿"
        Exit Sub
    End If

    Set olApp = CreateObject("Outlook.Application")
    draftCount = 0

    For i = 2 To lastRow
        toAddr = Trim$(ws.Cells(i, "A").Value & "")
        If Len(toAddr) > 0 Then
            ccAddr = Trim$(ws.Cells(i, "B").Value & "")
            subj = Trim$(ws.Cells(i, "C").Value & "")
            bodyTxt = ws.Cells(i, "D").Value & ""
            attachPath = Trim$(ws.Cells(i, "E").Value & "")

            Set olMail = olApp.CreateItem(0) ' olMailItem
            With olMail
                .To = toAddr
                If Len(ccAddr) > 0 Then .CC = ccAddr
                .Subject = subj
                .Body = bodyTxt
                If Len(attachPath) > 0 And Len(Dir(attachPath)) > 0 Then
                    .Attachments.Add attachPath
                End If
                .Save ' 安全起見只存 Draft，唔會直接 .Send
            End With
            draftCount = draftCount + 1
        End If
    Next i

    MsgBox "已成功建立 " & draftCount & " 封 Outlook 草稿！請到 Drafts 資料夾覆核後再寄出。", vbInformation, "Outlook 草稿"
    Exit Sub

ErrHandler:
    MsgBox "建立草稿失敗 (Error " & Err.Number & "): " & Err.Description & vbCrLf & _
           "請確認電腦已安裝並開啟傳統版 Microsoft Outlook。", vbCritical, "Outlook 錯誤"
End Sub
