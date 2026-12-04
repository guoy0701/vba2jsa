Attribute VB_Name = "导出文本"
Option Explicit
' 导出 CSV、读日志、发邮件（合成样例，全是国产 Linux WPS 上跑不了的写法）

Sub 导出CSV()
    Dim fn As Integer, r As Long, c As Long, s As String
    Dim path As String
    path = ThisWorkbook.Path & "\导出_" & Format(Now, "yyyymmdd_hhnnss") & ".csv"
    fn = FreeFile
    Open path For Output As #fn
    For r = 1 To ActiveSheet.UsedRange.Rows.Count
        s = ""
        For c = 1 To 5
            s = s & Cells(r, c).Text
            If c < 5 Then s = s & ","
        Next c
        Print #fn, s
    Next r
    Close #fn
    Shell "notepad.exe " & path, vbNormalFocus
End Sub

Sub 读入日志()
    Dim fn As Integer, lineText As String, r As Long
    fn = FreeFile
    Open "C:\logs\run.log" For Input As #fn
    r = 1
    Do While Not EOF(fn)
        Line Input #fn, lineText
        If InStr(lineText, "ERROR") > 0 Then
            Cells(r, 1).Value = lineText
            r = r + 1
        End If
    Loop
    Close #fn
    Kill "C:\logs\run.log"
End Sub

Sub 邮件通知()
    Dim ol As Object, m As Object
    Set ol = CreateObject("Outlook.Application")
    Set m = ol.CreateItem(0)
    m.To = Range("B1").Value
    m.Subject = "本月报表"
    m.Body = "报表已更新，请查收。"
    m.Send
End Sub
