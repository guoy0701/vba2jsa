Attribute VB_Name = "定时与API"
Option Explicit
' 定时刷新、调 Windows API、读注册表（合成样例）
#If VBA7 Then
    Private Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As LongPtr)
    Private Declare PtrSafe Function GetUserNameA Lib "advapi32.dll" (ByVal lpBuffer As String, nSize As Long) As Long
#Else
    Private Declare Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
#End If

Public 下次运行 As Date

Sub 启动定时刷新()
    下次运行 = Now + TimeValue("00:10:00")
    Application.OnTime 下次运行, "刷新数据"
End Sub

Sub 刷新数据()
    Dim who As String
    who = Environ("USERNAME")
    Range("A1").Value = "刷新人：" & who & "  时间：" & Format(Now, "yyyy-mm-dd hh:mm:ss")
    Sleep 500
    SendKeys "^s", True
    SaveSetting "报表工具", "设置", "上次刷新", CStr(Now)
    启动定时刷新
End Sub

Sub 停止定时()
    On Error Resume Next
    Application.OnTime 下次运行, "刷新数据", , False
End Sub
