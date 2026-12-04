Attribute VB_Name = "清单校验"
Option Explicit
' 编码格式校验、拆分字段（合成样例，用了 Like、RegExp、On Error Resume Next 和 GoTo）

Function 是合法编码(ByVal code As String) As Boolean
    ' 编码规则：两位大写字母 + 横杠 + 四位数字，如 GC-0001
    是合法编码 = code Like "[A-Z][A-Z]-####"
End Function

Function 提取第一个数(ByVal s As String) As String
    Dim re As Object, ms As Object
    Set re = CreateObject("VBScript.RegExp")
    re.Pattern = "\d+(\.\d+)?"
    re.Global = False
    If re.Test(s) Then
        Set ms = re.Execute(s)
        提取第一个数 = ms(0).Value
    Else
        提取第一个数 = ""
    End If
End Function

Sub 校验清单()
    Dim r As Long, last As Long, msg As String, bad As Long
    Dim parts() As String
    On Error Resume Next
    last = Cells(Rows.Count, 1).End(xlUp).Row
    For r = 2 To last
        If Not 是合法编码(Trim(Cells(r, 1).Value)) Then
            Cells(r, 1).Interior.Color = vbYellow
            bad = bad + 1
            GoTo 下一行
        End If
        parts = Split(Cells(r, 2).Value, "/")
        If UBound(parts) <> 2 Then
            Cells(r, 2).Interior.Color = vbYellow
            bad = bad + 1
        Else
            Cells(r, 3).Value = Join(parts, "-")
            Cells(r, 4).Value = Replace(UCase(Left(parts(0), 3)), " ", "")
        End If
下一行:
    Next r
    msg = "共检查 " & (last - 1) & " 行，发现 " & bad & " 处问题"
    If bad > 0 Then msg = msg & vbCrLf & "黄色单元格需要人工核对"
    MsgBox msg, IIf(bad > 0, vbExclamation, vbInformation)
End Sub
