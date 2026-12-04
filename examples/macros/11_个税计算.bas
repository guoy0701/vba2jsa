Attribute VB_Name = "个税计算"
Option Explicit
' 综合所得年度个税（7 级超额累进）和金额大写，纯计算（合成样例）

Function 年度个税(ByVal 应纳税所得额 As Double) As Double
    Dim 税率 As Double, 速算扣除 As Double
    If 应纳税所得额 <= 0 Then
        年度个税 = 0
        Exit Function
    End If
    Select Case 应纳税所得额
        Case Is <= 36000: 税率 = 0.03: 速算扣除 = 0
        Case Is <= 144000: 税率 = 0.1: 速算扣除 = 2520
        Case Is <= 300000: 税率 = 0.2: 速算扣除 = 16920
        Case Is <= 420000: 税率 = 0.25: 速算扣除 = 31920
        Case Is <= 660000: 税率 = 0.3: 速算扣除 = 52920
        Case Is <= 960000: 税率 = 0.35: 速算扣除 = 85920
        Case Else: 税率 = 0.45: 速算扣除 = 181920
    End Select
    年度个税 = Round(应纳税所得额 * 税率 - 速算扣除, 2)
End Function

Function 月度预扣(ByVal 累计收入 As Double, ByVal 累计扣除 As Double, ByVal 已预缴 As Double) As Double
    Dim t As Double
    t = 年度个税(累计收入 - 累计扣除) - 已预缴
    月度预扣 = IIf(t > 0, t, 0)
End Function

' 简化版金额大写：逐位翻译，不合并连续的零，只用来演示转换
Function 数字转大写金额(ByVal x As Double) As String
    Dim digits As String, units As String, s As String
    Dim n As Long, i As Long, d As Integer
    digits = "零壹贰叁肆伍陆柒捌玖"
    units = "分角元拾佰仟万拾佰仟亿"
    n = CLng(Round(x * 100, 0))
    If n = 0 Then 数字转大写金额 = "零元整": Exit Function
    i = 1
    Do While n > 0 And i <= Len(units)
        d = n Mod 10
        s = Mid(digits, d + 1, 1) & Mid(units, i, 1) & s
        n = n \ 10
        i = i + 1
    Loop
    数字转大写金额 = s
End Function

Sub 批量算个税()
    Dim r As Long, last As Long
    last = Cells(Rows.Count, 1).End(xlUp).Row
    For r = 2 To last
        If Not IsEmpty(Cells(r, 2)) Then
            Cells(r, 3).Value = 年度个税(Cells(r, 2).Value - 60000)
            Cells(r, 4).Value = 数字转大写金额(Cells(r, 3).Value)
        End If
    Next r
End Sub
