Attribute VB_Name = "杂项写法"
Option Explicit
Option Compare Text
' 各种少见写法的合成样例，用来检查转换器不会崩、转不了的会老实标出来
Private Type 测点
    编号 As String
    读数 As Double
End Type
Public Enum 状态
    正常 = 1
    预警
    报警 = 10
End Enum
Private Const 上限 As Long = 100, 下限 = -5
Dim 计数 As Long
Public 名单() As String

Public Property Get 总数() As Long
    总数 = 计数
End Property

Public Property Let 总数(ByVal v As Long)
    计数 = v
End Property

Static Sub 累加()
    Dim n As Long
    n = n + 1
End Sub

Function 合计(ParamArray xs() As Variant) As Double
    Dim x As Variant
    For Each x In xs
        合计 = 合计 + x
    Next
End Function

Function 判断(ByVal v As Variant, Optional ByVal 严格 As Boolean) As String
    If IsMissing(严格) Then 严格 = False
    If v = "" Then 判断 = "空" Else 判断 = "有值"
    If v > 上限 Then If 严格 Then 判断 = "超上限" Else 判断 = "偏大"
    Select Case True
        Case v < 下限: 判断 = "偏小"
        Case v Like "A*", "B?": 判断 = "字母开头"
        Case "a" To "m": 判断 = "前半"
    End Select
End Function

Sub 各种语句()
    Dim a() As Long, i As Integer, s As String, d As Date, t As 测点, k
    ReDim a(1 To 3)
    ReDim Preserve a(1 To UBound(a) + 2)
    a(5) = &HFF + 1.5E+3 - &O17
    d = #1/15/2026# + 30
    s = "他说""你好""" & vbTab & Left$(s, 2) & Format$(d, "yyyy/mm/dd")
    s = s & -i ^ 2 & (Not i > 3 And i < 9) & (5 \ 2) & (7 Mod 3)
    t.编号 = "P-01"
    k = Array(1, "二", 3)
    Debug.Print "长度"; Len(s), k(1)
    For i = UBound(k) To LBound(k) Step -1
        If i = 1 Then Exit For
    Next i
    Do
        i = i + 1
        If i > 10 Then Exit Do
    Loop
    With ActiveSheet
        With .Range("A1")
            .Value = [B2] + 1
            .Font.Bold = True
        End With
        .Cells(1, 2) = Sheets("数据").[C3]
    End With
    Application.Run "别的宏", 1
    x = Evaluate("SUM(1,2)")
    Call 累加
    累加
    Erase a
    10 s = ""
    GoSub 子程序
    Err.Raise 513, , "自定义错误"
    On Error GoTo 0
    Stop
    End
子程序:
    Return
End Sub
