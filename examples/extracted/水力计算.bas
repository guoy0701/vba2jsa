Attribute VB_Name = "水力计算"
Option Explicit
' 明渠均匀流计算（合成样例）：曼宁公式 Q = A * R^(2/3) * S^(1/2) / n
Public Const G As Double = 9.81

Public Function 过水面积(ByVal 断面 As String, ByVal b As Double, ByVal h As Double, Optional ByVal m As Double = 0) As Double
    Select Case 断面
        Case "矩形"
            过水面积 = b * h
        Case "梯形"
            过水面积 = (b + m * h) * h
        Case "三角形"
            过水面积 = m * h ^ 2
        Case Else
            过水面积 = 0
    End Select
End Function

Public Function 湿周(ByVal 断面 As String, ByVal b As Double, ByVal h As Double, Optional ByVal m As Double = 0) As Double
    Select Case 断面
        Case "矩形": 湿周 = b + 2 * h
        Case "梯形": 湿周 = b + 2 * h * Sqr(1 + m ^ 2)
        Case "三角形": 湿周 = 2 * h * Sqr(1 + m ^ 2)
        Case Else: 湿周 = 0
    End Select
End Function

Public Function 曼宁流量(ByVal 断面 As String, ByVal b As Double, ByVal h As Double, ByVal m As Double, _
                        ByVal n As Double, ByVal i As Double) As Double
    Dim A As Double, R As Double, P As Double
    A = 过水面积(断面, b, h, m)
    P = 湿周(断面, b, h, m)
    If P <= 0 Or n <= 0 Then
        曼宁流量 = 0
        Exit Function
    End If
    R = A / P
    曼宁流量 = A * R ^ (2 / 3) * Sqr(i) / n
End Function

Public Function 弗劳德数(ByVal Q As Double, ByVal A As Double, ByVal B As Double) As Double
    If A <= 0 Or B <= 0 Then 弗劳德数 = 0: Exit Function
    弗劳德数 = (Q / A) / Sqr(G * A / B)
End Function

Public Function 正常水深(ByVal 断面 As String, ByVal b As Double, ByVal m As Double, ByVal n As Double, _
                        ByVal i As Double, ByVal Q As Double) As Double
    ' 二分法试算正常水深
    Dim lo As Double, hi As Double, mid_ As Double, k As Integer
    lo = 0.0001: hi = 20
    For k = 1 To 100
        mid_ = (lo + hi) / 2
        If 曼宁流量(断面, b, mid_, m, n, i) > Q Then
            hi = mid_
        Else
            lo = mid_
        End If
        If hi - lo < 0.000001 Then Exit For
    Next k
    正常水深 = Round((lo + hi) / 2, 4)
End Function

Sub 批量计算流量()
    Dim r As Long
    r = 2
    Do While Cells(r, 1).Value <> ""
        Cells(r, 7).Value = 曼宁流量(Cells(r, 1).Value, Cells(r, 2).Value, Cells(r, 3).Value, _
                                    Cells(r, 4).Value, Cells(r, 5).Value, Cells(r, 6).Value)
        r = r + 1
    Loop
End Sub
