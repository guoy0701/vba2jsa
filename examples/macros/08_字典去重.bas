Attribute VB_Name = "字典去重"
Option Explicit
' 按客户汇总金额、字符串去重（合成样例，用了 Dictionary/Collection/On Error GoTo）

Sub 按客户汇总金额()
    Dim d As Object, k As Variant
    Dim data As Variant, i As Long, r As Long
    Dim names As New Collection
    On Error GoTo 出错
    Set d = CreateObject("Scripting.Dictionary")
    data = Range("A2:B" & Cells(Rows.Count, 1).End(xlUp).Row).Value
    For i = 1 To UBound(data, 1)
        If Not d.Exists(data(i, 1)) Then
            d.Add data(i, 1), 0
            names.Add data(i, 1)
        End If
        d(data(i, 1)) = d(data(i, 1)) + data(i, 2)
    Next i
    r = 2
    For Each k In d.Keys
        Cells(r, 4).Value = k
        Cells(r, 5).Value = d(k)
        r = r + 1
    Next k
    Range("G1").Value = "客户数：" & names.Count & "，明细：" & Join(d.Keys, "、")
    Exit Sub
出错:
    MsgBox "汇总出错：" & Err.Description, vbCritical
End Sub

Function 去重拼接(ByVal s As String, Optional ByVal sep As String = ",") As String
    Dim arr() As String, i As Long, d As Object
    Set d = CreateObject("Scripting.Dictionary")
    arr = Split(s, sep)
    For i = LBound(arr) To UBound(arr)
        If Len(Trim(arr(i))) > 0 Then
            If Not d.Exists(Trim(arr(i))) Then d.Add Trim(arr(i)), 1
        End If
    Next i
    去重拼接 = Join(d.Keys, sep)
End Function

Sub 打开录入窗体()
    录入窗体.Show
End Sub
