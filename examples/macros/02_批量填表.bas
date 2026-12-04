Attribute VB_Name = "批量填表"
Option Explicit
' 按名单逐行把数据填进“模板”表，算出结果后收集到“结果”表（合成样例）

Sub 按名单批量填表()
    Dim data As Variant
    Dim i As Long, n As Long
    Dim tpl As Worksheet
    Dim outArr() As Variant
    data = Worksheets("名单").Range("A2:D" & Worksheets("名单").Cells(Rows.Count, 1).End(xlUp).Row).Value
    n = UBound(data, 1)
    ReDim outArr(1 To n, 1 To 2)
    Set tpl = Worksheets("模板")
    For i = 1 To n
        With tpl
            .Range("B2").Value = data(i, 1)
            .Range("B3").Value = data(i, 2)
            .Range("D3") = Format(data(i, 3), "0.00")
            .Range("B5").Value = "填表日期：" & Format(Date, "yyyy-mm-dd")
            .Calculate
            outArr(i, 1) = data(i, 1)
            outArr(i, 2) = .Range("F10").Value
        End With
    Next i
    Worksheets("结果").Range("A2").Resize(n, 2).Value = outArr
    tpl.Copy
    ActiveWorkbook.SaveAs ThisWorkbook.Path & "\填好的模板_" & Format(Now, "yyyymmdd") & ".xlsx"
    ActiveWorkbook.Close SaveChanges:=False
End Sub
