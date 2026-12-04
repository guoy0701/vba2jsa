Attribute VB_Name = "报表汇总"
Option Explicit
' 把每个分公司工作表 B 列的金额汇总到“汇总”表（合成样例）

Sub 汇总各表()
    Dim ws As Worksheet
    Dim dst As Worksheet
    Dim r As Long, lastRow As Long
    Dim total As Double
    Set dst = Worksheets("汇总")
    dst.Range("A2:C100").ClearContents
    r = 2
    For Each ws In ThisWorkbook.Worksheets
        If ws.Name <> "汇总" Then
            lastRow = ws.Cells(ws.Rows.Count, 2).End(xlUp).Row
            If lastRow >= 2 Then
                total = Application.WorksheetFunction.Sum(ws.Range("B2:B" & lastRow))
            Else
                total = 0
            End If
            dst.Cells(r, 1) = ws.Name
            dst.Cells(r, 2).Value = total
            dst.Cells(r, 3).Value = lastRow - 1
            r = r + 1
        End If
    Next ws
    dst.Cells(r, 1).Value = "合计"
    dst.Cells(r, 2).Formula = "=SUM(B2:B" & (r - 1) & ")"
    dst.Columns("A:C").AutoFit
    MsgBox "汇总完成，共 " & (r - 2) & " 个分表", vbInformation, "报表汇总"
End Sub
