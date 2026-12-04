Attribute VB_Name = "ADO查询"
Option Explicit
' 用 ADO 连 Access 台账查数据（合成样例）

Sub 查询台账()
    Dim cn As Object, rs As Object
    Dim sql As String, i As Long
    Set cn = CreateObject("ADODB.Connection")
    cn.Open "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=" & ThisWorkbook.Path & "\台账.accdb"
    sql = "SELECT 编号, 名称, 金额 FROM 合同 WHERE 金额 > " & Range("B1").Value
    Set rs = CreateObject("ADODB.Recordset")
    rs.Open sql, cn, 1, 1
    Range("A4").CopyFromRecordset rs
    i = 4
    Do Until rs.EOF
        Cells(i, 5).Value = rs!金额 * 1.13
        rs.MoveNext
        i = i + 1
    Loop
    rs.Close
    cn.Close
    Set rs = Nothing
    Set cn = Nothing
End Sub
