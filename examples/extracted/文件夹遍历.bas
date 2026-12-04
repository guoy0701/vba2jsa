Attribute VB_Name = "文件夹遍历"
Option Explicit
' 合并一个文件夹里所有工作簿的数据（合成样例，用了 Dir 和 FileSystemObject）

Sub 合并文件夹内工作簿()
    Dim folder As String, f As String
    Dim wb As Workbook, dst As Worksheet
    Dim r As Long
    folder = "D:\报表\2026年\"
    Set dst = ThisWorkbook.Worksheets("合并")
    r = 2
    f = Dir(folder & "*.xls*")
    Do While f <> ""
        Set wb = Workbooks.Open(folder & f, ReadOnly:=True)
        wb.Worksheets(1).UsedRange.Offset(1, 0).Copy dst.Cells(r, 1)
        r = dst.Cells(dst.Rows.Count, 1).End(xlUp).Row + 1
        wb.Close False
        f = Dir()
    Loop
    MsgBox "合并完成"
End Sub

Sub 列出子文件夹()
    Dim fso As Object, fld As Object, sf As Object
    Dim i As Long
    Set fso = CreateObject("Scripting.FileSystemObject")
    Set fld = fso.GetFolder(ThisWorkbook.Path)
    i = 1
    For Each sf In fld.SubFolders
        Cells(i, 1).Value = sf.Name
        Cells(i, 2).Value = sf.Size
        i = i + 1
    Next
    If Not fso.FileExists(ThisWorkbook.Path & "\说明.txt") Then
        Debug.Print "没有说明文件"
    End If
End Sub
