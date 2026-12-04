VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} 录入窗体
   Caption         =   "合同录入"
   ClientHeight    =   3000
   ClientWidth     =   4560
   StartUpPosition =   1  '所有者中心
End
Attribute VB_Name = "录入窗体"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
' 合同录入窗体（合成样例）

Private Sub UserForm_Initialize()
    Me.ComboBox1.AddItem "工程类"
    Me.ComboBox1.AddItem "服务类"
    Me.TextBox2.Value = Format(Date, "yyyy-mm-dd")
End Sub

Private Sub CommandButton1_Click()
    Dim r As Long
    If Trim(Me.TextBox1.Value) = "" Then
        MsgBox "合同名称不能为空", vbExclamation
        Me.TextBox1.SetFocus
        Exit Sub
    End If
    With Worksheets("台账")
        r = .Cells(.Rows.Count, 1).End(xlUp).Row + 1
        .Cells(r, 1).Value = Me.TextBox1.Value
        .Cells(r, 2).Value = Me.ComboBox1.Value
        .Cells(r, 3).Value = CDbl(Me.TextBox3.Value)
        .Cells(r, 4).Value = Me.TextBox2.Value
    End With
    Unload Me
End Sub

Private Sub CommandButton2_Click()
    Unload Me
End Sub
