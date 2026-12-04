VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Sheet1"
Attribute VB_Base = "0{00020820-0000-0000-C000-000000000046}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = True
Option Explicit
' 工作表事件：C 列录入金额后自动算含税价和时间戳（合成样例）

Private Sub Worksheet_Change(ByVal Target As Range)
    Dim c As Range
    If Intersect(Target, Me.Range("C2:C500")) Is Nothing Then Exit Sub
    Application.EnableEvents = False
    For Each c In Intersect(Target, Me.Range("C2:C500"))
        If IsNumeric(c.Value) And c.Value <> "" Then
            c.Offset(0, 1).Value = Round(c.Value * 1.13, 2)
            c.Offset(0, 2).Value = Now
        Else
            c.Offset(0, 1).ClearContents
        End If
    Next c
    Application.EnableEvents = True
End Sub

Private Sub CommandButton1_Click()
    Me.Range("C2:E500").ClearContents
    Me.OLEObjects("CheckBox1").Object.Value = False
End Sub
