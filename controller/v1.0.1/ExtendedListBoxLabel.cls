VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ExtendedListBoxLabel"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public WithEvents label As MSForms.label
Attribute label.VB_VarHelpID = -1
Public owner As ExtendedListBox
Public row As Long
Public field As Long

Private Sub Label_MouseDown(ByVal button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    owner.HandleMouseDown row, field, button, Shift, label.left + X, label.Top + Y
End Sub

Private Sub Label_MouseMove(ByVal button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    owner.HandleMouseMove button, Shift, label.left + X, label.Top + Y
End Sub

Private Sub Label_MouseUp(ByVal button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    owner.HandleMouseUp row, field, button, Shift, label.left + X, label.Top + Y
End Sub

Private Sub Label_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    owner.HandleDoubleClick row, Cancel
End Sub

