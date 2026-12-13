VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "LedgerPlanRows"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private values As Variant

Public Sub Bind(ByVal snapshot As Object)
    values = snapshot("Data")
End Sub

Public Function ValueAt(ByVal row As Long, ByVal column As Long) As Variant
    ValueAt = values(row, column)
End Function
