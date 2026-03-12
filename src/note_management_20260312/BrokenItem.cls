VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "BrokenItem"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private Type ErrProps
    Rule As String * 20
End Type

Private udtProps As ErrProps

Public Property Let Rule(value As String)
    udtProps.Rule = CStr(value)
End Property

Public Property Get Rule() As String
    Rule = Trim$(udtProps.Rule)
End Property


