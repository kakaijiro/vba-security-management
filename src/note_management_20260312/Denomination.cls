VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Denomination"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Event Valid(IsValid As Boolean)

Private Type Props
    
    EffectiveDate As Variant
    Amount As Double
    
End Type

Private udtProps As Props
Private WithEvents objValid As BrokenRules
Attribute objValid.VB_VarHelpID = -1


'*********************************** Properties ***********************************
'***** EffectiveDate *****
Public Property Let EffectiveDate(value As Variant)
    If Len(Trim(value)) = 0 Then
        udtProps.EffectiveDate = ""
    ElseIf IsDate(value) Then
        udtProps.EffectiveDate = CVDate(value)
        objValid.RuleBroken "EffectiveDate", False
    Else
        udtProps.EffectiveDate = ""
    End If
End Property

Public Property Get EffectiveDate() As Variant
    EffectiveDate = udtProps.EffectiveDate
End Property

'********** Amount **********
Public Property Let Amount(value As Double)
    If IsNumeric(value) Then
        'If Round(Value, 0) = Value Then    '整数要件の有無
            udtProps.Amount = CDbl(value)
            objValid.RuleBroken "Amount", False
        'End If
    Else
        udtProps.Amount = 0
    End If
End Property

Public Property Get Amount() As Double
    Amount = udtProps.Amount
End Property



'***** Validation ****
Public Property Get IsValid() As Boolean
  IsValid = (objValid.Count = 0)
End Property

Private Sub Class_Initialize()

  Set objValid = New BrokenRules
  
  '起動時に何らかのルール違反があることがわかっているのなら、
  '違反ルールのリストを初期化するコードを追加します。
  '
  '[Syntax]
  ' objValid.RuleBroken "RuleName", True
  objValid.RuleBroken "EffectiveDate", True
  objValid.RuleBroken "Amount", True
  
  

End Sub

'Private Sub Class_Terminate()
'    Set objValid = Nothing
'End Sub

Private Sub objValid_BrokenRule()
  RaiseEvent Valid(False)
End Sub

Private Sub objValid_NoBrokenRules()
  RaiseEvent Valid(True)
End Sub
