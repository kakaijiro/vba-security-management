VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "NotePayment"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Event Valid(IsValid As Boolean)

Public Enum LRNPaymentType
    Coupon = 0
    redemption = 1
    Issuance = 2
End Enum

Private Type Props
    
    PaymentType As LRNPaymentType
    PaymentDate As Variant
    利率 As Double
    
End Type


Private udtProps As Props
Private WithEvents objValid As BrokenRules
Attribute objValid.VB_VarHelpID = -1

'*********************************** Properties ***********************************

'********** PaymentType **********
Public Property Let PaymentType(value As LRNPaymentType)
    udtProps.PaymentType = value
    objValid.RuleBroken "PaymentType", False
End Property

Public Property Get PaymentType() As LRNPaymentType
    PaymentType = udtProps.PaymentType
End Property

'***** PaymentDate *****
Public Property Let PaymentDate(value As Variant)
    If Len(Trim(value)) = 0 Then
        udtProps.PaymentDate = ""
    ElseIf IsDate(value) Then
        udtProps.PaymentDate = CVDate(value)
        objValid.RuleBroken "PaymentDate", False
    Else
        udtProps.PaymentDate = ""
    End If
End Property

Public Property Get PaymentDate() As Variant
    PaymentDate = udtProps.PaymentDate
End Property

'********** 利率 **********
Public Property Let 利率(value As Double)
    If IsNumeric(value) Then
        'If Round(Value, 0) = Value Then    '整数要件の有無
            udtProps.利率 = CDbl(value)
            objValid.RuleBroken "利率", False
        'End If
    Else
        udtProps.利率 = 0
    End If
End Property

Public Property Get 利率() As Double
    利率 = udtProps.利率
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
  objValid.RuleBroken "PaymentType", True
  objValid.RuleBroken "PaymentDate", True
  
  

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




