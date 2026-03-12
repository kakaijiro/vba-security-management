VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "BankInfo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Event Valid(IsValid As Boolean)

Private Type Props
    
    EffectiveDate As Variant
    銀行 As String * 20
    銀行code As String * 20
    支店 As String * 20
    支店code As String * 20
    口座 As String * 20
    口座code As String * 20
    番号 As String * 20
    名義 As String * 20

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

'********** 銀行 **********
Public Property Let 銀行(value As String)
    udtProps.銀行 = value
    objValid.RuleBroken "銀行", False
End Property

Public Property Get 銀行() As String
    銀行 = Trim$(udtProps.銀行)
End Property

'********** 銀行code **********
Public Property Let 銀行code(value As String)
    udtProps.銀行code = value
    objValid.RuleBroken "銀行code", False
End Property

Public Property Get 銀行code() As String
    銀行code = Trim$(udtProps.銀行code)
End Property

'********** 支店 **********
Public Property Let 支店(value As String)
    udtProps.支店 = value
    objValid.RuleBroken "支店", False
End Property

Public Property Get 支店() As String
    支店 = Trim$(udtProps.支店)
End Property

'********** 支店code **********
Public Property Let 支店code(value As String)
    udtProps.支店code = value
    objValid.RuleBroken "支店code", False
End Property

Public Property Get 支店code() As String
    支店code = Trim$(udtProps.支店code)
End Property

'********** 口座 **********
Public Property Let 口座(value As String)
    udtProps.口座 = value
    objValid.RuleBroken "口座", False
End Property

Public Property Get 口座() As String
    口座 = Trim$(udtProps.口座)
End Property

'********** 口座code **********
Public Property Let 口座code(value As String)
    udtProps.口座code = value
    objValid.RuleBroken "口座code", False
End Property

Public Property Get 口座code() As String
    口座code = Trim$(udtProps.口座code)
End Property

'********** 番号 **********
Public Property Let 番号(value As String)
    udtProps.番号 = value
    objValid.RuleBroken "番号", False
End Property

Public Property Get 番号() As String
    番号 = Trim$(udtProps.番号)
End Property

'********** 名義 **********
Public Property Let 名義(value As String)
    udtProps.名義 = value
    objValid.RuleBroken "名義", False
End Property

Public Property Get 名義() As String
    名義 = Trim$(udtProps.名義)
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


