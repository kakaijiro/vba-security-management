VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Successor"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
'Noteholderの存在を前提に存在

Event Valid(IsValid As Boolean)


Private Type Props
    
    名前 As String * 20
    住所 As String * 30
    Taxation As TaxationType
    TradeDate As Variant
    SettlementDate As Variant
    
End Type


Private udtProps As Props
Private WithEvents objValid As BrokenRules
Attribute objValid.VB_VarHelpID = -1

'*********************************** Properties ***********************************

'********** 名前 **********
Public Property Let 名前(value As String)
    udtProps.名前 = value
End Property

Public Property Get 名前() As String
    名前 = Trim$(udtProps.名前)
End Property

'********** 住所 **********
Public Property Let 住所(value As String)
    udtProps.住所 = value
End Property

Public Property Get 住所() As String
    住所 = Trim$(udtProps.住所)
End Property

'********** Taxation **********
Public Property Let Taxation(value As TaxationType)
    udtProps.Taxation = value
    objValid.RuleBroken "Taxation", False
End Property

Public Property Get Taxation() As TaxationType
    Taxation = udtProps.Taxation
End Property

'***** TradeDate *****
Public Property Let TradeDate(value As Variant)
    If Len(Trim(value)) = 0 Then
        udtProps.TradeDate = ""
    ElseIf IsDate(value) Then
        udtProps.TradeDate = CVDate(value)
        objValid.RuleBroken "TradeDate", False
    Else
        udtProps.TradeDate = ""
    End If
End Property

Public Property Get TradeDate() As Variant
    TradeDate = udtProps.TradeDate
End Property

'***** SettlementDate *****
Public Property Let SettlementDate(value As Variant)
    If Len(Trim(value)) = 0 Then
        udtProps.SettlementDate = ""
    ElseIf IsDate(value) Then
        udtProps.SettlementDate = CVDate(value)
        objValid.RuleBroken "SettlementDate", False
    Else
        udtProps.SettlementDate = ""
    End If
End Property

Public Property Get SettlementDate() As Variant
    SettlementDate = udtProps.SettlementDate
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
  objValid.RuleBroken "名前", True
  objValid.RuleBroken "住所", True
  objValid.RuleBroken "Taxation", True
  objValid.RuleBroken "SettlementDate", True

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






