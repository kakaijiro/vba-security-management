VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Noteholder"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Event Valid(IsValid As Boolean)

Public Enum TaxationType
    国税地方税 = 0
    国税 = 1
    非課税 = 2
End Enum

Private Type Props
    
    reference As String * 15
    名前 As String * 100
    住所 As String * 100
    額面金額 As Double
    Taxation As Integer
    PutDate As Variant
    Deferred As Variant
    IsDeferred As Boolean
    
    券面数 As Double
    払込金額 As Double
    社債を取得した日 As Variant
    金銭以外の財産の給付 As String * 10
    相殺決済 As Boolean
    備考 As String * 50
    
End Type

Private WithEvents colSuccessors As Successors
Attribute colSuccessors.VB_VarHelpID = -1
Private WithEvents colBankInfos As BankInfos
Attribute colBankInfos.VB_VarHelpID = -1


Private udtProps As Props
Private WithEvents objValid As BrokenRules
Attribute objValid.VB_VarHelpID = -1

'*********************************** Properties ***********************************

'********** Reference **********
Public Property Let reference(value As String)
    udtProps.reference = value
End Property

Public Property Get reference() As String
    reference = Trim$(udtProps.reference)
End Property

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

'********** 額面金額 **********
Public Property Let 額面金額(value As Double)
    If IsNumeric(value) Then
        'If Round(Value, 0) = Value Then    '整数要件の有無
            udtProps.額面金額 = CDbl(value)
            objValid.RuleBroken "額面金額", False
        'End If
    Else
        udtProps.額面金額 = 0
    End If
End Property

Public Property Get 額面金額() As Double
    額面金額 = udtProps.額面金額
End Property

'********** Taxation **********
Public Property Let Taxation(value As TaxationType)
    udtProps.Taxation = value
    objValid.RuleBroken "Taxation", False
End Property

Public Property Get Taxation() As TaxationType
    Taxation = udtProps.Taxation
End Property

'***** PutDate *****
Public Property Let PutDate(value As Variant)
    If Len(Trim(value)) = 0 Then
        udtProps.PutDate = ""
    ElseIf IsDate(value) Then
        udtProps.PutDate = CVDate(value)
        objValid.RuleBroken "PutDate", False
    Else
        udtProps.PutDate = ""
    End If
End Property

Public Property Get PutDate() As Variant
    PutDate = udtProps.PutDate
End Property

'***** Deferred *****
Public Property Let Deferred(value As Variant)
    If Len(Trim(value)) = 0 Then
        udtProps.Deferred = ""
    ElseIf IsDate(value) Then
        udtProps.Deferred = CVDate(value)
        objValid.RuleBroken "Deferred", False
    Else
        udtProps.Deferred = ""
    End If
End Property

Public Property Get Deferred() As Variant
    Deferred = udtProps.Deferred
End Property

'********** IsDeferred **********
Public Property Let IsDeferred(value As Boolean)
    udtProps.IsDeferred = value
End Property

Public Property Get IsDeferred() As Boolean
    IsDeferred = udtProps.IsDeferred
End Property

'********** 券面数 **********
Public Property Let 券面数(value As Double)
    If IsNumeric(value) Then
        'If Round(Value, 0) = Value Then    '整数要件の有無
            udtProps.券面数 = CDbl(value)
            objValid.RuleBroken "券面数", False
        'End If
    Else
        udtProps.券面数 = 0
    End If
End Property

Public Property Get 券面数() As Double
    券面数 = udtProps.券面数
End Property

'********** 払込金額 **********
Public Property Let 払込金額(value As Double)
    If IsNumeric(value) Then
        'If Round(Value, 0) = Value Then    '整数要件の有無
            udtProps.払込金額 = CDbl(value)
            objValid.RuleBroken "払込金額", False
        'End If
    Else
        udtProps.払込金額 = 0
    End If
End Property

Public Property Get 払込金額() As Double
    払込金額 = udtProps.払込金額
End Property

'***** 社債を取得した日 *****
Public Property Let 社債を取得した日(value As Variant)
    If Len(Trim(value)) = 0 Then
        udtProps.社債を取得した日 = ""
    ElseIf IsDate(value) Then
        udtProps.社債を取得した日 = CVDate(value)
        objValid.RuleBroken "社債を取得した日", False
    Else
        udtProps.社債を取得した日 = ""
    End If
End Property

Public Property Get 社債を取得した日() As Variant
    社債を取得した日 = udtProps.社債を取得した日
End Property

'********** 金銭以外の財産の給付 **********
Public Property Let 金銭以外の財産の給付(value As String)
    udtProps.金銭以外の財産の給付 = value
End Property

Public Property Get 金銭以外の財産の給付() As String
    金銭以外の財産の給付 = Trim$(udtProps.金銭以外の財産の給付)
End Property

'********** 相殺決済 **********
Public Property Let 相殺決済(value As Boolean)
    udtProps.相殺決済 = value
End Property

Public Property Get 相殺決済() As Boolean
    相殺決済 = udtProps.相殺決済
End Property

'********** 備考 **********
Public Property Let 備考(value As String)
    udtProps.備考 = value
End Property

Public Property Get 備考() As String
    備考 = Trim$(udtProps.備考)
End Property

'***** Function *****
Public Function 課税取扱() As String

    If Taxation() = 国税地方税 Then 課税取扱 = "": Exit Function
    If Taxation() = 国税 Then 課税取扱 = "国税のみ": Exit Function
    If Taxation() = 非課税 Then 課税取扱 = "非課税": Exit Function
    
End Function

Public Function current額面金額(value As Variant) As Double

    If (IsDate(PutDate()) And _
        PutDate() <= value And _
        IsDeferred = False And _
        Not IsDate(Deferred)) _
            Or _
        (IsDate(PutDate()) And _
        PutDate() <= value And _
        IsDeferred = False And _
        IsDate(Deferred) And _
        Deferred <= value) _
        Then
        
        current額面金額 = 0
    
    Else
    
        current額面金額 = 額面金額()
        
    End If
    
    
    '「Early Redemption by Put」の成立は：
    '① PutDateに日付が入力、PutDateがvalue以下、IsDeferredがFalse、Deferredに入力されていない
    '② PutDateに日付が入力、PutDateがvalue以下、IsDeferredがFalse、Deferredに日付が入力、Deferredがvalue以下


End Function



'***** colSuccessors *****
Public Property Get Successors() As Successors
    Set Successors = colSuccessors
End Property

'***** colBankInfos *****
Public Property Get BankInfos() As BankInfos
    Set BankInfos = colBankInfos
End Property





'***** Validation ****
Public Property Get IsValid() As Boolean
  IsValid = (objValid.Count = 0)
End Property

Private Sub Class_Initialize()

  Set objValid = New BrokenRules
  Set colSuccessors = New Successors
  Set colBankInfos = New BankInfos
  udtProps.IsDeferred = False
    
  '起動時に何らかのルール違反があることがわかっているのなら、
  '違反ルールのリストを初期化するコードを追加します。
  '
  '[Syntax]
  ' objValid.RuleBroken "RuleName", True
  objValid.RuleBroken "Reference", True
  objValid.RuleBroken "名前", True
  objValid.RuleBroken "住所", True
  objValid.RuleBroken "額面金額", True
  objValid.RuleBroken "Taxation", True
  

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






