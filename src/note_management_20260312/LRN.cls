VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "LRN"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Event Valid(IsValid As Boolean)

Private Type Props
    
    SeriesNum As String * 5
    発行日 As Variant
    償還日 As Variant
    利率 As Double
    額面金額 As Double
    券面 As Double
    PuttableDate As Variant
    
    払込日 As Variant
    
End Type

Private WithEvents colDenominations As Denominations
Attribute colDenominations.VB_VarHelpID = -1
Private WithEvents colNotePayments As NotePayments
Attribute colNotePayments.VB_VarHelpID = -1
Private WithEvents colNoteholders As Noteholders
Attribute colNoteholders.VB_VarHelpID = -1


Private udtProps As Props
Private WithEvents objValid As BrokenRules
Attribute objValid.VB_VarHelpID = -1

'*********************************** Properties ***********************************

'********** SeriesNum **********
Public Property Let SeriesNum(value As String)
    udtProps.SeriesNum = value
    objValid.RuleBroken "SeriesNum", False
End Property

Public Property Get SeriesNum() As String
    SeriesNum = Trim$(udtProps.SeriesNum)
End Property

'***** 発行日 *****
Public Property Let 発行日(value As Variant)
    If Len(Trim(value)) = 0 Then
        udtProps.発行日 = ""
    ElseIf IsDate(value) Then
        udtProps.発行日 = CVDate(value)
        objValid.RuleBroken "発行日", False
    Else
        udtProps.発行日 = ""
    End If
End Property

Public Property Get 発行日() As Variant
    発行日 = udtProps.発行日
End Property

'***** 償還日 *****
Public Property Let 償還日(value As Variant)
    If Len(Trim(value)) = 0 Then
        udtProps.償還日 = ""
    ElseIf IsDate(value) Then
        udtProps.償還日 = CVDate(value)
        objValid.RuleBroken "償還日", False
    Else
        udtProps.償還日 = ""
    End If
End Property

Public Property Get 償還日() As Variant
    償還日 = udtProps.償還日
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

'********** 券面 **********
Public Property Let 券面(value As Double)
    If IsNumeric(value) Then
        'If Round(Value, 0) = Value Then    '整数要件の有無
            udtProps.券面 = CDbl(value)
            objValid.RuleBroken "券面", False
        'End If
    Else
        udtProps.券面 = 0
    End If
End Property

Public Property Get 券面() As Double
    券面 = udtProps.券面
End Property

'***** PuttableDate *****
Public Property Let PuttableDate(value As Variant)
    If Len(Trim(value)) = 0 Then
        udtProps.PuttableDate = ""
    ElseIf IsDate(value) Then
        udtProps.PuttableDate = CVDate(value)
        objValid.RuleBroken "PuttableDate", False
    Else
        udtProps.PuttableDate = ""
    End If
End Property

'***** 払込日 *****
Public Property Let 払込日(value As Variant)
    If Len(Trim(value)) = 0 Then
        udtProps.払込日 = ""
    ElseIf IsDate(value) Then
        udtProps.払込日 = CVDate(value)
        objValid.RuleBroken "払込日", False
    Else
        udtProps.払込日 = ""
    End If
End Property

Public Property Get 払込日() As Variant
    払込日 = udtProps.払込日
End Property

Public Property Get PuttableDate() As Variant
    PuttableDate = udtProps.PuttableDate
End Property

'***** colDenominations *****
Public Property Get Denominations() As Denominations
    Set Denominations = colDenominations
End Property

'***** colNotePayments *****
Public Property Get NotePayments() As NotePayments
    Set NotePayments = colNotePayments
End Property

'***** colNoteholders *****
Public Property Get Noteholders() As Noteholders
    Set Noteholders = colNoteholders
End Property

'***** Function *****
Public Function current券面(value As Variant) As Double

    Dim Denomi As Double
    Denomi = 券面()
    
    Denominations.Sorting
    
    Dim i As Integer
    For i = Denominations.Count To 1 Step -1
    
        If Denominations.Item(i).EffectiveDate < value Then
            Denomi = Denominations.Item(i).Amount
            Exit For
        End If
    Next
    
    'OutstandingBalanceは日付のEqualを含み、Current券面は含まない。
    '何故ならば、Current券面は利息計算に用いるため。

    current券面 = Denomi
End Function

Public Function OutstandingBalance(value As Variant) As Double

    If 償還日() <= value Then OutstandingBalance = 0: Exit Function
    
    Dim dblBalance As Double
    Dim i As Integer
    For i = 1 To Noteholders.Count
    
            dblBalance = dblBalance + Noteholders.Item(i).current額面金額(value)
                    
    Next
    
    
    Denominations.Sorting
    Dim dblCurrentDenomination As Double
        
    For i = Denominations.Count To 1 Step -1
        
        If Denominations.Item(i).EffectiveDate <= value Then
            dblBalance = Denominations.Item(i).Amount * (dblBalance / 券面())           '*****
            Exit For
        End If
    Next
    

    OutstandingBalance = dblBalance
End Function

Public Function RedeemedAmount(value As Variant) As Double
    
    RedeemedAmount = 額面金額() - OutstandingBalance(value)
End Function

Public Function CouponRate() As Variant

    Dim blnFlag As Boolean
    Dim i As Integer
    Dim j As Integer
    Dim dblRate As Double
        
    blnFlag = True
    For i = 1 To NotePayments.Count
    
        If NotePayments.Item(i).PaymentType = Coupon Then
            dblRate = NotePayments.Item(i).利率
            For j = i + 1 To NotePayments.Count
            
                If NotePayments.Item(i).利率 <> NotePayments.Item(j).利率 Then _
                    blnFlag = False: Exit For
            Next
            Exit For
        End If
    Next
        
    If Not blnFlag And 利率() = 0 Then CouponRate = "Variable-rate": Exit Function
    If blnFlag And dblRate <> 0 Then CouponRate = dblRate: Exit Function
    CouponRate = 利率()
End Function

Public Function AppliedCouponRate(value As Variant) As Double
        
    If 利率() <> 0 Then AppliedCouponRate = 利率(): Exit Function
    
    Dim i As Integer
    For i = 1 To NotePayments.Count
    
        If NotePayments.Item(i).PaymentType = Coupon And _
            year(NotePayments.Item(i).PaymentDate) = year(value) And _
            month(NotePayments.Item(i).PaymentDate) = month(value) Then _
            AppliedCouponRate = NotePayments.Item(i).利率: Exit Function
    Next
    
    Err.Raise 600, "Invalid Coupon Date Reference", "利率"
End Function

Public Function IsCouponPayment(value As Variant) As Boolean
    
    'If current券面(value) = 0 Then IsCouponPayment = False: Exit Function
    'If文を有効にすると、Callされた場合、Query_Seriesに表示されない。
    '現状は利息ゼロで表示される。
    
    Dim i As Integer
    For i = 1 To NotePayments.Count
    
        If NotePayments.Item(i).PaymentType = Coupon And _
            year(NotePayments.Item(i).PaymentDate) = year(value) And _
            month(NotePayments.Item(i).PaymentDate) = month(value) Then _
            IsCouponPayment = True: Exit Function
    Next
    
    IsCouponPayment = False
End Function

Public Function AppliedNotePayment(value As Variant) As NotePayment
    
    Dim i As Integer
    For i = 1 To NotePayments.Count
    
        If NotePayments.Item(i).PaymentType = Coupon And _
            year(NotePayments.Item(i).PaymentDate) = year(value) And _
            month(NotePayments.Item(i).PaymentDate) = month(value) Then _
            Set AppliedNotePayment = NotePayments.Item(i): Exit Function
    Next
        
    Err.Raise 600, "Invalid Coupon Date Reference", "AppliedNotePayment"
End Function

Public Function 起算日(obj As NotePayment) As Variant

    Dim i As Integer
    For i = 1 To NotePayments.Count
    
        If NotePayments.Item(i).PaymentType = Coupon And _
            year(NotePayments.Item(i).PaymentDate) = year(obj.PaymentDate) And _
            month(NotePayments.Item(i).PaymentDate) = month(obj.PaymentDate) Then
            
            If NotePayments.Item(i - 1).PaymentType = redemption Then _
                起算日 = NotePayments.Item(i - 2).PaymentDate: Exit Function
                
            起算日 = NotePayments.Item(i - 1).PaymentDate: Exit Function
        End If
    Next
End Function

Private Function IntPerNote(value As Variant) As Double
    
    Dim freq As Integer
    
    freq = Round(12 / Round(WorksheetFunction.Days360(起算日(AppliedNotePayment(value)), _
                            AppliedNotePayment(value).PaymentDate) / 30, 0))
    
    If WorksheetFunction.Days360(起算日(AppliedNotePayment(value)), _
                            AppliedNotePayment(value).PaymentDate) = 12 / freq * 30 Then
            IntPerNote = Round(current券面(value) * AppliedCouponRate(value) / freq, 0)
    Else
            IntPerNote = Round(current券面(value) * AppliedCouponRate(value) * _
                        (AppliedNotePayment(value).PaymentDate - 起算日(AppliedNotePayment(value))) / 365, 0)
    End If
End Function

Public Function 利息源泉徴収前(value As Variant, objNH As Noteholder) As Double
    
        利息源泉徴収前 = IntPerNote(value) * objNH.current額面金額(value) / 券面()
End Function

Public Function 国税(value As Variant, objNH As Noteholder) As Double
    
    If objNH.Taxation = 非課税 Then 国税 = 0: Exit Function
    
    Dim dblTax As Double
    dblTax = 0.15315
    
    国税 = WorksheetFunction.RoundDown(IntPerNote(value) * dblTax, 0) * objNH.current額面金額(value) / 券面()
End Function

Public Function 地方税(value As Variant, objNH As Noteholder) As Double
    
    If Not objNH.Taxation = 国税地方税 Then 地方税 = 0: Exit Function
    
    Dim dblTax As Double
    dblTax = 0.05
    
    地方税 = WorksheetFunction.RoundDown(IntPerNote(value) * dblTax, 0) * objNH.current額面金額(value) / 券面()
End Function

Public Function 源泉税(value As Variant, objNH As Noteholder) As Double

    源泉税 = 国税(value, objNH) + 地方税(value, objNH)
End Function

Public Function 差引支払額(value As Variant, objNH As Noteholder) As Double

    差引支払額 = 利息源泉徴収前(value, objNH) - 源泉税(value, objNH)
End Function

'***** Accrued Interest *****
Public Function AccruedInterest(value As Variant, objNH As Noteholder) As Double
    AccruedInterest = AccIntPerNote(value) * objNH.current額面金額(value) / 券面()
End Function

Public Function 国税forAI(value As Variant, objNH As Noteholder) As Double

    If objNH.Taxation = 非課税 Then 国税forAI = 0: Exit Function
    
    Dim dblTax As Double
    dblTax = 0.15315
    
    国税forAI = WorksheetFunction.RoundDown(AccIntPerNote(value) * dblTax, 0) * objNH.current額面金額(value) / 券面()
End Function

Public Function 地方税forAI(value As Variant, objNH As Noteholder) As Double

    If Not objNH.Taxation = 国税地方税 Then 地方税forAI = 0: Exit Function
    
    Dim dblTax As Double
    dblTax = 0.05
    
    地方税forAI = WorksheetFunction.RoundDown(AccIntPerNote(value) * dblTax, 0) * objNH.current額面金額(value) / 券面()
End Function

Public Function 源泉税forAI(value As Variant, objNH As Noteholder) As Double

    源泉税forAI = 国税forAI(value, objNH) + 地方税forAI(value, objNH)
End Function

Public Function 差引支払額forAI(value As Variant, objNH As Noteholder) As Double

    差引支払額forAI = AccruedInterest(value, objNH) - 源泉税forAI(value, objNH)
End Function

Private Function AccIntPerNote(value As Variant) As Double
            
    AccIntPerNote = Round(current券面(value) * AppliedCouponRate(value) * _
                (value - 起算日(ModifiedAppliedNotePayment(value))) / 365, 0)
                
End Function

Public Function ModifiedAppliedNotePayment(value As Variant) As NotePayment
    
    Dim i As Integer
    For i = 1 To NotePayments.Count
    
        If NotePayments.Item(i).PaymentType = Coupon And _
            NotePayments.Item(i).PaymentDate > value Then _
            Set ModifiedAppliedNotePayment = NotePayments.Item(i): Exit Function
    Next
    
    
    Err.Raise 601, "Invalid Coupon Date Reference for AccInt", "ModifiedAppliedNotePayment"
End Function





'***** Validation ****
Public Property Get IsValid() As Boolean
  IsValid = (objValid.Count = 0)
End Property

Private Sub Class_Initialize()

  Set objValid = New BrokenRules
  Set colDenominations = New Denominations
  Set colNotePayments = New NotePayments
  Set colNoteholders = New Noteholders
  
    
  '起動時に何らかのルール違反があることがわかっているのなら、
  '違反ルールのリストを初期化するコードを追加します。
  '
  '[Syntax]
  ' objValid.RuleBroken "RuleName", True
  objValid.RuleBroken "SeriesNum", True
  objValid.RuleBroken "発行日", True
  objValid.RuleBroken "償還日", True
  objValid.RuleBroken "額面金額", True
  objValid.RuleBroken "券面", True
  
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







