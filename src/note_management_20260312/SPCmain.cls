VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "SPCmain"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Event Valid(IsValid As Boolean)

Private Type Props
    
    Conduit As String * 20
        
End Type

Private WithEvents colLRNs As LRNs
Attribute colLRNs.VB_VarHelpID = -1

Private cn As adodb.Connection

Private udtProps As Props
Private WithEvents objValid As BrokenRules
Attribute objValid.VB_VarHelpID = -1

'*********************************** Properties ***********************************

'********** Conduit **********
Public Property Let Conduit(value As String)
    udtProps.Conduit = value
    objValid.RuleBroken "Conduit", False
End Property

Public Property Get Conduit() As String
    Conduit = Trim$(udtProps.Conduit)
End Property


'***** colLRNs *****
Public Property Get LRNs() As LRNs
    Set LRNs = colLRNs
End Property


'********** DB Connection **********
'********** [Private Function] database connection/disconnection **********
Private Sub connect(value As String)
    
    Set cn = New adodb.Connection
    cn.ConnectionString = "Provider=Microsoft.ACE.OLEDB.12.0;" & _
                            "Data Source=" & value
    cn.Open
    
End Sub

Private Sub disconnect()
    cn.Close
    Set cn = Nothing
End Sub

'********** Public Function **********
Public Function DBPath()
'database pathの取得

    Dim xlSheet As Excel.Worksheet
    Set xlSheet = ThisWorkbook.Sheets("Default")
    
    Dim path As String
    path = ThisWorkbook.path & "\db\" & xlSheet.Range("dbPath")

    
    If path = "" Then
        path = Application.GetOpenFilename(FileFilter:="Access(*.mdb),*.mdb", _
                Title:="Select Access Database", MultiSelect:=False)
        
        If path = "False" Then
            xlSheet.Range("dbPath") = ""
            MsgBox "Not Found.", vbExclamation, "Warning!"
            Exit Function
        Else
            xlSheet.Range("dbPath") = path
        End If
        
    End If
    Set xlSheet = Nothing
    
    DBPath = path
End Function

'***** calc. coupon *****
Public Sub updateCoupon()

    Call FetchLRNs
    
    Dim xlSheet As Excel.Worksheet
    Set xlSheet = ThisWorkbook.Sheets("Query_Coupon")
    
    Dim varReference  As Variant
    varReference = xlSheet.Range("CouponDate")
    
    Dim blnExclusive As Boolean
    blnExclusive = xlSheet.Range("Statements")
    
    Dim varActualPaymentDate As Variant
    varActualPaymentDate = xlSheet.Range("ActualPaymentDate")
    Dim FaceAmount As Double
    Dim GrossCouponAmount As Double
    Dim WithholdingTax As Double
        
    Dim CpnSt As a_CouponStatement
    Set CpnSt = New a_CouponStatement
    
    Dim rng As Excel.Range
    Set rng = xlSheet.Range("Output_Coupon").CurrentRegion
    
    rng.ClearContents
        
    Dim i As Integer
    Dim j As Integer
    Dim k As Integer
    j = 1
    k = 1
    For i = 1 To LRNs.Count
        
        If Not LRNs.Item(i).IsCouponPayment(varReference) Then GoTo Continue:
        
        rng.Cells(j, 1) = "【 Series_" & WorksheetFunction.Text(CInt(LRNs.Item(i).SeriesNum), "00") & " " & _
                        WorksheetFunction.Text(LRNs.Item(i).AppliedCouponRate(varReference), "0.00%") & _
                        " due " & WorksheetFunction.Text(LRNs.Item(i).償還日, "yyyy/mm/dd") & _
                        " [Coupon Date:" & WorksheetFunction.Text(varReference, "yyyy/mm/dd") & "] Denomination:" & _
                        WorksheetFunction.Text(LRNs.Item(i).current券面(varReference) / 1000000, "#,##0.0") & "Mil 】"
        
        FaceAmount = 0
        GrossCouponAmount = 0
        WithholdingTax = 0
        
        j = j + 1
        
        For k = 1 To LRNs.Item(i).Noteholders.Count
            rng.Cells(j, 1) = LRNs.Item(i).Noteholders.Item(k).reference
            rng.Cells(j, 2) = LRNs.Item(i).Noteholders.Item(k).名前
            rng.Cells(j, 3) = LRNs.Item(i).Noteholders.Item(k).住所
            rng.Cells(j, 4) = LRNs.Item(i).SeriesNum: rng.Cells(j, 4).NumberFormat = "#,##0"
            rng.Cells(j, 5) = LRNs.Item(i).Noteholders.Item(k).券面数: rng.Cells(j, 5).NumberFormat = "#,##0"
            rng.Cells(j, 6) = LRNs.Item(i).Noteholders.Item(k).current額面金額(varReference): _
                                rng.Cells(j, 6).NumberFormat = "#,##0"
                                '***Partly Redemptionが行われても額面金額は当初の金額を表示***
            rng.Cells(j, 7) = LRNs.Item(i).起算日(LRNs.Item(i).AppliedNotePayment(varReference)): _
                                rng.Cells(j, 7).NumberFormat = "yyyy/mm/dd"
            rng.Cells(j, 8) = LRNs.Item(i).AppliedNotePayment(varReference).PaymentDate: _
                                rng.Cells(j, 8).NumberFormat = "yyyy/mm/dd"
            rng.Cells(j, 9) = LRNs.Item(i).利息源泉徴収前(varReference, LRNs.Item(i).Noteholders.Item(k)): _
                                rng.Cells(j, 9).NumberFormat = "#,##0"
            rng.Cells(j, 10) = LRNs.Item(i).源泉税(varReference, LRNs.Item(i).Noteholders.Item(k)): _
                                rng.Cells(j, 10).NumberFormat = "#,##0"
            rng.Cells(j, 11) = LRNs.Item(i).国税(varReference, LRNs.Item(i).Noteholders.Item(k)): _
                                rng.Cells(j, 11).NumberFormat = "#,##0"
            rng.Cells(j, 12) = LRNs.Item(i).地方税(varReference, LRNs.Item(i).Noteholders.Item(k)): _
                                rng.Cells(j, 12).NumberFormat = "#,##0"
            rng.Cells(j, 13) = LRNs.Item(i).差引支払額(varReference, LRNs.Item(i).Noteholders.Item(k)): _
                                rng.Cells(j, 13).NumberFormat = "#,##0"
            rng.Cells(j, 14) = LRNs.Item(i).Noteholders.Item(k).課税取扱()
            rng.Cells(j, 15) = LRNs.Item(i).Noteholders.Item(k).備考
            
            j = j + 1
            
            FaceAmount = FaceAmount + LRNs.Item(i).Noteholders.Item(k).current額面金額(varReference)
            GrossCouponAmount = _
                GrossCouponAmount + LRNs.Item(i).利息源泉徴収前(varReference, LRNs.Item(i).Noteholders.Item(k))
            WithholdingTax = WithholdingTax + LRNs.Item(i).源泉税(varReference, LRNs.Item(i).Noteholders.Item(k))
            
        Next
        
        Dim bln As Boolean
        If Not blnExclusive Then _
            bln = CpnSt.CreateCouponStatement(CInt(Conduit()), _
                                                CInt(LRNs.Item(i).SeriesNum), _
                                                LRNs.Item(i).CouponRate(), _
                                                LRNs.Item(i).償還日, _
                                                FaceAmount, _
                                                LRNs.Item(i).起算日(LRNs.Item(i).AppliedNotePayment(varReference)), _
                                                LRNs.Item(i).AppliedNotePayment(varReference).PaymentDate, _
                                                varActualPaymentDate, _
                                                GrossCouponAmount, _
                                                WithholdingTax)
                                                        
        rng.Cells(j, 1) = " "
        j = j + 1
            
Continue:
    Next
    
    Set rng = Nothing
    Set CpnSt = Nothing
    Set xlSheet = Nothing
End Sub

'***** Outstanding Balance *****
Public Sub OutstandingBalance()

    Call FetchLRNs
    
    Dim xlSheet As Excel.Worksheet
    Set xlSheet = ThisWorkbook.Sheets("Query_Balance")
    
    Dim varReference  As Variant
    varReference = xlSheet.Range("BalanceReference")
    
    Dim blnExclusive As Boolean
    blnExclusive = xlSheet.Range("Exclusive")
    
    Dim rng As Excel.Range
    Set rng = xlSheet.Range("Output_Balance").CurrentRegion
    
    rng.ClearContents
        
    Dim i As Integer
    Dim j As Integer
    j = 1
    For i = 1 To LRNs.Count
    
        If blnExclusive And LRNs.Item(i).OutstandingBalance(varReference) = 0 Then GoTo Continue:
        
        rng.Cells(j, 1) = LRNs.Item(i).SeriesNum: rng.Cells(j, 1).NumberFormat = "#,##0"
        rng.Cells(j, 2) = LRNs.Item(i).CouponRate(): rng.Cells(j, 2).NumberFormat = "0.00%"
        rng.Cells(j, 3) = LRNs.Item(i).券面: rng.Cells(j, 3).NumberFormat = "#,##0"
        rng.Cells(j, 4) = LRNs.Item(i).発行日: rng.Cells(j, 4).NumberFormat = "yyyy/mm/d"
        rng.Cells(j, 5) = LRNs.Item(i).払込日: rng.Cells(j, 5).NumberFormat = "yyyy/mm/d"
        rng.Cells(j, 6) = LRNs.Item(i).償還日: rng.Cells(j, 6).NumberFormat = "yyyy/mm/d"
        rng.Cells(j, 7) = LRNs.Item(i).PuttableDate: rng.Cells(j, 7).NumberFormat = "yyyy/mm/d"
        rng.Cells(j, 8) = LRNs.Item(i).額面金額: rng.Cells(j, 8).NumberFormat = "#,##0"
        rng.Cells(j, 9) = LRNs.Item(i).OutstandingBalance(varReference): rng.Cells(j, 9).NumberFormat = "#,##0"
        rng.Cells(j, 10) = LRNs.Item(i).RedeemedAmount(varReference): rng.Cells(j, 10).NumberFormat = "#,##0"
        
        j = j + 1
    
Continue:

    Next

    Set rng = Nothing
    Set xlSheet = Nothing
End Sub

'***** Noteholders by LRN *****
Public Sub updateNoteholders()

    Call FetchLRNs
    
    Dim xlSheet As Excel.Worksheet
    Set xlSheet = ThisWorkbook.Sheets("Query_Series")
    
    Dim SeriesNum  As Integer
    SeriesNum = xlSheet.Range("Query_SeriesNum")
    
    Dim varReference As Variant
    varReference = xlSheet.Range("Query_Reference")
        
    Dim rng As Excel.Range
    Set rng = xlSheet.Range("Output_Series").CurrentRegion
    
    rng.ClearContents
        
    Dim i As Integer
    For i = 1 To LRNs.Count
        If CInt(LRNs.Item(i).SeriesNum) = SeriesNum Then Exit For
    Next
    
    xlSheet.Range("Query_IssueDate") = LRNs.Item(i).発行日
    xlSheet.Range("Query_Maturity") = LRNs.Item(i).償還日
    xlSheet.Range("Query_PuttableDate") = LRNs.Item(i).PuttableDate
    xlSheet.Range("Query_CouponRate") = LRNs.Item(i).CouponRate()
        
    Dim j As Integer
    Dim k As Integer
    j = 1
    For k = 1 To LRNs.Item(i).Noteholders.Count
            
        rng.Cells(j, 1) = LRNs.Item(i).Noteholders.Item(k).reference
        rng.Cells(j, 2) = LRNs.Item(i).Noteholders.Item(k).名前
        rng.Cells(j, 3) = LRNs.Item(i).Noteholders.Item(k).住所
        rng.Cells(j, 4) = LRNs.Item(i).SeriesNum: rng.Cells(j, 4).NumberFormat = "#,##0"
        rng.Cells(j, 5) = LRNs.Item(i).Noteholders.Item(k).current額面金額(varReference): rng.Cells(j, 5).NumberFormat = "#,##0"
        rng.Cells(j, 6) = LRNs.Item(i).Noteholders.Item(k).券面数: rng.Cells(j, 6).NumberFormat = "#,##0"
        rng.Cells(j, 7) = LRNs.Item(i).Noteholders.Item(k).払込金額: rng.Cells(j, 7).NumberFormat = "#,##0"
        rng.Cells(j, 8) = LRNs.Item(i).Noteholders.Item(k).社債を取得した日: rng.Cells(j, 8).NumberFormat = "yyyy/mm/dd"
        rng.Cells(j, 9) = LRNs.Item(i).Noteholders.Item(k).金銭以外の財産の給付
        rng.Cells(j, 10) = CStr(LRNs.Item(i).Noteholders.Item(k).相殺決済)
        rng.Cells(j, 11) = LRNs.Item(i).Noteholders.Item(k).PutDate: rng.Cells(j, 10).NumberFormat = "yyy/mm/dd"
        rng.Cells(j, 12) = LRNs.Item(i).Noteholders.Item(k).Deferred: rng.Cells(j, 10).NumberFormat = "yyyy/mm/dd"
        rng.Cells(j, 13) = CStr(LRNs.Item(i).Noteholders.Item(k).IsDeferred)
        rng.Cells(j, 14) = LRNs.Item(i).Noteholders.Item(k).課税取扱()
        rng.Cells(j, 15) = LRNs.Item(i).Noteholders.Item(k).備考
        
        j = j + 1
    
    Next

    Set rng = Nothing
    Set xlSheet = Nothing
End Sub

'***** Noteholders by Put *****
Public Sub updatePut()

    Call FetchLRNs
    
    Dim xlSheet As Excel.Worksheet
    Set xlSheet = ThisWorkbook.Sheets("Query_Put")
    
    Dim SeriesNum  As Integer
    SeriesNum = xlSheet.Range("Query_SeriesNum_Put")
    
    Dim varReference As Variant
    varReference = xlSheet.Range("Query_Reference_Put")
    
    Dim blnSort As Boolean
    blnSort = xlSheet.Range("SortByPutDate")
        
    Dim rng As Excel.Range
    Set rng = xlSheet.Range("Output_Put").CurrentRegion
    
    rng.ClearContents
    
    Dim i As Integer
    Dim j As Integer
    Dim k As Integer
    
    Dim com As Variant
        
    j = 0
    For i = 1 To LRNs.Count
    

        For k = 1 To LRNs.Item(i).Noteholders.Count
            
            If LRNs.Item(i).Noteholders.Item(k).IsDeferred Then
                If SeriesNum > 0 And CInt(LRNs.Item(i).SeriesNum) <> SeriesNum Then GoTo Continue
                
                j = j + 1
                
                rng.Cells(j, 1) = LRNs.Item(i).Noteholders.Item(k).reference
                rng.Cells(j, 2) = LRNs.Item(i).Noteholders.Item(k).名前
                rng.Cells(j, 3) = LRNs.Item(i).Noteholders.Item(k).住所
                rng.Cells(j, 4) = LRNs.Item(i).SeriesNum: rng.Cells(j, 4).NumberFormat = "#,##0"
                rng.Cells(j, 5) = LRNs.Item(i).Noteholders.Item(k).current額面金額(varReference): rng.Cells(j, 5).NumberFormat = "#,##0"
                rng.Cells(j, 6) = LRNs.Item(i).Noteholders.Item(k).券面数: rng.Cells(j, 6).NumberFormat = "#,##0"
                rng.Cells(j, 7) = LRNs.Item(i).Noteholders.Item(k).払込金額: rng.Cells(j, 7).NumberFormat = "#,##0"
                rng.Cells(j, 8) = LRNs.Item(i).Noteholders.Item(k).社債を取得した日: rng.Cells(j, 8).NumberFormat = "yyyy/mm/dd"
                rng.Cells(j, 9) = LRNs.Item(i).Noteholders.Item(k).金銭以外の財産の給付
                rng.Cells(j, 10) = CStr(LRNs.Item(i).Noteholders.Item(k).相殺決済)
                rng.Cells(j, 11) = LRNs.Item(i).Noteholders.Item(k).PutDate: rng.Cells(j, 10).NumberFormat = "yyy/mm/dd"
                rng.Cells(j, 12) = LRNs.Item(i).Noteholders.Item(k).Deferred: rng.Cells(j, 10).NumberFormat = "yyyy/mm/dd"
                rng.Cells(j, 13) = CStr(LRNs.Item(i).Noteholders.Item(k).IsDeferred)
                rng.Cells(j, 14) = LRNs.Item(i).Noteholders.Item(k).課税取扱()
                rng.Cells(j, 15) = LRNs.Item(i).Noteholders.Item(k).備考
                
                
            End If
Continue:
        Next 'k
    Next 'i
    
    
    'sort
    If blnSort Then _
        xlSheet.Range(rng.Cells(1, 1), rng.Cells(j, 15)).Sort Key1:=rng.Cells(1, 11), order1:=xlAscending
    
    
    

    Set rng = Nothing
    Set xlSheet = Nothing
End Sub

'***** Noteholders for BuyBack by LRN *****
Public Sub updateNoteholdersForBuyBack()

    Call FetchLRNs
    
    Dim xlSheet As Excel.Worksheet
    Set xlSheet = ThisWorkbook.Sheets("Query_BuyBack")
    
    Dim SeriesNum  As Integer
    SeriesNum = xlSheet.Range("old_SeriesNum")
    
    Dim varReference As Variant
    varReference = xlSheet.Range("BuyBack_SettlementDate")
        
    Dim rng As Excel.Range
    Set rng = xlSheet.Range("Output_BuyBack").CurrentRegion
    
    rng.ClearContents
        
    Dim i As Integer
    For i = 1 To LRNs.Count
        If CInt(LRNs.Item(i).SeriesNum) = SeriesNum Then Exit For
    Next
    
    xlSheet.Range("old_IssueDate") = LRNs.Item(i).発行日
    xlSheet.Range("old_Maturity") = LRNs.Item(i).償還日
    xlSheet.Range("old_CouponRate") = LRNs.Item(i).CouponRate()
    xlSheet.Range("old_IssueAmount") = LRNs.Item(i).OutstandingBalance(varReference)
    xlSheet.Range("old_Denomination") = LRNs.Item(i).current券面(varReference)
    
    Dim j As Integer
    Dim k As Integer
    j = 1
    For k = 1 To LRNs.Item(i).Noteholders.Count
            
        rng.Cells(j, 1) = LRNs.Item(i).Noteholders.Item(k).reference
        rng.Cells(j, 2) = LRNs.Item(i).Noteholders.Item(k).名前
        rng.Cells(j, 3) = LRNs.Item(i).Noteholders.Item(k).住所
        rng.Cells(j, 4) = LRNs.Item(i).SeriesNum: rng.Cells(j, 4).NumberFormat = "#,##0"
        rng.Cells(j, 5) = LRNs.Item(i).Noteholders.Item(k).券面数: rng.Cells(j, 5).NumberFormat = "#,##0"
        rng.Cells(j, 6) = LRNs.Item(i).Noteholders.Item(k).current額面金額(varReference): _
                            rng.Cells(j, 6).NumberFormat = "#,##0"
                            '***Partly Redemptionが行われても額面金額は当初の金額を表示***
        rng.Cells(j, 7) = LRNs.Item(i).起算日(LRNs.Item(i).ModifiedAppliedNotePayment(varReference)): _
                            rng.Cells(j, 7).NumberFormat = "yyyy/mm/dd"
        
        rng.Cells(j, 8) = LRNs.Item(i).AccruedInterest(varReference, LRNs.Item(i).Noteholders.Item(k)): _
                            rng.Cells(j, 8).NumberFormat = "#,##0"
        rng.Cells(j, 9) = LRNs.Item(i).源泉税forAI(varReference, LRNs.Item(i).Noteholders.Item(k)): _
                            rng.Cells(j, 9).NumberFormat = "#,##0"
        rng.Cells(j, 10) = LRNs.Item(i).国税forAI(varReference, LRNs.Item(i).Noteholders.Item(k)): _
                            rng.Cells(j, 10).NumberFormat = "#,##0"
        rng.Cells(j, 11) = LRNs.Item(i).地方税forAI(varReference, LRNs.Item(i).Noteholders.Item(k)): _
                            rng.Cells(j, 11).NumberFormat = "#,##0"
        rng.Cells(j, 12) = LRNs.Item(i).差引支払額forAI(varReference, LRNs.Item(i).Noteholders.Item(k)): _
                            rng.Cells(j, 12).NumberFormat = "#,##0"
        rng.Cells(j, 13) = LRNs.Item(i).Noteholders.Item(k).課税取扱()
        rng.Cells(j, 14) = LRNs.Item(i).Noteholders.Item(k).備考
        
        j = j + 1
    
    Next

    Set rng = Nothing
    Set xlSheet = Nothing
End Sub


'***** Create PSA *****
Public Sub createPSA()
    Call FetchLRNs
    
    Dim xlSheet As Excel.Worksheet
    Set xlSheet = ThisWorkbook.Sheets("Query_BuyBack")
    
    Dim SeriesNum  As Integer
    SeriesNum = xlSheet.Range("old_SeriesNum")
    
    Dim newSeriesNum As Integer
    newSeriesNum = xlSheet.Range("new_SeriesNum")
    
    Dim varReference As Variant
    varReference = xlSheet.Range("BuyBack_SettlementDate")
            
    Dim i As Integer
    For i = 1 To LRNs.Count
        If CInt(LRNs.Item(i).SeriesNum) = SeriesNum Then Exit For
    Next
        
    Dim objDoc As a_PSA
        
    'Dim j As Integer
    Dim k As Integer
    'j = 1
    For k = 1 To LRNs.Item(i).Noteholders.Count
        
        If LRNs.Item(i).Noteholders.Item(k).current額面金額(varReference) > 0 Then
        
            Set objDoc = New a_PSA
            If objDoc.createPSA(CInt(Conduit()), _
                                LRNs.Item(i).SeriesNum, _
                                CInt(Mid(LRNs.Item(i).Noteholders.Item(k).reference, 8)), _
                                LRNs.Item(i).Noteholders.Item(k).名前, _
                                LRNs.Item(i).Noteholders.Item(k).住所, _
                                LRNs.Item(i).Noteholders.Item(k).current額面金額(varReference), _
                                LRNs.Item(i).AccruedInterest(varReference, LRNs.Item(i).Noteholders.Item(k)), _
                                LRNs.Item(i).差引支払額forAI(varReference, LRNs.Item(i).Noteholders.Item(k)), _
                                LRNs.Item(i).償還日, _
                                newSeriesNum) Then
            
            Else
                Err.Raise 602, "Unexpected Error for 社債権譲渡契約書", "create 社債権譲渡契約書"
            End If
            
        End If
    
    Next

    'Set rng = Nothing
    Set xlSheet = Nothing
End Sub

'***** Create Subscription Doc *****
Public Sub createSubscriptionDoc()
    Call FetchLRNs
    
    Dim xlSheet As Excel.Worksheet
    Set xlSheet = ThisWorkbook.Sheets("Query_BuyBack")
    
    Dim SeriesNum  As Integer
    SeriesNum = xlSheet.Range("new_SeriesNum")
    
    Dim IssueDate As Variant
    IssueDate = xlSheet.Range("new_IssueDate")
    
    Dim Maturity As Variant
    Maturity = xlSheet.Range("new_Maturity")
    
    Dim PuttableDate As Variant
    PuttableDate = xlSheet.Range("new_PuttableDate")
    
    Dim CouponRate As Double
    CouponRate = xlSheet.Range("new_CouponRate")
    
    Dim FaceAmount As Double
    FaceAmount = xlSheet.Range("new_IssueAmount")
    
    
    Dim Denomination As Double
    Denomination = xlSheet.Range("new_Denomination")
    
    Dim YTM As Double
    YTM = xlSheet.Range("YearToMaturity")
    
    Dim YTP As Double
    YTP = xlSheet.Range("YearToPut")
    
    Dim Subscription_Commence As Variant
    Subscription_Commence = xlSheet.Range("Subscription_Commence")
    
    Dim Subscription_End As Variant
    Subscription_End = xlSheet.Range("Subscription_End")
    
    Dim old_SeriesNum As Integer
    old_SeriesNum = xlSheet.Range("old_SeriesNum")
    
    
    
    
    Dim varReference As Variant
    varReference = xlSheet.Range("BuyBack_SettlementDate")
            
    Dim i As Integer
    For i = 1 To LRNs.Count
        If CInt(LRNs.Item(i).SeriesNum) = old_SeriesNum Then Exit For
    Next
        
    Dim objDoc As a_SubscriptionDoc
        
    'Dim j As Integer
    Dim k As Integer
    'j = 1
    For k = 1 To LRNs.Item(i).Noteholders.Count
    
        If LRNs.Item(i).Noteholders.Item(k).current額面金額(varReference) > 0 Then
        
            Set objDoc = New a_SubscriptionDoc
            If objDoc.createSubscriptionDoc(CInt(Conduit()), _
                                            SeriesNum, _
                                            CInt(Mid(LRNs.Item(i).Noteholders.Item(k).reference, 8)), _
                                            LRNs.Item(i).Noteholders.Item(k).名前, _
                                            Maturity, _
                                            Subscription_Commence, _
                                            Subscription_End, _
                                            IssueDate, _
                                            YTM, _
                                            CouponRate, _
                                            FaceAmount, _
                                            Denomination, _
                                            PuttableDate, _
                                            YTP, _
                                            LRNs.Item(i).SeriesNum, _
                                            LRNs.Item(i).Noteholders.Item(k).額面金額, _
                                            LRNs.Item(i).Noteholders.Item(k).券面数) Then
            
            Else
                Err.Raise 603, "Unexpected Error for Subscription Doc", "create Subscription Doc"
            End If
            
        End If
        
    Next

    'Set rng = Nothing
    Set xlSheet = Nothing
End Sub

'***** Create CallNotice *****
Public Sub createCallNotice()
    Call FetchLRNs
    
    Dim xlSheet As Excel.Worksheet
    Set xlSheet = ThisWorkbook.Sheets("Query_BuyBack")
    
    Dim SeriesNum  As Integer
    SeriesNum = xlSheet.Range("old_SeriesNum")
    
    Dim newSeriesNum As Integer
    newSeriesNum = xlSheet.Range("new_SeriesNum")
    
    Dim varReference As Variant
    varReference = xlSheet.Range("BuyBack_SettlementDate")
            
    Dim i As Integer
    For i = 1 To LRNs.Count
        If CInt(LRNs.Item(i).SeriesNum) = SeriesNum Then Exit For
    Next
        
    Dim objDoc As a_CallNotice
        
    'Dim j As Integer
    Dim k As Integer
    'j = 1
    For k = 1 To LRNs.Item(i).Noteholders.Count
        
        If LRNs.Item(i).Noteholders.Item(k).current額面金額(varReference) > 0 Then
        
            Set objDoc = New a_CallNotice
            If objDoc.createCallNotice(CInt(Conduit()), _
                                LRNs.Item(i).SeriesNum, _
                                CInt(Mid(LRNs.Item(i).Noteholders.Item(k).reference, 8)), _
                                LRNs.Item(i).Noteholders.Item(k).名前, _
                                LRNs.Item(i).Noteholders.Item(k).住所, _
                                LRNs.Item(i).Noteholders.Item(k).current額面金額(varReference), _
                                LRNs.Item(i).利息源泉徴収前(varReference, LRNs.Item(i).Noteholders.Item(k)), _
                                LRNs.Item(i).差引支払額(varReference, LRNs.Item(i).Noteholders.Item(k)), _
                                LRNs.Item(i).償還日, _
                                CInt(LRNs.Item(i).Noteholders.Item(k).券面数)) Then
            
            Else
                Err.Raise 602, "Unexpected Error for 社債繰上償還通知書", "create 社債繰上償還通知書"
            End If
            
        End If
    
    Next

    'Set rng = Nothing
    Set xlSheet = Nothing
End Sub





















'********** fetch LRNs **********
Private Sub FetchLRNs()
    On Error Resume Next
    
    Call connect(DBPath())
    
    Dim rs As adodb.Recordset
    Dim rs2 As adodb.Recordset
    Dim rs3 As adodb.Recordset
    Dim rs4 As adodb.Recordset
    Dim rs5 As adodb.Recordset
    Dim rs6 As adodb.Recordset
    
    Dim sql As String
    sql = "SELECT * FROM Series"
    Set rs = New adodb.Recordset
    rs.Open sql, cn
    
    Dim i As Integer
    Dim j As Integer
    
    i = 1
    
    Dim obj As LRN
    Do Until rs.EOF
        Set obj = colLRNs.Add
        
        With obj
            .SeriesNum = rs!SeriesNum
            .発行日 = rs!発行日
            .償還日 = rs!償還日
            .利率 = rs!利率
            .額面金額 = rs!額面金額
            .券面 = rs!券面
            .PuttableDate = rs!PuttableDate
            .払込日 = rs!払込日
        End With
        
        'fetch Noteholder(s)
        sql = "SELECT * FROM Noteholder WHERE ((Noteholder.[SeriesNum])=" & _
                    obj.SeriesNum & ")" & "ORDER BY Reference"
        Set rs2 = New adodb.Recordset
        rs2.Open sql, cn
        
        j = 1
        Dim obj2 As Noteholder
        Do Until rs2.EOF
            Set obj2 = colLRNs.Item(i).Noteholders.Add
            
            With obj2
                .reference = rs2!reference
                .名前 = rs2!名前
                .住所 = rs2!住所
                .額面金額 = rs2!額面金額
                If Not IsNull(rs2!Taxation) Then _
                    .Taxation = rs2!Taxation            'Data TypeがIntergerのため、Nullに対応する必要がある。
                .PutDate = rs2!PutDate
                .Deferred = rs2!Deferred
                .IsDeferred = rs2!IsDeferred
                
                .券面数 = rs2!券面数
                .払込金額 = rs2!払込金額
                .社債を取得した日 = rs2!社債を取得した日
                .金銭以外の財産の給付 = rs2!金銭以外の財産の給付
                If rs2!相殺決済 = 0 Then
                    .相殺決済 = False
                Else
                    .相殺決済 = True
                End If
                .備考 = rs2!備考
            End With
            
            'fetch BankInfo(s)
            sql = "SELECT * FROM BankInfo WHERE ((BankInfo.[NoteholderID])=" & _
                        rs2!NoteholderID & ")" & "ORDER BY EffectiveDate DESC"
            Set rs3 = New adodb.Recordset
            rs3.Open sql, cn
            
            Dim obj3 As BankInfo
            Do Until rs3.EOF
                Set obj3 = colLRNs.Item(i).Noteholders.Item(j).BankInfos.Add
                
                With obj3
                    .EffectiveDate = rs3!EffectiveDate
                    .銀行 = rs3!銀行
                    .銀行code = rs3!銀行code
                    .支店 = rs3!支店
                    .支店code = rs3!支店code
                    .口座 = rs3!口座
                    .口座code = rs3!口座code
                    .番号 = rs3!番号
                    .名義 = rs3!名義
                End With
                
                rs3.MoveNext
                Set obj3 = Nothing
            Loop 'BankInfo
            Set rs3 = Nothing
            
            'fetch Successor(s)
            sql = "SELECT * FROM Successor WHERE ((Successor.[NoteholderID])=" & _
                        rs2!NoteholderID & ")" & "ORDER BY SettlementDate DESC"
            Set rs4 = New adodb.Recordset
            rs4.Open sql, cn
            
            Dim obj4 As Successor
            Do Until rs4.EOF
                Set obj4 = colLRNs.Item(i).Noteholders.Item(j).Successors.Add
                
                With obj4
                    .TradeDate = rs4!TradeDate
                    .SettlementDate = rs4!SettlementDate
                    '[under construction]
                
                
                End With
                
                rs4.MoveNext
                Set obj4 = Nothing
            Loop 'Successor
            Set rs4 = Nothing
            
            j = j + 1
            rs2.MoveNext
            Set obj2 = Nothing
        Loop 'Noteholder
        Set rs2 = Nothing
        
        'fetch NotePayment(s)
        sql = "SELECT * FROM NotePayment WHERE ((NotePayment.[SeriesNum])=" & _
                    obj.SeriesNum & ")" & "ORDER BY 支払日"
        Set rs5 = New adodb.Recordset
        rs5.Open sql, cn
        
        Dim obj5 As NotePayment
        Do Until rs5.EOF
            Set obj5 = colLRNs.Item(i).NotePayments.Add
            
            With obj5
                .PaymentDate = rs5!支払日
                .PaymentType = rs5!Type
                If Not IsNull(rs5!利率) Then _
                    .利率 = rs5!利率                    'Data TypeがDoubleのため、Nullに対応する必要がある。
            End With
                
            rs5.MoveNext
            Set obj5 = Nothing
        Loop ' NotePayment
        
        'fetch Denomination(s)
        sql = "SELECT * FROM Denomination WHERE ((Denomination.[SeriesNum])=" & _
                    obj.SeriesNum & ")" & "ORDER BY EffectiveDate"
        Set rs6 = New adodb.Recordset
        rs6.Open sql, cn
        
        Dim obj6 As Denomination
        Do Until rs6.EOF
            Set obj6 = colLRNs.Item(i).Denominations.Add
            
            With obj6
                .Amount = rs6!Amount
                .EffectiveDate = rs6!EffectiveDate
            End With
                
            rs6.MoveNext
            Set obj6 = Nothing
        Loop ' Denomination
        Set rs6 = Nothing
        
        i = i + 1
        rs.MoveNext
        Set obj = Nothing
    Loop 'LRN
    Set rs = Nothing
    
    Call disconnect
End Sub

'***** create Assignment Letter(s) *****
Public Sub createAssignment()

    Dim obj As a_PreparingAssignment
    Set obj = New a_PreparingAssignment
    
    If obj.assignment(Conduit()) Then
        MsgBox "Completed Successfully", vbOKOnly, "割当通知書"
    Else
        MsgBox "Error Occurred", vbOKOnly, "割当通知書"
    End If
    
    Set obj = Nothing

End Sub



'********** register a LRN in DB**********
Public Sub saveLRN()
    'On Error Resume Next
    
    Dim objLRN As LRN
    Set objLRN = createLRN()
    
    Call connect(DBPath())
    
    Dim rs As adodb.Recordset
    Dim sql As String
    
    '*****add Series(LRN)*****
    Set rs = New adodb.Recordset
    sql = "Series"
    rs.Open sql, cn, adodb.adOpenKeyset, adodb.adLockOptimistic
    
    rs.AddNew
    rs!SeriesNum = objLRN.SeriesNum
    rs!券面 = objLRN.券面
    rs!発行日 = objLRN.発行日
    rs!払込日 = objLRN.払込日
    rs!償還日 = objLRN.償還日
    rs!利率 = objLRN.利率
    rs!額面金額 = objLRN.額面金額
    rs!PuttableDate = objLRN.PuttableDate
    rs.Update
    rs.Close
    
    '*****add Notepayments*****
    Set rs = New adodb.Recordset
    sql = "Notepayment"
    rs.Open sql, cn, adodb.adOpenKeyset, adodb.adLockOptimistic
    
    Dim i As Integer
    For i = 1 To objLRN.NotePayments.Count
    
        rs.AddNew
        rs!SeriesNum = objLRN.SeriesNum
        rs!Type = objLRN.NotePayments.Item(i).PaymentType
        rs!支払日 = objLRN.NotePayments.Item(i).PaymentDate
        rs!利率 = objLRN.NotePayments.Item(i).利率
        rs.Update

    Next
    rs.Close
    
    '***** add Noteholders*****
    Set rs = New adodb.Recordset
    sql = "Noteholder"
    rs.Open sql, cn, adodb.adOpenKeyset, adodb.adLockOptimistic
    
    For i = 1 To objLRN.Noteholders.Count
    
        rs.AddNew
        rs!reference = objLRN.Noteholders.Item(i).reference
        rs!名前 = objLRN.Noteholders.Item(i).名前
        rs!住所 = objLRN.Noteholders.Item(i).住所
        rs!SeriesNum = objLRN.SeriesNum
        rs!額面金額 = objLRN.Noteholders.Item(i).額面金額
        rs!券面数 = objLRN.Noteholders.Item(i).券面数
        rs!払込金額 = objLRN.Noteholders.Item(i).払込金額
        rs!社債を取得した日 = objLRN.Noteholders.Item(i).社債を取得した日
        rs!金銭以外の財産の給付 = objLRN.Noteholders.Item(i).金銭以外の財産の給付
        If objLRN.Noteholders.Item(i).相殺決済 Then
            rs!相殺決済 = 1
        Else
            rs!相殺決済 = 0
        End If
        rs!Taxation = objLRN.Noteholders.Item(i).Taxation
        rs.Update
    
    Next
    rs.Close
    
    Call disconnect
    Set objLRN = Nothing
End Sub




Private Function createLRN() As LRN
    On Error Resume Next
    
    'ExcelシートのデータよりLRN Objectを作成
    
    Dim xlSheet As Excel.Worksheet
    Set xlSheet = ThisWorkbook.Sheets("Setting")
    
    'create a LRN object
    Dim objLRN As LRN
    Dim objNP As NotePayment
        
    Set objLRN = New LRN
    
    'LRN inherent attributes
    With objLRN
        .SeriesNum = xlSheet.Range("SeriesNum")
        .発行日 = xlSheet.Range("IssueDate")
        .払込日 = xlSheet.Range("IssueDate")
        .償還日 = xlSheet.Range("Maturity")
        '.利率 = xlSheet.Range("CouponRate")    *****deprecated*****
        .額面金額 = xlSheet.Range("FaceAmount") '発行総額
        .券面 = xlSheet.Range("Denomination")
        .PuttableDate = xlSheet.Range("PuttableDate")
    End With
        
    '[NotePayments]
    '*****Issuance*****
    Set objNP = objLRN.NotePayments.Add
    With objNP
        .PaymentType = Issuance
        .PaymentDate = objLRN.発行日
    End With
    Set objNP = Nothing
    
    '*****Redemption*****
    Set objNP = objLRN.NotePayments.Add
    With objNP
        .PaymentType = redemption
        .PaymentDate = objLRN.償還日
    End With
    Set objNP = Nothing
    
    '*****Coupon(s)*****
    '*****1st coupon confirming*****
    If DateSerial(year(objLRN.発行日), month(objLRN.発行日) + xlSheet.Range("Frequency") * 1, _
                day(xlSheet.Range("FirstCoupon"))) <> xlSheet.Range("FirstCoupon") Then _
        Err.Raise 600, , "1st Coupon不一致"
    
    Dim i As Integer
    Dim j As Integer
    i = 1
    
    Dim rng As Excel.Range
    Set rng = xlSheet.Range("CouponRate").CurrentRegion

    Do Until DateSerial(year(objLRN.発行日), month(objLRN.発行日) + xlSheet.Range("Frequency") * i, _
                day(xlSheet.Range("FirstCoupon"))) > objLRN.償還日
        
        
        Set objNP = objLRN.NotePayments.Add
        objNP.PaymentType = Coupon
        objNP.PaymentDate = DateSerial(year(objLRN.発行日), month(objLRN.発行日) + xlSheet.Range("Frequency") * i, _
                day(xlSheet.Range("FirstCoupon")))
        objNP.利率 = CouponRate(rng, objNP.PaymentDate)
        
        Set objNP = Nothing
        i = i + 1
    Loop '**** > objLRN.償還日
    Set rng = Nothing
    
    '*****Noteholder(s)*****
    Dim objNH As Noteholder
    Set rng = xlSheet.Range("Noteholders").CurrentRegion

    For i = 1 To rng.Rows.Count
        
        Set objNH = objLRN.Noteholders.Add
        
        With objNH
            .reference = "spc" & Conduit() & "/" & WorksheetFunction.Text(rng.Cells(i, 4), "00") & _
                        "/" & WorksheetFunction.Text(rng.Cells(i, 1), "000")
            .名前 = rng.Cells(i, 2)
            .住所 = rng.Cells(i, 3)
            .額面金額 = rng.Cells(i, 5)
            
            .券面数 = rng.Cells(i, 6)
            .払込金額 = rng.Cells(i, 7)
            .社債を取得した日 = rng.Cells(i, 8)
            .金銭以外の財産の給付 = rng.Cells(i, 9)
            If rng.Cells(i, 10) = "適用" Then
                .相殺決済 = True
            Else
                .相殺決済 = False
            End If
            
            .Taxation = rng.Cells(i, 14)
        
        End With
    
    Next
    
    Set createLRN = objLRN
        
    Set objLRN = Nothing
    Set xlSheet = Nothing
End Function

Private Function CouponRate(rng As Excel.Range, ref As Variant) As Double
    
    Dim i As Integer
    
    For i = 1 To rng.Rows.Count
    
        If rng.Cells(i, 3) >= ref Then
            CouponRate = rng.Cells(i, 2)
            Exit Function
        End If
    
    Next
    
    Err.Raise 600, , "Coupon Table不備(" & i & "行目)"
End Function








'***** Validation ****
Public Property Get IsValid() As Boolean
  IsValid = (objValid.Count = 0)
End Property

Private Sub Class_Initialize()

  Set objValid = New BrokenRules
  Set colLRNs = New LRNs
  
    
  '起動時に何らかのルール違反があることがわかっているのなら、
  '違反ルールのリストを初期化するコードを追加します。
  '
  '[Syntax]
  ' objValid.RuleBroken "RuleName", True
  objValid.RuleBroken "Conduit", True
  
  
  
  
  'fetch SPC num
  Dim xlSheet As Excel.Worksheet
  Set xlSheet = ThisWorkbook.Sheets("Setting")
  
  udtProps.Conduit = xlSheet.Range("SPCnum")
  
  Set xlSheet = Nothing

End Sub

Private Sub Class_Terminate()
    Set colLRNs = Nothing
    Set cn = Nothing
    Set objValid = Nothing
End Sub

Private Sub objValid_BrokenRule()
  RaiseEvent Valid(False)
End Sub

Private Sub objValid_NoBrokenRules()
  RaiseEvent Valid(True)
End Sub








