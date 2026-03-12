VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "a_SubscriptionDoc"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public Function createSubscriptionDoc(SpcNum As Integer, _
                                        SeriesNum As Integer, _
                                        NoteholderNum As Integer, _
                                        Name As String, _
                                        Maturity As Variant, _
                                        Subscription_Commence As Variant, _
                                        Subscription_End As Variant, _
                                        IssueDate As Variant, _
                                        YTM As Double, _
                                        CouponRate As Double, _
                                        FaceAmount As Double, _
                                        Denomination As Double, _
                                        PuttableDate As Variant, _
                                        YTP As Double, _
                                        old_SeriesNum As Integer, _
                                        old_FaceAmount As Double, _
                                        NumOfNotes As Double) As Boolean
                                        

    On Error GoTo ErrorHandler
    
    'create word object
    Dim strPath As String
    Dim xlDefault As Excel.Worksheet
    Set xlDefault = ThisWorkbook.Sheets("Default")
    strPath = ThisWorkbook.path & "\templates\" & xlDefault.Range("SubscriptionPackage")
    Set xlDefault = Nothing
    
    Dim wd As Word.Application
    Dim doc As Document
    Set wd = New Word.Application
    wd.Visible = True
    Set doc = wd.Documents.Open(strPath)
    
    
    Dim rngBookmark As Word.Range

    'replace bookmarks in the template
    
    '[NoteholderNum]
    Set rngBookmark = doc.Bookmarks("NoteholderNum").Range
    doc.Bookmarks("NoteholderNum").Delete
    rngBookmark.Text = WorksheetFunction.Text(NoteholderNum, "00")
    doc.Bookmarks.Add Name:="NoteholderNum", Range:=rngBookmark
        
    '[Name]
    Set rngBookmark = doc.Bookmarks("Name").Range
    doc.Bookmarks("Name").Delete
    rngBookmark.Text = Trim$(Name)
    doc.Bookmarks.Add Name:="Name", Range:=rngBookmark
    
    '[SeriesNum]
    Set rngBookmark = doc.Bookmarks("SeriesNum").Range
    doc.Bookmarks("SeriesNum").Delete
    rngBookmark.Text = WorksheetFunction.Text(SeriesNum, "#,##0")
    doc.Bookmarks.Add Name:="SeriesNum", Range:=rngBookmark
    
    Dim i As Integer
    Dim ref As String
    
    '[SeriesNumXX]
    For i = 2 To 12
        ref = "SeriesNum" & CStr(i)
        Set rngBookmark = doc.Bookmarks(ref).Range
        doc.Bookmarks(ref).Delete
        rngBookmark.Text = WorksheetFunction.Text(SeriesNum, "#,##0")
        doc.Bookmarks.Add Name:=ref, Range:=rngBookmark
    Next
    
    '[Maturity]
    Set rngBookmark = doc.Bookmarks("Maturity").Range
    doc.Bookmarks("Maturity").Delete
    rngBookmark.Text = WorksheetFunction.Text(Maturity, "yyyy?Nm??d??")
    doc.Bookmarks.Add Name:="Maturity", Range:=rngBookmark
    
    '[MaturityXX]
    For i = 2 To 4
    ref = "Maturity" & CStr(i)
        Set rngBookmark = doc.Bookmarks(ref).Range
        doc.Bookmarks(ref).Delete
        rngBookmark.Text = WorksheetFunction.Text(Maturity, "yyyy?Nm??d??")
        doc.Bookmarks.Add Name:=ref, Range:=rngBookmark
    Next
    
    '[Subscription_Commence]
    Set rngBookmark = doc.Bookmarks("Subscription_Commence").Range
    doc.Bookmarks("Subscription_Commence").Delete
    rngBookmark.Text = WorksheetFunction.Text(Subscription_Commence, "yyyy?Nm??d??")
    doc.Bookmarks.Add Name:="Subscription_Commence", Range:=rngBookmark
    
    '[Subscription_CommenceXX]
    For i = 2 To 4
    ref = "Subscription_Commence" & CStr(i)
        Set rngBookmark = doc.Bookmarks(ref).Range
        doc.Bookmarks(ref).Delete
        rngBookmark.Text = WorksheetFunction.Text(Subscription_Commence, "yyyy?Nm??d??")
        doc.Bookmarks.Add Name:=ref, Range:=rngBookmark
    Next
    
    '[Subscription_End]
    Set rngBookmark = doc.Bookmarks("Subscription_End").Range
    doc.Bookmarks("Subscription_End").Delete
    rngBookmark.Text = WorksheetFunction.Text(Subscription_End, "yyyy?Nm??d??")
    doc.Bookmarks.Add Name:="Subscription_End", Range:=rngBookmark
    
    '[Subscription_EndXX]
    For i = 2 To 3
    ref = "Subscription_End" & CStr(i)
        Set rngBookmark = doc.Bookmarks(ref).Range
        doc.Bookmarks(ref).Delete
        rngBookmark.Text = WorksheetFunction.Text(Subscription_End, "yyyy?Nm??d??")
        doc.Bookmarks.Add Name:=ref, Range:=rngBookmark
    Next
    
    '[IssueDate]
    Set rngBookmark = doc.Bookmarks("IssueDate").Range
    doc.Bookmarks("IssueDate").Delete
    rngBookmark.Text = WorksheetFunction.Text(IssueDate, "yyyy?Nm??d??")
    doc.Bookmarks.Add Name:="IssueDate", Range:=rngBookmark
    
    '[IssueDateXX]
    For i = 2 To 4
    ref = "IssueDate" & CStr(i)
        Set rngBookmark = doc.Bookmarks(ref).Range
        doc.Bookmarks(ref).Delete
        rngBookmark.Text = WorksheetFunction.Text(IssueDate, "yyyy?Nm??d??")
        doc.Bookmarks.Add Name:=ref, Range:=rngBookmark
    Next
    
    '[YTM]
    'Set rngBookmark = doc.Bookmarks("YTM").Range
    'doc.Bookmarks("YTM").Delete
    'rngBookmark.Text = WorksheetFunction.Text(YTM, "#,##0.0")
    'doc.Bookmarks.Add Name:="YTM", Range:=rngBookmark
    
    '[CouponRate]
    Set rngBookmark = doc.Bookmarks("CouponRate").Range
    doc.Bookmarks("CouponRate").Delete
    rngBookmark.Text = WorksheetFunction.Text(CouponRate * 100, "#,##0.0")
    doc.Bookmarks.Add Name:="CouponRate", Range:=rngBookmark
    
    '[CouponRateXX]
    For i = 2 To 3
    ref = "CouponRate" & CStr(i)
        Set rngBookmark = doc.Bookmarks(ref).Range
        doc.Bookmarks(ref).Delete
        rngBookmark.Text = WorksheetFunction.Text(CouponRate * 100, "#,##0.0")
        doc.Bookmarks.Add Name:=ref, Range:=rngBookmark
    Next
    
    '[FaceAmount]
    Set rngBookmark = doc.Bookmarks("FaceAmount").Range
    doc.Bookmarks("FaceAmount").Delete
    rngBookmark.Text = WorksheetFunction.Text(FaceAmount / 10000, "#,##0")
    doc.Bookmarks.Add Name:="FaceAmount", Range:=rngBookmark
    
    '[FaceAmountXX]
    For i = 2 To 3
    ref = "FaceAmount" & CStr(i)
        Set rngBookmark = doc.Bookmarks(ref).Range
        doc.Bookmarks(ref).Delete
        rngBookmark.Text = WorksheetFunction.Text(FaceAmount, "#,##0")
        doc.Bookmarks.Add Name:=ref, Range:=rngBookmark
    Next
    
    '[Denomination]
    Set rngBookmark = doc.Bookmarks("Denomination").Range
    doc.Bookmarks("Denomination").Delete
    rngBookmark.Text = WorksheetFunction.Text(Denomination / 10000, "#,##0")
    doc.Bookmarks.Add Name:="Denomination", Range:=rngBookmark
    
    '[DenominationXX]
    For i = 2 To 5
    ref = "Denomination" & CStr(i)
        Set rngBookmark = doc.Bookmarks(ref).Range
        doc.Bookmarks(ref).Delete
        rngBookmark.Text = WorksheetFunction.Text(Denomination, "#,##0")
        doc.Bookmarks.Add Name:=ref, Range:=rngBookmark
    Next
    
    '[PuttableDate]
    Set rngBookmark = doc.Bookmarks("PuttableDate").Range
    doc.Bookmarks("PuttableDate").Delete
    rngBookmark.Text = WorksheetFunction.Text(PuttableDate, "yyyy?Nm??d??")
    doc.Bookmarks.Add Name:="PuttableDate", Range:=rngBookmark
    
    '[PuttableDateXX]
    For i = 2 To 3
    ref = "PuttableDate" & CStr(i)
        Set rngBookmark = doc.Bookmarks(ref).Range
        doc.Bookmarks(ref).Delete
        rngBookmark.Text = WorksheetFunction.Text(PuttableDate, "yyyy?Nm??d??")
        doc.Bookmarks.Add Name:=ref, Range:=rngBookmark
    Next
    
    '[YTP]
    Set rngBookmark = doc.Bookmarks("YTP").Range
    doc.Bookmarks("YTP").Delete
    rngBookmark.Text = WorksheetFunction.Text(YTP, "#,##0.0")
    doc.Bookmarks.Add Name:="YTP", Range:=rngBookmark
    
    '[old_SeriesNum]
    Set rngBookmark = doc.Bookmarks("old_SeriesNum").Range
    doc.Bookmarks("old_SeriesNum").Delete
    rngBookmark.Text = WorksheetFunction.Text(old_SeriesNum, "#,##0")
    doc.Bookmarks.Add Name:="old_SeriesNum", Range:=rngBookmark


    '[old_FaceAmount]
    Set rngBookmark = doc.Bookmarks("old_FaceAmount").Range
    doc.Bookmarks("old_FaceAmount").Delete
    rngBookmark.Text = WorksheetFunction.Text(old_FaceAmount, "#,##0")
    doc.Bookmarks.Add Name:="old_FaceAmount", Range:=rngBookmark

    '[old_FaceAmountXX]
    For i = 2 To 3
    ref = "old_FaceAmount" & CStr(i)
        Set rngBookmark = doc.Bookmarks(ref).Range
        doc.Bookmarks(ref).Delete
        rngBookmark.Text = WorksheetFunction.Text(old_FaceAmount, "#,##0")
        doc.Bookmarks.Add Name:=ref, Range:=rngBookmark
    Next

    '[NumOfNotes]
    Set rngBookmark = doc.Bookmarks("NumOfNotes").Range
    doc.Bookmarks("NumOfNotes").Delete
    rngBookmark.Text = WorksheetFunction.Text(NumOfNotes, "#,##0")
    doc.Bookmarks.Add Name:="NumOfNotes", Range:=rngBookmark
    
    '[NumOfNotesXX]
    For i = 2 To 2
    ref = "NumOfNotes" & CStr(i)
        Set rngBookmark = doc.Bookmarks(ref).Range
        doc.Bookmarks(ref).Delete
        rngBookmark.Text = WorksheetFunction.Text(NumOfNotes, "#,##0")
        doc.Bookmarks.Add Name:=ref, Range:=rngBookmark
    Next




    
    Set rngBookmark = Nothing


    'Save the doc
    Dim strFileName As String
    strFileName = "合同会社●●●" & SpcNum & "号" & WorksheetFunction.Text(old_SeriesNum, "00") & _
                "-" & WorksheetFunction.Text(SeriesNum, "00") & _
                "回債" & WorksheetFunction.Text(Maturity, "yyyy.mm.dd") & "償還_" & _
                WorksheetFunction.Text(NoteholderNum, "000") & "_" & _
                WorksheetFunction.Text(Now(), "yyyymmdd") & ".docx"
    strPath = ThisWorkbook.path & "\" & "SubscriptionDoc" & "\" & strFileName

    doc.SaveAs strPath, FileFormat:=wdFormatXMLDocument
    wd.Quit SaveChanges:=True
    
    Set wd = Nothing
    Set doc = Nothing

    createSubscriptionDoc = True
    Exit Function
    
ErrorHandler:
    createSubscriptionDoc = False
    
End Function
                                        
'********** Class Inherence **********
Private Sub Class_Initialize()
    
End Sub


