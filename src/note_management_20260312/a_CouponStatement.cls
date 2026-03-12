VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "a_CouponStatement"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public Function CreateCouponStatement(SpcNum As Integer, _
                                        SeriesNum As Integer, _
                                        Coupon As Variant, _
                                        Maturity As Variant, _
                                        FaceAmount As Double, _
                                        CommencementDate As Variant, _
                                        EndDate As Variant, _
                                        ActualPaymentDate As Variant, _
                                        GrossCouponAmount As Double, _
                                        WithholdingTax As Double) As Boolean

    On Error GoTo ErrorHandler
    
    'create word object
    Dim strPath As String
    Dim xlDefault As Excel.Worksheet
    Set xlDefault = ThisWorkbook.Sheets("Default")
    strPath = ThisWorkbook.path & "\templates\" & xlDefault.Range("CouponStatement")
    Set xlDefault = Nothing
    
    Dim wd As Word.Application
    Dim doc As Document
    Set wd = New Word.Application
    wd.Visible = True
    Set doc = wd.Documents.Open(strPath)
    
    
    Dim rngBookmark As Word.Range

    'replace bookmarks in the template
    '[SpcNum]
    Set rngBookmark = doc.Bookmarks("SpcNum").Range
    doc.Bookmarks("SpcNum").Delete
    rngBookmark.Text = WorksheetFunction.Text(SpcNum, "#,##0")
    doc.Bookmarks.Add Name:="SpcNum", Range:=rngBookmark

    '[SpcNum_2]
    Set rngBookmark = doc.Bookmarks("SpcNum_2").Range
    doc.Bookmarks("SpcNum_2").Delete
    rngBookmark.Text = WorksheetFunction.Text(SpcNum, "#,##0")
    doc.Bookmarks.Add Name:="SpcNum_2", Range:=rngBookmark
    
    '[SeriesNum]
    Set rngBookmark = doc.Bookmarks("SeriesNum").Range
    doc.Bookmarks("SeriesNum").Delete
    rngBookmark.Text = WorksheetFunction.Text(SeriesNum, "#,##0")
    doc.Bookmarks.Add Name:="SeriesNum", Range:=rngBookmark

    '[Coupon]
    Set rngBookmark = doc.Bookmarks("Coupon").Range
    doc.Bookmarks("Coupon").Delete
    If IsNumeric(Coupon) Then
        rngBookmark.Text = WorksheetFunction.Text(Coupon, "0.00%")
    Else
        rngBookmark.Text = Trim$(Coupon)
    End If
    doc.Bookmarks.Add Name:="Coupon", Range:=rngBookmark

    '[Maturity]
    Set rngBookmark = doc.Bookmarks("Maturity").Range
    doc.Bookmarks("Maturity").Delete
    rngBookmark.Text = WorksheetFunction.Text(Maturity, "yyyy年m月d日")
    doc.Bookmarks.Add Name:="Maturity", Range:=rngBookmark

    '[FaceAmount]
    Set rngBookmark = doc.Bookmarks("FaceAmount").Range
    doc.Bookmarks("FaceAmount").Delete
    rngBookmark.Text = WorksheetFunction.Text(FaceAmount, "#,##0")
    doc.Bookmarks.Add Name:="FaceAmount", Range:=rngBookmark

    '[CommencementDate]
    Set rngBookmark = doc.Bookmarks("CommencementDate").Range
    doc.Bookmarks("CommencementDate").Delete
    rngBookmark.Text = WorksheetFunction.Text(CommencementDate, "yyyy年m月d日")
    doc.Bookmarks.Add Name:="CommencementDate", Range:=rngBookmark

    '[EndDate]
    Set rngBookmark = doc.Bookmarks("EndDate").Range
    doc.Bookmarks("EndDate").Delete
    rngBookmark.Text = WorksheetFunction.Text(EndDate, "yyyy年m月d日")
    doc.Bookmarks.Add Name:="EndDate", Range:=rngBookmark

    '[ActualPaymentDate]
    Set rngBookmark = doc.Bookmarks("ActualPaymentDate").Range
    doc.Bookmarks("ActualPaymentDate").Delete
    rngBookmark.Text = WorksheetFunction.Text(ActualPaymentDate, "yyyy年m月d日")
    doc.Bookmarks.Add Name:="ActualPaymentDate", Range:=rngBookmark

    '[GrossCouponAmount]
    Set rngBookmark = doc.Bookmarks("GrossCouponAmount").Range
    doc.Bookmarks("GrossCouponAmount").Delete
    rngBookmark.Text = WorksheetFunction.Text(GrossCouponAmount, "#,##0")
    doc.Bookmarks.Add Name:="GrossCouponAmount", Range:=rngBookmark

    '[withholdingTax]
    Set rngBookmark = doc.Bookmarks("withholdingTax").Range
    doc.Bookmarks("withholdingTax").Delete
    rngBookmark.Text = WorksheetFunction.Text(WithholdingTax, "#,##0")
    doc.Bookmarks.Add Name:="withholdingTax", Range:=rngBookmark

    '[NetCouponAmount]
    Set rngBookmark = doc.Bookmarks("NetCouponAmount").Range
    doc.Bookmarks("NetCouponAmount").Delete
    rngBookmark.Text = WorksheetFunction.Text(GrossCouponAmount - WithholdingTax, "#,##0")
    doc.Bookmarks.Add Name:="NetCouponAmount", Range:=rngBookmark

    Set rngBookmark = Nothing


    'Save the doc
    Dim strFileName As String
    strFileName = "●●●" & SpcNum & "号第" & WorksheetFunction.Text(SeriesNum, "00") & _
                "回債" & WorksheetFunction.Text(Maturity, "yyyy.mm.dd") & "償還_" & _
                year(Now()) & month(Now()) & day(Now()) & Hour(Now()) & Minute(Now()) & ".docx"
    strPath = ThisWorkbook.path & "\" & "CouponStatement" & "\" & strFileName

    doc.SaveAs strPath, FileFormat:=wdFormatXMLDocument
    wd.Quit SaveChanges:=True
    
    Set wd = Nothing
    Set doc = Nothing

    CreateCouponStatement = True
    Exit Function
    
ErrorHandler:
    CreateCouponStatement = False
    
End Function
                                        
'********** Class Inherence **********
Private Sub Class_Initialize()
    
End Sub


