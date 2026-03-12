VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "a_CallNotice"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public Function createCallNotice(SpcNum As Integer, _
                                        old_SeriesNum As Integer, _
                                        NoteholderNum As Integer, _
                                        Name As String, _
                                        Address As String, _
                                        FaceAmount As Double, _
                                        AccruedInterest As Double, _
                                        AccruedInterestAfterTax As Double, _
                                        Maturity As Variant, _
                                        NumOfNotes As Integer) As Boolean

    On Error GoTo ErrorHandler
    
    'create word object
    Dim strPath As String
    Dim xlDefault As Excel.Worksheet
    Set xlDefault = ThisWorkbook.Sheets("Default")
    strPath = ThisWorkbook.path & "\templates\" & xlDefault.Range("CallNotice")
    Set xlDefault = Nothing
    
    Dim wd As Word.Application
    Dim doc As Document
    Set wd = New Word.Application
    wd.Visible = True
    Set doc = wd.Documents.Open(strPath)
    
    
    Dim rngBookmark As Word.Range

    'replace bookmarks in the template
    '[SeriesNum]
    Set rngBookmark = doc.Bookmarks("SeriesNum").Range
    doc.Bookmarks("SeriesNum").Delete
    rngBookmark.Text = WorksheetFunction.Text(old_SeriesNum, "#,##0")
    doc.Bookmarks.Add Name:="SeriesNum", Range:=rngBookmark

    '[SeriesNum_2]
    Set rngBookmark = doc.Bookmarks("SeriesNum_2").Range
    doc.Bookmarks("SeriesNum_2").Delete
    rngBookmark.Text = WorksheetFunction.Text(old_SeriesNum, "#,##0")
    doc.Bookmarks.Add Name:="SeriesNum_2", Range:=rngBookmark

    '[SeriesNum_3]
    Set rngBookmark = doc.Bookmarks("SeriesNum_3").Range
    doc.Bookmarks("SeriesNum_3").Delete
    rngBookmark.Text = WorksheetFunction.Text(old_SeriesNum, "00")
    doc.Bookmarks.Add Name:="SeriesNum_3", Range:=rngBookmark

    '[SPCNum]
    Set rngBookmark = doc.Bookmarks("SPCNum").Range
    doc.Bookmarks("SPCNum").Delete
    rngBookmark.Text = WorksheetFunction.Text(SpcNum, "#,##0")
    doc.Bookmarks.Add Name:="SPCNum", Range:=rngBookmark

    '[SPCNum_2]
    Set rngBookmark = doc.Bookmarks("SPCNum_2").Range
    doc.Bookmarks("SPCNum_2").Delete
    rngBookmark.Text = WorksheetFunction.Text(SpcNum, "#,##0")
    doc.Bookmarks.Add Name:="SPCNum_2", Range:=rngBookmark

    '[SPCNum_3]
    Set rngBookmark = doc.Bookmarks("SPCNum_3").Range
    doc.Bookmarks("SPCNum_3").Delete
    rngBookmark.Text = WorksheetFunction.Text(SpcNum, "#,##0")
    doc.Bookmarks.Add Name:="SPCNum_3", Range:=rngBookmark

    '[SPCNum_4]
    Set rngBookmark = doc.Bookmarks("SPCNum_4").Range
    doc.Bookmarks("SPCNum_4").Delete
    rngBookmark.Text = WorksheetFunction.Text(SpcNum, "#,##0")
    doc.Bookmarks.Add Name:="SPCNum_4", Range:=rngBookmark

    '[FaceAmount]
    Set rngBookmark = doc.Bookmarks("FaceAmount").Range
    doc.Bookmarks("FaceAmount").Delete
    rngBookmark.Text = WorksheetFunction.Text(FaceAmount, "#,##0")
    doc.Bookmarks.Add Name:="FaceAmount", Range:=rngBookmark

    '[FaceAmount_2]
    Set rngBookmark = doc.Bookmarks("FaceAmount_2").Range
    doc.Bookmarks("FaceAmount_2").Delete
    rngBookmark.Text = WorksheetFunction.Text(FaceAmount, "#,##0")
    doc.Bookmarks.Add Name:="FaceAmount_2", Range:=rngBookmark

    '[AccruedInterest]
    Set rngBookmark = doc.Bookmarks("AccruedInterest").Range
    doc.Bookmarks("AccruedInterest").Delete
    rngBookmark.Text = WorksheetFunction.Text(AccruedInterest, "#,##0")
    doc.Bookmarks.Add Name:="AccruedInterest", Range:=rngBookmark

    '[AccruedInterestAfterTax]
    Set rngBookmark = doc.Bookmarks("AccruedInterestAfterTax").Range
    doc.Bookmarks("AccruedInterestAfterTax").Delete
    rngBookmark.Text = WorksheetFunction.Text(AccruedInterestAfterTax, "#,##0")
    doc.Bookmarks.Add Name:="AccruedInterestAfterTax", Range:=rngBookmark

    '[NetProceeds]
    Set rngBookmark = doc.Bookmarks("NetProceeds").Range
    doc.Bookmarks("NetProceeds").Delete
    rngBookmark.Text = WorksheetFunction.Text(FaceAmount + AccruedInterestAfterTax, "#,##0")
    doc.Bookmarks.Add Name:="NetProceeds", Range:=rngBookmark

    '[NumOfNotes]
    Set rngBookmark = doc.Bookmarks("NumOfNotes").Range
    doc.Bookmarks("NumOfNotes").Delete
    rngBookmark.Text = WorksheetFunction.Text(NumOfNotes, "#,##0")
    doc.Bookmarks.Add Name:="NumOfNotes", Range:=rngBookmark

    '[Name]
    Set rngBookmark = doc.Bookmarks("Name").Range
    doc.Bookmarks("Name").Delete
    rngBookmark.Text = Trim$(Name)
    doc.Bookmarks.Add Name:="Name", Range:=rngBookmark

    '[Address]
    Set rngBookmark = doc.Bookmarks("Address").Range
    doc.Bookmarks("Address").Delete
    rngBookmark.Text = Trim$(Address)
    doc.Bookmarks.Add Name:="Address", Range:=rngBookmark
    
    '[NoteholderNum]
    Set rngBookmark = doc.Bookmarks("NoteholderNum").Range
    doc.Bookmarks("NoteholderNum").Delete
    rngBookmark.Text = WorksheetFunction.Text(NoteholderNum, "000")
    doc.Bookmarks.Add Name:="NoteholderNum", Range:=rngBookmark
    
    
    
    
    
    
    
    
    Set rngBookmark = Nothing


    'Save the doc
    Dim strFileName As String
    strFileName = "社債繰上償還通知書_合同会社●●●" & SpcNum & "号第" & WorksheetFunction.Text(old_SeriesNum, "00") & _
                "回債" & WorksheetFunction.Text(Maturity, "yyyy.mm.dd") & "償還_" & _
                WorksheetFunction.Text(NoteholderNum, "000") & "_" & _
                WorksheetFunction.Text(Now(), "yyyymmdd") & ".docx"
    strPath = ThisWorkbook.path & "\" & "PSA" & "\" & strFileName

    doc.SaveAs strPath, FileFormat:=wdFormatXMLDocument
    wd.Quit SaveChanges:=True
    
    Set wd = Nothing
    Set doc = Nothing

    createCallNotice = True
    Exit Function
    
ErrorHandler:
    createCallNotice = False
    
End Function
                                        
'********** Class Inherence **********
Private Sub Class_Initialize()
    
End Sub


