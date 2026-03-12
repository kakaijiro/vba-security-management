VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "a_PSA"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public Function createPSA(SpcNum As Integer, _
                                        old_SeriesNum As Integer, _
                                        NoteholderNum As Integer, _
                                        Name As String, _
                                        Address As String, _
                                        FaceAmount As Double, _
                                        AccruedInterest As Double, _
                                        AccruedInterestAfterTax As Double, _
                                        Maturity As Variant, _
                                        new_SeriesNum As Integer) As Boolean

    On Error GoTo ErrorHandler
    
    'create word object
    Dim strPath As String
    Dim xlDefault As Excel.Worksheet
    Set xlDefault = ThisWorkbook.Sheets("Default")
    strPath = ThisWorkbook.path & "\templates\" & xlDefault.Range("PSA")
    Set xlDefault = Nothing
    
    Dim wd As Word.Application
    Dim doc As Document
    Set wd = New Word.Application
    wd.Visible = True
    Set doc = wd.Documents.Open(strPath)
    
    
    Dim rngBookmark As Word.Range

    'replace bookmarks in the template
    '[old_SeriesNum]
    Set rngBookmark = doc.Bookmarks("old_SeriesNum").Range
    doc.Bookmarks("old_SeriesNum").Delete
    rngBookmark.Text = WorksheetFunction.Text(old_SeriesNum, "#,##0")
    doc.Bookmarks.Add Name:="old_SeriesNum", Range:=rngBookmark

    '[FaceAmount]
    Set rngBookmark = doc.Bookmarks("FaceAmount").Range
    doc.Bookmarks("FaceAmount").Delete
    rngBookmark.Text = WorksheetFunction.Text(FaceAmount, "#,##0")
    doc.Bookmarks.Add Name:="FaceAmount", Range:=rngBookmark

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
    
    Set rngBookmark = Nothing


    'Save the doc
    Dim strFileName As String
    strFileName = "???????÷?n?_?????yJM" & SpcNum & "?z?ys" & WorksheetFunction.Text(old_SeriesNum, "00") & _
                "_s" & WorksheetFunction.Text(new_SeriesNum, "00") & _
                "?z?y" & WorksheetFunction.Text(Maturity, "yyyy.mm.dd") & "?z_" & _
                WorksheetFunction.Text(NoteholderNum, "000") & "_" & _
                WorksheetFunction.Text(Now(), "yyyymmdd") & ".docx"
    strPath = ThisWorkbook.path & "\" & "PSA" & "\" & strFileName

    doc.SaveAs strPath, FileFormat:=wdFormatXMLDocument
    wd.Quit SaveChanges:=True
    
    Set wd = Nothing
    Set doc = Nothing

    createPSA = True
    Exit Function
    
ErrorHandler:
    createPSA = False
    
End Function
                                        
'********** Class Inherence **********
Private Sub Class_Initialize()
    
End Sub

