VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "a_PreparingAssignment"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

'Procedureを定義するobject
'objectとしてのpropertyを持たない。
'"ThisWorkbook"に、sheet"Default"、sheet"Setting"、sheet"Noteholders"が存在する前提。
'各sheetのformatはoriginal excel fileを参照。
'"Template"には所定のbookmarkが埋め込まれている前提。

'********** Public Function **********
Public Function assignment(SpcNum As String) As Boolean
    On Error GoTo ErrorHandler
    
    Dim xlSheet As Excel.Worksheet
    
    'fetch path of template
    Dim strPath As String
    Dim strPathRollOverEqual As String
    Dim strPathRollOverIncreased As String
    Dim strPathRollOverDecreased As String
    Set xlSheet = ThisWorkbook.Sheets("Default")
    strPath = ThisWorkbook.path & "\templates\" & xlSheet.Range("templatePath")                        'template path (New Purchase)
    strPathRollOverEqual = ThisWorkbook.path & "\templates\" & xlSheet.Range("templateRollOverEqual")       'template path (Roll over - equal)
    strPathRollOverIncreased = ThisWorkbook.path & "\templates\" & xlSheet.Range("templateRollOverIncreased")      'template path (Roll over - increased)
    strPathRollOverDecreased = ThisWorkbook.path & "\templates\" & xlSheet.Range("templateRollOverDecreased")      'template path (Roll over - decreased)
    
    'fetch create date
    Dim varCreateDate As Variant
    Set xlSheet = ThisWorkbook.Sheets("Setting")
    varCreateDate = xlSheet.Range("TradeDate")          '"割当日"
    
    'fetch nohteholders' info
    Dim rng As Excel.Range
    Set rng = xlSheet.Range("Noteholders").CurrentRegion
    
    'create word object
    Dim wd As Word.Application
    Dim doc As Document
    Dim doc_New As Document
    Dim doc_ROE As Document
    Dim doc_ROI As Document
    Dim doc_ROD As Document
    Set wd = New Word.Application
    wd.Visible = True
    Set doc_New = wd.Documents.Open(strPath)
    Set doc_ROE = wd.Documents.Open(strPathRollOverEqual)
    Set doc_ROI = wd.Documents.Open(strPathRollOverIncreased)
    Set doc_ROD = wd.Documents.Open(strPathRollOverDecreased)
        
    'create output path
    Dim strOutputPath As String
    'strOutputPath = FindHolder(strPath) & "\" & "allotment"                 'output path (same as template path)　※旧処理―現在は次のcodeに変更
    strOutputPath = ThisWorkbook.path & "\" & "allotment" & "\"              'output path (immediately below this ExcelWorkBook) ※"allotment"folderの存在を条件
    Dim rngBookmark As Word.Range
    Dim i As Integer
    Dim strFlag As String
    strFlag = ""
    
    For i = 1 To rng.Rows.Count
    
        'select the doc object
        If rng.Cells(i, 10) = "非適用" Then
            'select New Pruchase
            Set doc = doc_New
            strFlag = "NEW"
            
        ElseIf rng.Cells(i, 13) = 0 Then
            'select Roll Over Equal
            Set doc = doc_ROE
            strFlag = "ROE"
            
        ElseIf rng.Cells(i, 13) > 0 Then
            'select Roll Over Increased
            Set doc = doc_ROI
            strFlag = "ROI"
            
        ElseIf rng.Cells(i, 13) < 0 Then
            'select Roll Over Decreased
            Set doc = doc_ROD
            strFlag = "ROD"
        Else
            'something unexpected happens
            Set doc = Nothing
            strFlag = ""
            Err.Raise 425, "Undefined Transaction @ Preparing Assignment"
        End If
        
    
        'replace bookmarks in the template
        '[Address]
        Set rngBookmark = doc.Bookmarks("Address").Range
        doc.Bookmarks("Address").Delete
        rngBookmark.Text = rng.Cells(i, 3)
        doc.Bookmarks.Add Name:="Address", Range:=rngBookmark
        
        '[Date]
        Set rngBookmark = doc.Bookmarks("Date").Range
        doc.Bookmarks("Date").Delete
        rngBookmark.Text = WorksheetFunction.Text(varCreateDate, "yyyy年m月d日")
        doc.Bookmarks.Add Name:="Date", Range:=rngBookmark
        
        '[FaceAmount]
        Set rngBookmark = doc.Bookmarks("FaceAmount").Range
        doc.Bookmarks("FaceAmount").Delete
        rngBookmark.Text = WorksheetFunction.Text(rng.Cells(i, 5), "#,##0")
        doc.Bookmarks.Add Name:="FaceAmount", Range:=rngBookmark
        
        '[Name]
        Set rngBookmark = doc.Bookmarks("Name").Range
        doc.Bookmarks("Name").Delete
        rngBookmark.Text = rng.Cells(i, 2)
        doc.Bookmarks.Add Name:="Name", Range:=rngBookmark
        
        '[NetProceeds]
        Set rngBookmark = doc.Bookmarks("NetProceeds").Range
        doc.Bookmarks("NetProceeds").Delete
        rngBookmark.Text = WorksheetFunction.Text(rng.Cells(i, 7), "#,##0")
        doc.Bookmarks.Add Name:="NetProceeds", Range:=rngBookmark
        
        '[NumOfNotes]
        Set rngBookmark = doc.Bookmarks("NumOfNotes").Range
        doc.Bookmarks("NumOfNotes").Delete
        rngBookmark.Text = WorksheetFunction.Text(rng.Cells(i, 6), "#,##0")
        doc.Bookmarks.Add Name:="NumOfNotes", Range:=rngBookmark
        
        '[PaymentDate]
        Set rngBookmark = doc.Bookmarks("PaymentDate").Range
        doc.Bookmarks("PaymentDate").Delete
        rngBookmark.Text = WorksheetFunction.Text(rng.Cells(i, 8), "yyyy年m月d日")
        doc.Bookmarks.Add Name:="PaymentDate", Range:=rngBookmark
        
        '[Reference]
        Set rngBookmark = doc.Bookmarks("Reference").Range
        doc.Bookmarks("Reference").Delete
        rngBookmark.Text = "spc" & SpcNum & "/" & WorksheetFunction.Text(rng.Cells(i, 4), "00") & _
                            "/" & WorksheetFunction.Text(rng.Cells(i, 1), "000")
        doc.Bookmarks.Add Name:="Reference", Range:=rngBookmark
        
        '[SeriesNum_1]
        Set rngBookmark = doc.Bookmarks("SeriesNum_1").Range
        doc.Bookmarks("SeriesNum_1").Delete
        rngBookmark.Text = rng.Cells(i, 4)
        doc.Bookmarks.Add Name:="SeriesNum_1", Range:=rngBookmark
        
        '[SeriesNum_2]
        Set rngBookmark = doc.Bookmarks("SeriesNum_2").Range
        doc.Bookmarks("SeriesNum_2").Delete
        rngBookmark.Text = rng.Cells(i, 4)
        doc.Bookmarks.Add Name:="SeriesNum_2", Range:=rngBookmark
        
        '*****Roll Over Inherence*****
        If strFlag = "ROE" Or strFlag = "ROI" Or strFlag = "ROD" Then
        
            '[RedeemedSeriesNum]
            Set rngBookmark = doc.Bookmarks("RedeemedSeriesNum").Range
            doc.Bookmarks("RedeemedSeriesNum").Delete
            rngBookmark.Text = rng.Cells(i, 11)
            doc.Bookmarks.Add Name:="RedeemedSeriesNum", Range:=rngBookmark
            
            '[RedeemedFaceAmount]
            Set rngBookmark = doc.Bookmarks("RedeemedFaceAmount").Range
            doc.Bookmarks("RedeemedFaceAmount").Delete
            rngBookmark.Text = WorksheetFunction.Text(rng.Cells(i, 12), "#,##0")
            doc.Bookmarks.Add Name:="RedeemedFaceAmount", Range:=rngBookmark
                    
            '[NetProceeds_2]
            Set rngBookmark = doc.Bookmarks("NetProceeds_2").Range
            doc.Bookmarks("NetProceeds_2").Delete
            rngBookmark.Text = WorksheetFunction.Text(rng.Cells(i, 7), "#,##0")
            doc.Bookmarks.Add Name:="NetProceeds_2", Range:=rngBookmark
        
        End If
        
        If strFlag = "ROI" Or strFlag = "ROD" Then
        
            '[NetAmount]
            Set rngBookmark = doc.Bookmarks("NetAmount").Range
            doc.Bookmarks("NetAmount").Delete
            rngBookmark.Text = WorksheetFunction.Text(Abs(rng.Cells(i, 13)), "#,##0")
            doc.Bookmarks.Add Name:="NetAmount", Range:=rngBookmark
            
        End If
        
        If strFlag = "ROI" Then
        
        '[PaymentDate_2]
        Set rngBookmark = doc.Bookmarks("PaymentDate_2").Range
        doc.Bookmarks("PaymentDate_2").Delete
        rngBookmark.Text = WorksheetFunction.Text(rng.Cells(i, 8), "yyyy年m月d日")
        doc.Bookmarks.Add Name:="PaymentDate_2", Range:=rngBookmark
        
        End If
                
        'save as PDF
        Dim strFileName As String
        
        strFileName = "s" & WorksheetFunction.Text(rng.Cells(i, 4), "00") & _
                        "_" & WorksheetFunction.Text(rng.Cells(i, 1), "000") & _
                        "_" & year(Now()) & month(Now()) & day(Now()) & Hour(Now()) & Minute(Now()) & _
                        ".pdf"
        doc.ExportAsFixedFormat OutputFileName:=strOutputPath & strFileName, _
                        ExportFormat:=wdExportFormatPDF, OpenAfterExport:=False, _
                        OptimizeFor:=wdExportOptimizeForPrint
        
    Next
    
    Set rngBookmark = Nothing
    
    wd.Quit SaveChanges:=False
    Set wd = Nothing
    Set doc = Nothing
    Set doc_New = Nothing
    Set doc_ROE = Nothing
    Set doc_ROI = Nothing
    Set doc_ROD = Nothing
        
    Set rng = Nothing
    Set xlSheet = Nothing
    
    assignment = True
    Exit Function
    
ErrorHandler:
    assignment = False
    Exit Function
    
End Function

'********** Private Function **********
Private Function FindHolder(value As String) As String

    Dim i As Integer
    
    i = Len(value)
    Do Until VBA.Mid(value, i, 1) = "\"
        i = i - 1
    Loop
    
    FindHolder = VBA.Mid(value, 1, i)

End Function

'********** Class Inherence **********
Private Sub Class_Initialize()
    
End Sub


