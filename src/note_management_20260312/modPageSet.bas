Attribute VB_Name = "modPageSet"
Option Explicit

Public Sub setHeaders()

    Dim xlBook As Excel.Workbook
    Dim xlSheet As Excel.Worksheet
    Dim i As Integer
    Dim strTitle As String
    
    '<<Title>>
    strTitle = ""
    
    Set xlBook = ThisWorkbook
    
    For i = 1 To xlBook.Worksheets.Count
    
        Set xlSheet = xlBook.Worksheets.Item(i)
        
        With xlSheet.PageSetup
            .LeftFooter = "&8Last Printed: &D/&T" & Chr(10) & "File: &F/&A"
            .CenterFooter = "&8&P/&N"
            .CenterHeader = "&""罫線 スペース""&10&U" & "&A" 'strTitle
            .Zoom = False
        End With

    Next
    
    Set xlSheet = Nothing
    Set xlBook = Nothing

End Sub
