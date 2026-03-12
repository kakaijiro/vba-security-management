Attribute VB_Name = "modSPCmain"
Option Explicit

'********** Path Helper **********
'相対pathを絶対pathに変換する。Excelブックの保存場所を基準とする。
'絶対path（ドライブ文字含む、またはUNC）の場合はそのまま返す。
Public Function GetAbsolutePath(path As String) As String

    Stop
    
    Dim basePath As String
    If Len(Trim$(path)) = 0 Then
        GetAbsolutePath = ""
        Exit Function
    End If
    ' 絶対pathの判定: ":\" を含む（C:\等）または "\\" で始まる（UNC）
    If InStr(path, ":\") > 0 Or Left(path, 2) = "\\" Then
        GetAbsolutePath = path
        Exit Function
    End If
    basePath = ThisWorkbook.path
    If Right(basePath, 1) <> "\" Then basePath = basePath & "\"
    GetAbsolutePath = basePath & path
End Function

Public Sub registerNewLRN()
    
   ' Stop
    
    Dim objSPC As SPCmain
    Set objSPC = New SPCmain
    
    objSPC.saveLRN
                
    Set objSPC = Nothing
    Beep
    
End Sub

Public Sub createAL()

    'Stop
    
    Dim objSPC As SPCmain
    Set objSPC = New SPCmain
    
    objSPC.createAssignment
                
    
    Set objSPC = Nothing
End Sub

Public Sub updateBalance()
    
    'Stop
    
    Dim objSPC As SPCmain
    Set objSPC = New SPCmain
    
    objSPC.OutstandingBalance
        
    Set objSPC = Nothing
End Sub

Public Sub updateCoupons()

    'Stop

    Dim objSPC As SPCmain
    Set objSPC = New SPCmain
    
    objSPC.updateCoupon
    
    Set objSPC = Nothing
End Sub

Public Sub updateNoteholders()

    'Stop

    Dim objSPC As SPCmain
    Set objSPC = New SPCmain
    
    objSPC.updateNoteholders
    
    Set objSPC = Nothing
End Sub

Public Sub updateNoteholdersForBuyBack()

    'Stop

    Dim objSPC As SPCmain
    Set objSPC = New SPCmain
    
    objSPC.updateNoteholdersForBuyBack
    
    Set objSPC = Nothing
End Sub

Public Sub createPASforBuyBack()

    'Stop

    Dim objSPC As SPCmain
    Set objSPC = New SPCmain
    
    objSPC.createPSA
    Beep
    
    Set objSPC = Nothing
End Sub

Public Sub createSubscriptionDoc()

    'Stop

    Dim objSPC As SPCmain
    Set objSPC = New SPCmain
    
    objSPC.createSubscriptionDoc
    Beep
        
    Set objSPC = Nothing
End Sub

Public Sub createCallNotice()

    'Stop

    Dim objSPC As SPCmain
    Set objSPC = New SPCmain
    
    objSPC.createCallNotice
    Beep
    
    Set objSPC = Nothing
End Sub

Public Sub updatePut()

    'Stop

    Dim objSPC As SPCmain
    Set objSPC = New SPCmain
    
    objSPC.updatePut
    
    Set objSPC = Nothing
End Sub




Public Sub FilePath()
'template（新規取得(否roll-over)）の指定
    Dim strName As String
    Dim strPath As String
    Dim xlSheet As Excel.Worksheet
    
    Set xlSheet = ThisWorkbook.Sheets("Default")
    strName = ThisWorkbook.path & "\templates\" & xlSheet.Range("templatePath")
    strPath = Application.GetSaveAsFilename(strName, FileFilter:="Docxファイル(*.docx),*.docx", _
                Title:="参照するTemplate")
    If Len(strPath) > 5 Then _
        xlSheet.Range("templatePath") = strPath
End Sub

Public Sub RollOverEqual()
'template（Roll-over、同額）の指定
    Dim strName As String
    Dim strPath As String
    Dim xlSheet As Excel.Worksheet
    
    Set xlSheet = ThisWorkbook.Sheets("Default")
    strName = ThisWorkbook.path & "\templates\" & xlSheet.Range("templateRollOverEqual")
    strPath = Application.GetSaveAsFilename(strName, FileFilter:="Docxファイル(*.docx),*.docx", _
                Title:="参照するTemplate【roll over同額】")
    If Len(strPath) > 5 Then _
        xlSheet.Range("templateRollOverEqual") = strPath
End Sub

Public Sub RollOverIncreased()
'template（Roll-over、増額）の指定
    Dim strName As String
    Dim strPath As String
    Dim xlSheet As Excel.Worksheet
    
    Set xlSheet = ThisWorkbook.Sheets("Default")
    strName = ThisWorkbook.path & "\templates\" & xlSheet.Range("templateRollOverIncreased")
    strPath = Application.GetSaveAsFilename(strName, FileFilter:="Docxファイル(*.docx),*.docx", _
                Title:="参照するTemplate【roll over増額】")
    If Len(strPath) > 5 Then _
        xlSheet.Range("templateRollOverIncreased") = strPath
End Sub

Public Sub RollOverDecreased()
'template（Roll-over、減額）の指定
    Dim strName As String
    Dim strPath As String
    Dim xlSheet As Excel.Worksheet
    
    Set xlSheet = ThisWorkbook.Sheets("Default")
    strName = ThisWorkbook.path & "\templates\" & xlSheet.Range("templateRollOverDecreased")
    strPath = Application.GetSaveAsFilename(strName, FileFilter:="Docxファイル(*.docx),*.docx", _
                Title:="参照するTemplate【roll over減額】")
    If Len(strPath) > 5 Then _
        xlSheet.Range("templateRollOverDecreased") = strPath
End Sub

Public Sub CouponStatemetnPath()
'template（Coupon Statement）の指定
    Dim strName As String
    Dim strPath As String
    Dim xlSheet As Excel.Worksheet
    
    Set xlSheet = ThisWorkbook.Sheets("Default")
    strName = ThisWorkbook.path & "\templates\" & xlSheet.Range("CouponStatement")
    strPath = Application.GetSaveAsFilename(strName, FileFilter:="Docxファイル(*.docx),*.docx", _
                Title:="参照するTemplate【Coupon Statement】")
    If Len(strPath) > 5 Then _
        xlSheet.Range("CouponStatement") = strPath
End Sub

Public Sub DBPath()
'database pathの変更
'database pathの取消、DBConnectionでdatabase pathがnilの場合、指定するdialog boxが開く

    Dim xlSheet As Excel.Worksheet
    Set xlSheet = ThisWorkbook.Sheets("Default")
    xlSheet.Range("dbPath") = ""
    Set xlSheet = Nothing
    
    Dim objDBConnection As a_DBConnection
    Set objDBConnection = New a_DBConnection
    objDBConnection.DBPath
    
    Set objDBConnection = Nothing
End Sub

