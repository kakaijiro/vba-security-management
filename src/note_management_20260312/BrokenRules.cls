VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "BrokenRules"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

'各オブジェクト固有BusinessRule充足を管理。
'Syntaxはオブジェクトを参照。

Event BrokenRule()
Event NoBrokenRules()

Private colBroken As Collection


Private Sub Class_Initialize()
    Set colBroken = New Collection
End Sub


Public Sub RuleBroken(Rule As String, IsBroken As Boolean)
'BusinessRuleの追加又は削除を行う。
'BusinessRuleはStringで特定し、追加削除はBoolean変数で判断。

    Dim i As Integer
    Dim objRule As BrokenItem

    On Error GoTo HandleError
    If IsBroken Then
    
        Set objRule = New BrokenItem
        objRule.Rule = Rule
        colBroken.Add Item:=objRule
        Set objRule = Nothing
        
        RaiseEvent BrokenRule
    Else
        For i = 1 To colBroken.Count
            If colBroken.Item(i).Rule = Trim$(Rule) Then
                colBroken.Remove i
                Exit For
            End If
        Next
        
        If colBroken.Count = 0 Then
            RaiseEvent NoBrokenRules
        End If
    End If
    
    Exit Sub
    
HandleError:

End Sub


Public Function Item(Index As Long) As String
    Item = colBroken.Item(Index).Rule
End Function


Public Property Get Count() As Integer
'未達成BusinessRuleの個数を返す。
    Count = colBroken.Count
End Property


Private Sub Class_Terminate()
    Set colBroken = Nothing
End Sub
