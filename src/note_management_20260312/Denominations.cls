VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Denominations"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

'DenominationのCollection。
'Collectionを介して各Denominationにアクセスする。
'MethodのAscentにより、Collection内objectは年次順配列を維持する。

Event AddItem(IsChildValid As Boolean)

Private col As Collection

Private Sub Class_Initialize()
    Set col = New Collection
End Sub

Public Function Item(ByVal Index As Variant) As Denomination
    'Ascent
    'Ascent
    Set Item = col(Index)
End Function

Public Function Count() As Long
    Count = col.Count
End Function

Public Function Add() As Denomination
    Dim obj As Denomination
  
    Set obj = New Denomination
    col.Add Item:=obj
    Set Add = obj
      
End Function

Public Sub Sorting()
    Ascent
End Sub

'Ascent並び換え
Private Sub Ascent()
    Dim objMin As Denomination
    Dim i As Integer
    Dim j As Integer
    Dim s As Integer
    
    For i = col.Count To 1 Step -1
        Set objMin = col.Item(i)
        s = i
        For j = i - 1 To 1 Step -1
            If col.Item(j).EffectiveDate < objMin.EffectiveDate Then
                Set objMin = col.Item(j)
                s = j
            End If
        Next
        col.Remove s
        col.Add Item:=objMin
        Set objMin = Nothing
    Next
    
End Sub


Public Sub Authenticate()
    RaiseEvent AddItem(IsChildValid)
End Sub

Public Property Get IsChildValid() As Boolean
    Dim i As Integer
    Dim blnFlag As Boolean
    
    blnFlag = True
    For i = 1 To col.Count
        If Not col.Item(i).IsValid Then
            blnFlag = False
        End If
    Next
    IsChildValid = blnFlag
End Property

'Private Sub Class_Terminate()
'    Set colReceivables = Nothing
'End Sub
