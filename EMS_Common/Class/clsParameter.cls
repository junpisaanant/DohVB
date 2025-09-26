VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsParameter"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME As String = "clsParameter"
Private Type Parameter
   Name As String
   Values As String
   IsWhereParam As Boolean
   
End Type
Private mParameter() As Parameter
Private mCount As Long
Public Property Get RecordCount() As Long
   RecordCount = mCount
End Property
Public Sub AddParameter(pValues As String, Optional pName As String, Optional pIsWhereParam As Boolean = False)
On Error GoTo ErrHandle
   Dim i As Long
   Dim found As Boolean
   found = False
   For i = 1 To mCount
      If Trim$(pName) = mParameter(i).Name Then
         found = True
         mParameter(i).Values = pValues
         mParameter(i).IsWhereParam = pIsWhereParam
         Exit For
      End If
   Next
   If Not found Then
      mCount = mCount + 1
      ReDim Preserve mParameter(mCount) As Parameter
      mParameter(mCount).Name = pName
      mParameter(mCount).Values = pValues
      mParameter(mCount).IsWhereParam = pIsWhereParam
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddParameter")
   Err.Raise gErrhandler.LastErrNo, "AddParameter", gErrhandler.LastErrMsg
End Sub
Public Sub ClearParameter()
On Error GoTo ErrHandle
   mCount = 0
   ReDim mParameter(mCount) As Parameter
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearParameter")
   Err.Raise gErrhandler.LastErrNo, "ClearParameter", gErrhandler.LastErrMsg
End Sub

Public Function FindIndexByName(pName As String) As Long
On Error GoTo ErrHandle
   Dim i As Long
   For i = 0 To UBound(mParameter())
      If mParameter(i).Name = pName Then
         FindIndexByName = i
         GoTo BEFORE_EXIT
      End If
   Next
   FindIndexByName = -1
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FindIndexByName")
   Err.Raise gErrhandler.LastErrNo, "FindIndexByName", gErrhandler.LastErrMsg
End Function

Public Sub RemoveParameter(pIndex As Long)
On Error GoTo ErrHandle
   Dim i As Long
   Dim j As Long
   j = pIndex
   If pIndex < 0 Then
      GoTo BEFORE_EXIT
   End If
   For i = pIndex + 1 To mCount
      If i <= mCount Then
         mParameter(j) = mParameter(i)
      End If
      j = j + 1
   Next
   mCount = mCount - 1
   If mCount >= 0 Then
      ReDim Preserve mParameter(mCount) As Parameter
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "RemoveParameter")
   Err.Raise gErrhandler.LastErrNo, "RemoveParameter", gErrhandler.LastErrMsg
End Sub

Public Function GetName(pIndex As Long) As String
On Error GoTo ErrHandle
   Dim pResult As String
   pResult = ""
   If pIndex > mCount Then
      GoTo BEFORE_EXIT
   End If
   pResult = Trim$(mParameter(pIndex).Name)
BEFORE_EXIT:
   GetName = pResult
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetName")
   Err.Raise gErrhandler.LastErrNo, "GetName", gErrhandler.LastErrMsg
End Function

Public Function GetValues(pIndex As Long) As String
On Error GoTo ErrHandle
   Dim pResult As String
   pResult = ""
   If pIndex > mCount Then
      GoTo BEFORE_EXIT
   End If
   pResult = Trim$(mParameter(pIndex).Values)
BEFORE_EXIT:
   GetValues = pResult
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetValues")
   Err.Raise gErrhandler.LastErrNo, "GetValues", gErrhandler.LastErrMsg
End Function

Public Function GetValuesByName(pName As String) As String
On Error GoTo ErrHandle
   Dim pResult As String
   Dim i As Long
   pResult = ""
   For i = 1 To mCount
      If Trim$(mParameter(i).Name) = Trim$(pName) Then
         pResult = Trim$(mParameter(i).Values)
         Exit For
      End If
   Next
BEFORE_EXIT:
   GetValuesByName = pResult
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetValuesByName")
   Err.Raise gErrhandler.LastErrNo, "GetValuesByName", gErrhandler.LastErrMsg
End Function

Public Function GetIsWhere(pIndex As Long) As Boolean
On Error GoTo ErrHandle
   Dim pResult As String
   pResult = ""
   If pIndex > mCount Then
      GoTo BEFORE_EXIT
   End If
   pResult = mParameter(pIndex).IsWhereParam
BEFORE_EXIT:
   GetIsWhere = pResult
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetIsWhere")
   Err.Raise gErrhandler.LastErrNo, "GetIsWhere", gErrhandler.LastErrMsg
End Function

Private Sub Class_Initialize()
   ClearParameter
End Sub
