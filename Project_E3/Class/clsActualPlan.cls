VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsActualPlan"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME As String = "clsActualPlan"

Private mArray As CgrdArray
Private Const CONST_COL_COUNT_D = 6
Private Const CONST_EQ_SYSTEM_CODE_D = 0  'ระบบ
Private Const CONST_PLAN_NAME_D = 1 'แผน
Private Const CONST_ACTUAL_NAME_D = 2 'ผล
Private Const CONST_PLAN_ACTUAL_D = 3 'แผน/ผล
Private Const CONST_DOH_NO_D = 4
Private Const CONST_MAJOR_ID_D = 5

Private Sub Class_Initialize()
On Error GoTo ErrHandle

   If Not mArray Is Nothing Then Set mArray = Nothing
   Set mArray = New CgrdArray
   Call mArray.init(CONST_COL_COUNT_D)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Class_Initialize")
   err.Raise gErrhandler.LastErrNo, "Class_Initialize", gErrhandler.LastErrMsg
End Sub

Private Sub Class_Terminate()
On Error Resume Next
   If Not mArray Is Nothing Then Set mArray = Nothing
End Sub

Public Sub AddData(ByRef pData() As String)
On Error GoTo ErrHandle
Dim lngResult As Long
Dim i As Long

'lngResult = mArray.FindItem(CONST_MAJOR_ID_D, pData(CONST_MAJOR_ID_D))
'
'If lngResult <> 0 Then
'   If Trim$(pData(CONST_PLAN_ACTUAL_D)) = gConstFLAG_ACTUAL Then
'      mArray.data(lngResult, CONST_ACTUAL_NAME_D) = pData(CONST_ACTUAL_NAME_D)
'   ElseIf Trim$(pData(CONST_PLAN_ACTUAL_D)) = gConstFLAG_PLAN Then
'      mArray.data(lngResult, CONST_PLAN_NAME_D) = pData(CONST_PLAN_NAME_D)
'   End If
'Else
'   mArray.Add pData
'End If
If mArray.ItemCount = 0 Then
   mArray.Add pData
Else
   For i = 1 To mArray.ItemCount
      
      If Trim$(pData(CONST_DOH_NO_D)) = Trim$(mArray.data(i, CONST_DOH_NO_D)) And _
       Trim$(pData(CONST_EQ_SYSTEM_CODE_D)) = Trim$(mArray.data(i, CONST_EQ_SYSTEM_CODE_D)) Then
       
         If Trim$(pData(CONST_PLAN_ACTUAL_D)) = gConstFLAG_ACTUAL Then
            mArray.data(i, CONST_ACTUAL_NAME_D) = pData(CONST_ACTUAL_NAME_D)
         ElseIf Trim$(pData(CONST_PLAN_ACTUAL_D)) = gConstFLAG_PLAN Then
            mArray.data(i, CONST_PLAN_NAME_D) = pData(CONST_PLAN_NAME_D)
         End If
         Exit For
      End If
      
      If i = mArray.ItemCount Then
         mArray.Add pData
      End If
      
   Next
End If


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddData")
   err.Raise gErrhandler.LastErrNo, "AddData", gErrhandler.LastErrMsg
End Sub

Public Sub RemoveData(ByVal sDoh_No As String)
On Error GoTo ErrHandle
Dim i As Long
' Remove All Major ID
 
For i = 1 To mArray.ItemCount
   If i <= mArray.ItemCount Then
     If Trim$(mArray.data(i, CONST_DOH_NO_D)) = Trim$(sDoh_No) Then
        mArray.Remove i
        i = 0
     End If
   End If
Next
 


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddData")
   err.Raise gErrhandler.LastErrNo, "AddData", gErrhandler.LastErrMsg
End Sub

Public Sub ActionData(ByVal sDoh_No As String, ByRef mCArrayAction As CgrdArray)
On Error GoTo ErrHandle
Dim i As Long
Dim k As Long
Dim pData(CONST_COL_COUNT_D - 1) As String
 
For i = 1 To mArray.ItemCount
   If Trim$(mArray.data(i, CONST_DOH_NO_D)) = Trim$(sDoh_No) Then
      For k = 0 To mArray.ColumnCount - 1
         pData(k) = Trim$(mArray.data(i, k))
      Next
      mCArrayAction.Add pData
   End If
Next

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddData")
   err.Raise gErrhandler.LastErrNo, "AddData", gErrhandler.LastErrMsg
End Sub

Public Sub AddDataArray(ByVal sDoh_No As String, ByVal mCArrayAction As CgrdArray)
On Error GoTo ErrHandle
Dim i As Long
Dim k As Long
Dim pData(CONST_COL_COUNT_D - 1) As String

Call RemoveData(sDoh_No)
For i = 1 To mCArrayAction.ItemCount
   For k = 0 To mCArrayAction.ColumnCount - 1
      pData(k) = Trim$(mCArrayAction.data(i, k))
   Next
   mArray.Add pData
Next

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddData")
   err.Raise gErrhandler.LastErrNo, "AddData", gErrhandler.LastErrMsg
End Sub

Public Sub ActionAllData(ByRef mCArrayAction As CgrdArray)
On Error GoTo ErrHandle
Dim i As Long
Dim k As Long
Dim pData(CONST_COL_COUNT_D - 1) As String
 
For i = 1 To mArray.ItemCount
   For k = 0 To mArray.ColumnCount - 1
      pData(k) = Trim$(mArray.data(i, k))
   Next
   mCArrayAction.Add pData
Next

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ActionAllData")
   err.Raise gErrhandler.LastErrNo, "ActionAllData", gErrhandler.LastErrMsg
End Sub
