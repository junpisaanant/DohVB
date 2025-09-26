VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsPlan"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME As String = "clsPlan"

Private mArray As CgrdArray
Private Const CONST_COL_COUNT_D = 4
Private Const CONST_EQ_SYSTEM_CODE_D = 0 '[n] รหัสระบบ
Private Const CONST_REPAIR_D = 1 ' ซ่อม
Private Const CONST_EQ_SYSTEM_ID_D = 2 '[n]   ID ของ ระบบที่ซ่อม
Private Const CONST_MAJOR_ID_D = 3 '[n] ID ของ MAJOR_ID

Private Sub Class_Initialize()
On Error GoTo ErrHandle

   If Not mArray Is Nothing Then Set mArray = Nothing
   Set mArray = New CgrdArray
   Call mArray.Init(CONST_COL_COUNT_D)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Class_Initialize")
   Err.Raise gErrhandler.LastErrNo, "Class_Initialize", gErrhandler.LastErrMsg
End Sub

Private Sub Class_Terminate()
On Error Resume Next
   If Not mArray Is Nothing Then Set mArray = Nothing
End Sub

Public Sub AddData(ByRef pData() As String)
On Error GoTo ErrHandle

mArray.Add pData


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddData")
   Err.Raise gErrhandler.LastErrNo, "AddData", gErrhandler.LastErrMsg
End Sub

Public Sub RemoveData(ByVal sMajor_ID As String)
On Error GoTo ErrHandle
Dim i As Long
' Remove All Major ID
 
For i = 1 To mArray.ItemCount
   If i <= mArray.ItemCount Then
     If Trim$(mArray.data(i, CONST_MAJOR_ID_D)) = Trim$(sMajor_ID) Then
        mArray.Remove i
        i = 0
     End If
   End If
Next
 


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddData")
   Err.Raise gErrhandler.LastErrNo, "AddData", gErrhandler.LastErrMsg
End Sub

Public Sub ActionData(ByVal sMajor_ID As String, ByRef mCArrayAction As CgrdArray)
On Error GoTo ErrHandle
Dim i As Long
Dim k As Long
Dim pData(CONST_COL_COUNT_D - 1) As String
 
For i = 1 To mArray.ItemCount
   If Trim$(mArray.data(i, CONST_MAJOR_ID_D)) = Trim$(sMajor_ID) Then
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
   Err.Raise gErrhandler.LastErrNo, "AddData", gErrhandler.LastErrMsg
End Sub

Public Sub AddDataArray(ByVal sMajor_ID As String, ByVal mCArrayAction As CgrdArray)
On Error GoTo ErrHandle
Dim i As Long
Dim k As Long
Dim pData(CONST_COL_COUNT_D - 1) As String

Call RemoveData(sMajor_ID)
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
   Err.Raise gErrhandler.LastErrNo, "AddData", gErrhandler.LastErrMsg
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
   Err.Raise gErrhandler.LastErrNo, "ActionAllData", gErrhandler.LastErrMsg
End Sub
