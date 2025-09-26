VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsE1Service_DAO"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Private Const MODULE_NAME As String = "clsE1Service"

Private serviceName As String

Public Function GetEquipMake(e1_data As clsE1Service_DTO) As Boolean
On Error GoTo ErrHandle

   GetEquipMake = False
   
   If e1_data Is Nothing Then GoTo BEFORE_EXIT
   
   Dim i As Integer
   Dim j As Integer
   
   Dim retMsg As String
   Dim sIn As Long
   Dim sOut As Long
   Dim retCode As Long
   
   serviceName = "E1_GetEquipMake"
   
   sIn = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, sIn) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "EQ_MAKE_CODE", e1_data.GET_EQ_MAKE_CODE) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, serviceName, sIn, sOut) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, sOut, retCode, retMsg, True) Then GoTo BEFORE_EXIT
   
   e1_data.SET_EQ_MAKE_NAME = SASDGetValue(gSaSc, sOut, "EQ_MAKE_NAME")
   e1_data.SET_EQ_MAKE_NAME_EN = SASDGetValue(gSaSc, sOut, "EQ_MAKE_NAME_EN")
   e1_data.SET_EQ_MAKE_REMARK = SASDGetValue(gSaSc, sOut, "REMARK")
   e1_data.SET_EQ_MAKE_STATUS = SASDGetValue(gSaSc, sOut, "STATUS")
   
   GetEquipMake = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Call gErrhandler.LogError(MODULE_NAME, "E1_GetEquipMake")
   Err.Raise gErrhandler.LastErrNo, "E1_GetEquipMake", gErrhandler.LastErrMsg
End Function

Public Function GetEquipModel(e1_data As clsE1Service_DTO) As Boolean
On Error GoTo ErrHandle

   GetEquipModel = False

   If e1_data Is Nothing Then GoTo BEFORE_EXIT
   
   Dim i As Integer
   Dim j As Integer
   
   Dim retMsg As String
   Dim sIn As Long
   Dim sOut As Long
   Dim retCode As Long
   
   serviceName = "E1_GetEquipModel"
   
   sIn = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, sIn) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "EQ_MAKE_CODE", e1_data.GET_EQ_MAKE_CODE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "EQ_MODEL_CODE", e1_data.GET_EQ_MODEL_CODE) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, serviceName, sIn, sOut) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, sOut, retCode, retMsg, True) Then GoTo BEFORE_EXIT
   
   e1_data.SET_EQ_MODEL_NAME = SASDGetValue(gSaSc, sOut, "EQ_MODEL_NAME")
   e1_data.SET_EQ_MODEL_REMARK = SASDGetValue(gSaSc, sOut, "REMARK")
   e1_data.SET_EQ_MODEL_STATUS = SASDGetValue(gSaSc, sOut, "STATUS")

   GetEquipModel = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Call gErrhandler.LogError(MODULE_NAME, "E1_GetEquipModel")
   Err.Raise gErrhandler.LastErrNo, "E1_GetEquipModel", gErrhandler.LastErrMsg
End Function
