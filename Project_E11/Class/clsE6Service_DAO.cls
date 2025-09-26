VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsE6Service_DAO"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Private Const MODULE_NAME As String = "clsE6Service"

Private serviceName As String

Public Function GetVat(e6_data As clsE6Service_DTO) As Boolean
On Error GoTo ErrHandle
    
   GetVat = False
   
   If e6_data Is Nothing Then GoTo BEFORE_EXIT
   
   Dim i As Integer
   Dim j As Integer
   
   Dim retMsg As String
   Dim sIn As Long
   Dim sOut As Long
   Dim retCode As Long
   
   serviceName = "E6_GetVat"
   
   sIn = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, sIn) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "VAT_DATE", e6_data.GET_VAT_DATE) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, serviceName, sIn, sOut) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, sOut, retCode, retMsg, True) Then GoTo BEFORE_EXIT

   e6_data.SET_VAT_EFF_DATE = SASDGetValue(gSaSc, sOut, "VAT_EFF_DATE")
   e6_data.SET_VAT_RATE = SASDGetValue(gSaSc, sOut, "VAT_RATE")
   e6_data.SET_VAT_REMARK = SASDGetValue(gSaSc, sOut, "REMARK")
   e6_data.SET_VAT_CREATE_USER = SASDGetValue(gSaSc, sOut, "CREATE_USER")
   e6_data.SET_VAT_CREATE_DATETIME = SASDGetValue(gSaSc, sOut, "CREATE_DATETIME")
   e6_data.SET_VAT_UPDATE_USER = SASDGetValue(gSaSc, sOut, "UPDATE_USER")
   e6_data.SET_VAT_UPDATE_DATETIME = SASDGetValue(gSaSc, sOut, "UPDATE_DATETIME")
   
   GetVat = True
       
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Call gErrhandler.LogError(MODULE_NAME, "E6_GetVat")
   Err.Raise gErrhandler.LastErrNo, "E6_GetVat", gErrhandler.LastErrMsg
End Function

Public Function GetSupplier(e6_data As clsE6Service_DTO) As Boolean
On Error GoTo ErrHandle
    
   GetSupplier = False
   
   If e6_data Is Nothing Then GoTo BEFORE_EXIT
   
   Dim i As Integer
   Dim j As Integer
   
   Dim retMsg As String
   Dim sIn As Long
   Dim sOut As Long
   Dim retCode As Long
   
   serviceName = "E6_GetSupplier"
   
   sIn = gSaSc.SASDAlloc
   
   e6_data.SET_STATUS = FLAG_Y 'Only Call With Flag 'Y'
   
   If Not SASDClear(gSaSc, sIn) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "SUPPLIER_CODE", e6_data.GET_SUPPLIER_CODE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "ORG_ID", gUser.org_id) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "STATUS", e6_data.GET_STATUS) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, serviceName, sIn, sOut) Then GoTo BEFORE_EXIT

   If val(SASDGetValue(gSaSc, sOut, "RET_CODE")) = RET_DATA_NOT_FOUND Then
      Call MsgBox(GetMsg(No_Data_Found), vbExclamation, MSG_TITLE_EXCLAMATION, , , True)
      GoTo BEFORE_EXIT
   Else
      If Not SASDShow_Return_Get(gSaSc, sOut, retCode, retMsg) Then GoTo BEFORE_EXIT
   End If
   
   e6_data.SET_SUPPLIER_ID = SASDGetValue(gSaSc, sOut, "SUPPLIER_ID[0]")
   e6_data.SET_ORG_ID = SASDGetValue(gSaSc, sOut, "ORG_ID[0]")
   e6_data.SET_SUPPLIER_CODE = SASDGetValue(gSaSc, sOut, "SUPPLIER_CODE[0]")
   e6_data.SET_SUPPLIER_NAME = SASDGetValue(gSaSc, sOut, "SUPPLIER_NAME[0]")
   e6_data.SET_ADDRESS = SASDGetValue(gSaSc, sOut, "ADDRESS[0]")
   e6_data.SET_PRV_ID = SASDGetValue(gSaSc, sOut, "PRV_ID[0]")
   e6_data.SET_POST_CODE = SASDGetValue(gSaSc, sOut, "POST_CODE[0]")
   e6_data.SET_PHONE = SASDGetValue(gSaSc, sOut, "PHONE[0]")
   e6_data.SET_FAX = SASDGetValue(gSaSc, sOut, "FAX[0]")
   e6_data.SET_SUP_REMARK = SASDGetValue(gSaSc, sOut, "REMARK[0]")
   e6_data.SET_STATUS = SASDGetValue(gSaSc, sOut, "STATUS[0]")
   e6_data.SET_SUP_CREATE_USER = SASDGetValue(gSaSc, sOut, "CREATE_USER[0]")
   e6_data.SET_SUP_CREATE_DATETIME = SASDGetValue(gSaSc, sOut, "CREATE_DATETIME[0]")
   e6_data.SET_SUP_UPDATE_USER = SASDGetValue(gSaSc, sOut, "UPDATE_USER")
   e6_data.SET_SUP_UPDATE_DATETIME = SASDGetValue(gSaSc, sOut, "UPDATE_DATETIME[0]")
   e6_data.SET_PART_FLAG = SASDGetValue(gSaSc, sOut, "PART_FLAG[0]")
   e6_data.SET_OFF_MAT_FLAG = SASDGetValue(gSaSc, sOut, "OFF_MAT_FLAG[0]")
   e6_data.SET_ASS_EG_FLAG = SASDGetValue(gSaSc, sOut, "ASS_EG_FLAG[0]")
   e6_data.SET_ASS_OFF_FLAG = SASDGetValue(gSaSc, sOut, "ASS_OFF_FLAG[0]")
   e6_data.SET_GFMIS_CODE = SASDGetValue(gSaSc, sOut, "GFMIS_CODE[0]")
   e6_data.SET_TAX_ID = SASDGetValue(gSaSc, sOut, "TAX_ID[0]")
   e6_data.SET_BOOK_NO = SASDGetValue(gSaSc, sOut, "BOOK_NO[0]")
   e6_data.SET_BOOK_NAME = SASDGetValue(gSaSc, sOut, "BOOK_NAME[0]")
   e6_data.SET_ACC_REMARK = SASDGetValue(gSaSc, sOut, "ACC_REMARK[0]")
   e6_data.SET_ACC_UPDATE_USER = SASDGetValue(gSaSc, sOut, "ACC_UPDATE_USER[0]")
   e6_data.SET_ACC_UPDATE_DATETIME = SASDGetValue(gSaSc, sOut, "ACC_UPDATE_DATETIME[0]")
   
   GetSupplier = True
       
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Call gErrhandler.LogError(MODULE_NAME, "GetSupplier")
   Err.Raise gErrhandler.LastErrNo, "GetSupplier", gErrhandler.LastErrMsg
End Function

