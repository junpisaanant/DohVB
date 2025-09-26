VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsF140_141_DAO"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Private Const MODULE_NAME As String = "clsF140_141"

Private Const REF_TYPE_F109 As String = "1"
Private Const REF_TYPE_F128 As String = "2"

Private Const PROCURE_TYPE_P As String = "P"
Private Const PROCURE_TYPE_S As String = "S"

Private serviceName As String

Public Enum FINE_F1281
   TAB_F140 = 0
   TAB_F141
   ALL
End Enum

Public Function RepEMSFB06(f140_141_data As clsF140_141_DTO) As Boolean
On Error GoTo ErrHandle

   RepEMSFB06 = False

   If f140_141_data Is Nothing Then GoTo BEFORE_EXIT

   Dim sIn As Long
   Dim sOut As Long
   Dim retCode As Long
   Dim retMsg As String

   serviceName = "E11_RepEMSFB06"

   sIn = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, sIn) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "F140_ID", f140_141_data.GET_F140_ID) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, serviceName, sIn, sOut) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, sOut, retCode, retMsg, True) Then GoTo BEFORE_EXIT
   
   f140_141_data.SET_RET_CODE = retCode
   
   f140_141_data.SET_ADDRESS = SASDGetValue(gSaSc, sOut, "ADDRESS")
   f140_141_data.SET_F140_NO = SASDGetValue(gSaSc, sOut, "F140_NO")
   f140_141_data.SET_F140_DAY = SASDGetValue(gSaSc, sOut, "F140_DAY")
   f140_141_data.SET_F140_MONTH = SASDGetValue(gSaSc, sOut, "F140_MONTH")
   f140_141_data.SET_F140_YEAR = SASDGetValue(gSaSc, sOut, "F140_YEAR")
   f140_141_data.SET_F140_SUBJECT = SASDGetValue(gSaSc, sOut, "SUBJECT")
   f140_141_data.SET_F140_INFORM = SASDGetValue(gSaSc, sOut, "INFORM")
   f140_141_data.SET_REF_DOC_NO = SASDGetValue(gSaSc, sOut, "REF_DOC_NO")
   f140_141_data.SET_REF_DOC_DATE = SASDGetValue(gSaSc, sOut, "REF_DOC_DATE")
   f140_141_data.SET_SUPPLIER_TYPE = SASDGetValue(gSaSc, sOut, "SUPPLIER_TYPE")
   f140_141_data.SET_SUPPLIER_NAME = SASDGetValue(gSaSc, sOut, "SUPPLIER_NAME")
   f140_141_data.SET_F140_CONTRACT_NO = SASDGetValue(gSaSc, sOut, "CONTRACT_NO")
   f140_141_data.SET_EXPIRE_DAY = SASDGetValue(gSaSc, sOut, "EXPIRE_DAY")
   f140_141_data.SET_EXPIRE_MONTH = SASDGetValue(gSaSc, sOut, "EXPIRE_MONTH")
   f140_141_data.SET_EXPIRE_YEAR = SASDGetValue(gSaSc, sOut, "EXPIRE_YEAR")
   f140_141_data.SET_F140_FINE_PERDAY = SASDGetValue(gSaSc, sOut, "FINE_PERDAY")
   f140_141_data.SET_F140_PAY_AT = SASDGetValue(gSaSc, sOut, "PAY_AT")
   f140_141_data.SET_F140_AUTH_SECTION = SASDGetValue(gSaSc, sOut, "AUTH_SECTION")
   f140_141_data.SET_F140_AUTH_TEL = SASDGetValue(gSaSc, sOut, "AUTH_TEL")

   RepEMSFB06 = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Call gErrhandler.LogError(MODULE_NAME, "RepEMSFB06")
   Err.Raise gErrhandler.LastErrNo, "RepEMSFB06", gErrhandler.LastErrMsg
End Function

Public Function RepEMSFB07(f140_141_data As clsF140_141_DTO) As Boolean
On Error GoTo ErrHandle

   RepEMSFB07 = False

   If f140_141_data Is Nothing Then GoTo BEFORE_EXIT

   Dim sIn As Long
   Dim sOut As Long
   Dim retCode As Long
   Dim retMsg As String

   serviceName = "E11_RepEMSFB07"

   sIn = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, sIn) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "F141_ID", f140_141_data.GET_F141_ID) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, serviceName, sIn, sOut) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, sOut, retCode, retMsg, True) Then GoTo BEFORE_EXIT
   
   f140_141_data.SET_RET_CODE = retCode
   
   f140_141_data.SET_ADDRESS = SASDGetValue(gSaSc, sOut, "ADDRESS")
   f140_141_data.SET_F140_NO = SASDGetValue(gSaSc, sOut, "F140_NO")
   f140_141_data.SET_F140_DATE = SASDGetValue(gSaSc, sOut, "F140_DATE")
   f140_141_data.SET_F141_NO = SASDGetValue(gSaSc, sOut, "F141_NO")
   f140_141_data.SET_F141_DAY = SASDGetValue(gSaSc, sOut, "F141_DAY")
   f140_141_data.SET_F141_MONTH = SASDGetValue(gSaSc, sOut, "F141_MONTH")
   f140_141_data.SET_F141_YEAR = SASDGetValue(gSaSc, sOut, "F141_YEAR")
   f140_141_data.SET_F141_SUBJECT = SASDGetValue(gSaSc, sOut, "SUBJECT")
   f140_141_data.SET_F141_INFORM = SASDGetValue(gSaSc, sOut, "INFORM")
   f140_141_data.SET_REF_DOC_NO = SASDGetValue(gSaSc, sOut, "REF_DOC_NO")
   f140_141_data.SET_REF_DOC_DATE = SASDGetValue(gSaSc, sOut, "REF_DOC_DATE")
   f140_141_data.SET_SUPPLIER_TYPE = SASDGetValue(gSaSc, sOut, "SUPPLIER_TYPE")
   f140_141_data.SET_SUPPLIER_NAME = SASDGetValue(gSaSc, sOut, "SUPPLIER_NAME")
   f140_141_data.SET_EXPIRE_DAY = SASDGetValue(gSaSc, sOut, "EXPIRE_DAY")
   f140_141_data.SET_EXPIRE_MONTH = SASDGetValue(gSaSc, sOut, "EXPIRE_MONTH")
   f140_141_data.SET_EXPIRE_YEAR = SASDGetValue(gSaSc, sOut, "EXPIRE_YEAR")
   f140_141_data.SET_F141_CONSIGN_DAY = SASDGetValue(gSaSc, sOut, "CONSIGN_DAY")
   f140_141_data.SET_F141_CONSIGN_MONTH = SASDGetValue(gSaSc, sOut, "CONSIGN_MONTH")
   f140_141_data.SET_F141_CONSIGN_YEAR = SASDGetValue(gSaSc, sOut, "CONSIGN_YEAR")
   f140_141_data.SET_F141_FINE_PERDAY = SASDGetValue(gSaSc, sOut, "FINE_PERDAY")
   f140_141_data.SET_F141_FINE_START_DAY = SASDGetValue(gSaSc, sOut, "START_DAY")
   f140_141_data.SET_F141_FINE_START_MONTH = SASDGetValue(gSaSc, sOut, "START_MONTH")
   f140_141_data.SET_F141_FINE_START_YEAR = SASDGetValue(gSaSc, sOut, "START_YEAR")
   f140_141_data.SET_F141_FINE_END_DAY = SASDGetValue(gSaSc, sOut, "END_DAY")
   f140_141_data.SET_F141_FINE_END_MONTH = SASDGetValue(gSaSc, sOut, "END_MONTH")
   f140_141_data.SET_F141_FINE_END_YEAR = SASDGetValue(gSaSc, sOut, "END_YEAR")
   f140_141_data.SET_F141_FINE_DAY = SASDGetValue(gSaSc, sOut, "FINE_DAY")
   f140_141_data.SET_F141_TOTAL_FINE_AMOUNT = SASDGetValue(gSaSc, sOut, "TOT_FINE")
   f140_141_data.SET_F141_AUTH_SECTION = SASDGetValue(gSaSc, sOut, "AUTH_SECTION")
   f140_141_data.SET_F141_AUTH_TEL = SASDGetValue(gSaSc, sOut, "AUTH_TEL")
   f140_141_data.SET_F141_AUTH_NAME = SASDGetValue(gSaSc, sOut, "AUTH_NAME")

   RepEMSFB07 = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Call gErrhandler.LogError(MODULE_NAME, "RepEMSFB07")
   Err.Raise gErrhandler.LastErrNo, "RepEMSFB07", gErrhandler.LastErrMsg
End Function

Public Function GetFine(f140_141_data As clsF140_141_DTO, Optional ByVal fineType As FINE_F1281 = ALL) As Boolean
On Error GoTo ErrHandle

   GetFine = False

   If f140_141_data Is Nothing Then GoTo BEFORE_EXIT

   Dim retMsg As String
   Dim sIn As Long
   Dim sOut As Long
   Dim retCode As Long
   
   serviceName = "E11_GetFine"

   sIn = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, sIn) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "F128_1_ID", f140_141_data.GET_F1281_ID) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, serviceName, sIn, sOut) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, sOut, retCode, retMsg, True) Then GoTo BEFORE_EXIT
   
   f140_141_data.SET_F1281_ID = SASDGetValue(gSaSc, sOut, "F128_1_ID")
   f140_141_data.SET_F1281_NO = SASDGetValue(gSaSc, sOut, "F1281_NO")
   f140_141_data.SET_F1281_DATE = SASDGetValue(gSaSc, sOut, "F1281_DATE")
   
   f140_141_data.SET_REF_DOC_NO = SASDGetValue(gSaSc, sOut, "REF_DOC_NO")
   f140_141_data.SET_REF_DOC_DATE = SASDGetValue(gSaSc, sOut, "REF_DOC_DATE")
   f140_141_data.SET_REF_DOC_TYPE = SASDGetValue(gSaSc, sOut, "REF_DOC_TYPE")

   f140_141_data.SET_F101_NO = SASDGetValue(gSaSc, sOut, "F101_NO")
   f140_141_data.SET_F101_DATE = SASDGetValue(gSaSc, sOut, "F101_DATE")
   f140_141_data.SET_EXPIRE_DATE = SASDGetValue(gSaSc, sOut, "EXPIRE_DATE")
   f140_141_data.SET_SUPPLIER_NAME = SASDGetValue(gSaSc, sOut, "SUPPLIER_NAME")
   f140_141_data.SET_SUPPLIER_TYPE = SASDGetValue(gSaSc, sOut, "SUPPLIER_TYPE")
   f140_141_data.SET_REMARK = SASDGetValue(gSaSc, sOut, "FINE_REMARK")
   
   If (fineType = FINE_F1281.TAB_F140) Or (fineType = FINE_F1281.ALL) Then
      f140_141_data.SET_F140_ID = SASDGetValue(gSaSc, sOut, "F140_ID")
      f140_141_data.SET_F140_NO = SASDGetValue(gSaSc, sOut, "F140_NO")
      f140_141_data.SET_F140_DATE = SASDGetValue(gSaSc, sOut, "F140_DATE")
      f140_141_data.SET_F140_SUBJECT = SASDGetValue(gSaSc, sOut, "SUBJECT")
      f140_141_data.SET_F140_INFORM = SASDGetValue(gSaSc, sOut, "INFORM")
      f140_141_data.SET_F140_CONTRACT_NO = SASDGetValue(gSaSc, sOut, "CONTRACT_NO")
      f140_141_data.SET_F140_FINE_PERDAY = SASDGetValue(gSaSc, sOut, "FINE_PERDAY")
      f140_141_data.SET_F140_PAY_AT = SASDGetValue(gSaSc, sOut, "PAY_AT")
      f140_141_data.SET_F140_PROCURE_TYPE = SASDGetValue(gSaSc, sOut, "PROCURE_TYPE-")
      f140_141_data.SET_F140_AUTH_SECTION = SASDGetValue(gSaSc, sOut, "AUTH_SECTION")
      f140_141_data.SET_F140_AUTH_TEL = SASDGetValue(gSaSc, sOut, "AUTH_TEL")
      f140_141_data.SET_F140_CREATE_USER = SASDGetValue(gSaSc, sOut, "CREATE_USER")
      f140_141_data.SET_F140_CREATE_DATETIME = SASDGetValue(gSaSc, sOut, "CREATE_DATETIME")
      f140_141_data.SET_F140_UPDATE_USER = SASDGetValue(gSaSc, sOut, "UPDATE_USER")
      f140_141_data.SET_F140_UPDATE_DATETIME = SASDGetValue(gSaSc, sOut, "UPDATE_DATETIME")
   End If
         
   If (fineType = FINE_F1281.TAB_F141) Or (fineType = FINE_F1281.ALL) Then
      f140_141_data.SET_F141_ID = SASDGetValue(gSaSc, sOut, "F141_ID")
      f140_141_data.SET_F141_NO = SASDGetValue(gSaSc, sOut, "F141_NO")
      f140_141_data.SET_F141_DATE = SASDGetValue(gSaSc, sOut, "F141_DATE")
      f140_141_data.SET_F141_SUBJECT = SASDGetValue(gSaSc, sOut, "SUBJECT_P41")
      f140_141_data.SET_F141_INFORM = SASDGetValue(gSaSc, sOut, "INFORM_P41")
      f140_141_data.SET_F141_CONSIGN_DATE = SASDGetValue(gSaSc, sOut, "CONSIGN_DATE")
      f140_141_data.SET_F141_FINE_PERDAY = SASDGetValue(gSaSc, sOut, "FINE_PERDAY_P41")
      f140_141_data.SET_F141_FINE_START_DATE = SASDGetValue(gSaSc, sOut, "FINE_START_DATE")
      f140_141_data.SET_F141_FINE_END_DATE = SASDGetValue(gSaSc, sOut, "FINE_END_DATE")
      f140_141_data.SET_F141_FINE_DAY = SASDGetValue(gSaSc, sOut, "FINE_DAY")
      f140_141_data.SET_F141_AUTH_SECTION = SASDGetValue(gSaSc, sOut, "AUTH_SECTION_P41")
      f140_141_data.SET_F141_AUTH_TEL = SASDGetValue(gSaSc, sOut, "AUTH_TEL_P41")
      f140_141_data.SET_F141_PROCURE_TYPE = SASDGetValue(gSaSc, sOut, "PROCURE_TYPE-")
      f140_141_data.SET_F141_CREATE_USER = SASDGetValue(gSaSc, sOut, "CREATE_USER_P41")
      f140_141_data.SET_F141_CREATE_DATETIME = SASDGetValue(gSaSc, sOut, "CREATE_DATETIME_P41")
      f140_141_data.SET_F141_UPDATE_USER = SASDGetValue(gSaSc, sOut, "UPDATE_USER_P41")
      f140_141_data.SET_F141_UPDATE_DATETIME = SASDGetValue(gSaSc, sOut, "UPDATE_DATETIME_P41")
      
      f140_141_data.SET_F141_FINE_AMOUNT = ""
      
      If f140_141_data.GET_F141_FINE_DAY <> "" And f140_141_data.GET_F141_FINE_PERDAY <> "" Then
         f140_141_data.SET_F141_FINE_AMOUNT = CStr(CInt(f140_141_data.GET_F141_FINE_DAY) * _
                                                   CDbl(f140_141_data.GET_F141_FINE_PERDAY))
      End If
      
      f140_141_data.SET_F141_TOTAL_FINE_AMOUNT = f140_141_data.GET_F141_FINE_AMOUNT
      
   End If

   GetFine = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Call gErrhandler.LogError(MODULE_NAME, "GetFine")
   Err.Raise gErrhandler.LastErrNo, "GetFine", gErrhandler.LastErrMsg
End Function

Public Function InsF140(f140_141_data As clsF140_141_DTO) As Boolean
On Error GoTo ErrHandle

   InsF140 = False

   If f140_141_data Is Nothing Then GoTo BEFORE_EXIT

   Dim retMsg As String
   Dim sIn As Long
   Dim sOut As Long
   Dim retCode As Long

   serviceName = "E11_InsF140"

   sIn = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, sIn) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, sIn, "PROCURE_TYPE", IIf(gCurrAppPartType = gAppType.App_Part_Type_S, PROCURE_TYPE_S, PROCURE_TYPE_P)) Then GoTo BEFORE_EXIT
   
   If Not AddVarForInsUpdF140(sIn, f140_141_data) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, serviceName, sIn, sOut) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Insert(gSaSc, sOut, retCode, retMsg, True) Then GoTo BEFORE_EXIT

   InsF140 = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Call gErrhandler.LogError(MODULE_NAME, "InsF140")
   Err.Raise gErrhandler.LastErrNo, "InsF140", gErrhandler.LastErrMsg
End Function

Public Function InsF141(f140_141_data As clsF140_141_DTO) As Boolean
On Error GoTo ErrHandle

   InsF141 = False

   If f140_141_data Is Nothing Then GoTo BEFORE_EXIT

   Dim retMsg As String
   Dim sIn As Long
   Dim sOut As Long
   Dim retCode As Long

   serviceName = "E11_InsF141"

   sIn = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, sIn) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, sIn, "PROCURE_TYPE", IIf(gCurrAppPartType = gAppType.App_Part_Type_S, PROCURE_TYPE_S, PROCURE_TYPE_P)) Then GoTo BEFORE_EXIT
   
   If Not AddVarForInsUpdF141(sIn, f140_141_data) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, serviceName, sIn, sOut) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Insert(gSaSc, sOut, retCode, retMsg, True) Then GoTo BEFORE_EXIT

   InsF141 = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Call gErrhandler.LogError(MODULE_NAME, "InsF141")
   Err.Raise gErrhandler.LastErrNo, "InsF141", gErrhandler.LastErrMsg
End Function

Public Function UpdF140(f140_141_data As clsF140_141_DTO) As Boolean
On Error GoTo ErrHandle

   UpdF140 = False

   If f140_141_data Is Nothing Then GoTo BEFORE_EXIT

   Dim retMsg As String
   Dim sIn As Long
   Dim sOut As Long
   Dim retCode As Long

   serviceName = "E11_UpdF140"

   sIn = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, sIn) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "F140_ID", f140_141_data.GET_F140_ID) Then GoTo BEFORE_EXIT
   If Not AddVarForInsUpdF140(sIn, f140_141_data) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, serviceName, sIn, sOut) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Update(gSaSc, sOut, retCode, retMsg, True) Then GoTo BEFORE_EXIT

   UpdF140 = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Call gErrhandler.LogError(MODULE_NAME, "UpdF140")
   Err.Raise gErrhandler.LastErrNo, "UpdF140", gErrhandler.LastErrMsg
End Function

Public Function UpdF141(f140_141_data As clsF140_141_DTO) As Boolean
On Error GoTo ErrHandle

   UpdF141 = False

   If f140_141_data Is Nothing Then GoTo BEFORE_EXIT

   Dim retMsg As String
   Dim sIn As Long
   Dim sOut As Long
   Dim retCode As Long

   serviceName = "E11_UpdF141"

   sIn = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, sIn) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "F141_ID", f140_141_data.GET_F141_ID) Then GoTo BEFORE_EXIT
   If Not AddVarForInsUpdF141(sIn, f140_141_data) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, serviceName, sIn, sOut) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Update(gSaSc, sOut, retCode, retMsg, True) Then GoTo BEFORE_EXIT

   UpdF141 = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Call gErrhandler.LogError(MODULE_NAME, "UpdF141")
   Err.Raise gErrhandler.LastErrNo, "UpdF141", gErrhandler.LastErrMsg
End Function

Public Function DelF140(f140_141_data As clsF140_141_DTO) As Boolean
On Error GoTo ErrHandle

   DelF140 = False

   If f140_141_data Is Nothing Then GoTo BEFORE_EXIT

   Dim retMsg As String
   Dim sIn As Long
   Dim sOut As Long
   Dim retCode As Long

   serviceName = "E11_DelF140"

   sIn = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, sIn) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "F128_1_ID", f140_141_data.GET_F1281_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "F140_ID", f140_141_data.GET_F140_ID) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, serviceName, sIn, sOut) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Delete(gSaSc, sOut, retCode, retMsg, True) Then GoTo BEFORE_EXIT

   DelF140 = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Call gErrhandler.LogError(MODULE_NAME, "DelF140")
   Err.Raise gErrhandler.LastErrNo, "DelF140", gErrhandler.LastErrMsg
End Function

Public Function DelF141(f140_141_data As clsF140_141_DTO) As Boolean
On Error GoTo ErrHandle

   DelF141 = False

   If f140_141_data Is Nothing Then GoTo BEFORE_EXIT

   Dim retMsg As String
   Dim sIn As Long
   Dim sOut As Long
   Dim retCode As Long

   serviceName = "E11_DelF141"

   sIn = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, sIn) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "F128_1_ID", f140_141_data.GET_F1281_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "F141_ID", f140_141_data.GET_F141_ID) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, serviceName, sIn, sOut) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Delete(gSaSc, sOut, retCode, retMsg, True) Then GoTo BEFORE_EXIT

   DelF141 = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Call gErrhandler.LogError(MODULE_NAME, "DelF141")
   Err.Raise gErrhandler.LastErrNo, "DelF141", gErrhandler.LastErrMsg
End Function

Private Function AddVarForInsUpdF140(ByRef sIn, f140_141_data As clsF140_141_DTO) As Boolean
On Error GoTo ErrHandle

   AddVarForInsUpdF140 = False

   If Not SASDAddVar(gSaSc, sIn, "F128_1_ID", f140_141_data.GET_F1281_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "F140_NO", f140_141_data.GET_F140_NO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "F140_DATE", f140_141_data.GET_F140_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "SUBJECT", f140_141_data.GET_F140_SUBJECT) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "INFORM", f140_141_data.GET_F140_INFORM) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "CONTRACT_NO", f140_141_data.GET_F140_CONTRACT_NO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "FINE_PERDAY", f140_141_data.GET_F140_FINE_PERDAY) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "PAY_AT", f140_141_data.GET_F140_PAY_AT) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "FINE_REMARK", f140_141_data.GET_REMARK) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "SUPPLIER_TYPE", f140_141_data.GET_SUPPLIER_TYPE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "AUTH_SECTION", f140_141_data.GET_F140_AUTH_SECTION) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "AUTH_TEL", f140_141_data.GET_F140_AUTH_TEL) Then GoTo BEFORE_EXIT
      
   AddVarForInsUpdF140 = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddVarForInsUpd")
   Err.Raise gErrhandler.LastErrNo, "AddVarForInsUpd", gErrhandler.LastErrMsg
End Function

Private Function AddVarForInsUpdF141(ByRef sIn, f140_141_data As clsF140_141_DTO) As Boolean
On Error GoTo ErrHandle

   AddVarForInsUpdF141 = False

   If Not SASDAddVar(gSaSc, sIn, "F128_1_ID", f140_141_data.GET_F1281_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "F141_NO", f140_141_data.GET_F141_NO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "F141_DATE", f140_141_data.GET_F141_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "SUBJECT", f140_141_data.GET_F141_SUBJECT) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "INFORM", f140_141_data.GET_F141_INFORM) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "CONSIGN_DATE", f140_141_data.GET_F141_CONSIGN_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "FINE_PERDAY", f140_141_data.GET_F141_FINE_PERDAY) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "FINE_START_DATE", f140_141_data.GET_F141_FINE_START_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "FINE_END_DATE", f140_141_data.GET_F141_FINE_END_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "FINE_DAY", f140_141_data.GET_F141_FINE_DAY) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "FINE_REMARK", f140_141_data.GET_REMARK) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "SUPPLIER_TYPE", f140_141_data.GET_SUPPLIER_TYPE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "AUTH_SECTION", f140_141_data.GET_F141_AUTH_SECTION) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "AUTH_TEL", f140_141_data.GET_F141_AUTH_TEL) Then GoTo BEFORE_EXIT
   
   AddVarForInsUpdF141 = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddVarForInsUpd")
   Err.Raise gErrhandler.LastErrNo, "AddVarForInsUpd", gErrhandler.LastErrMsg
End Function

Private Sub Class_Initialize()
On Error GoTo ErrHandle

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Class_Initialize")
   Err.Raise gErrhandler.LastErrNo, "Class_Initialize", gErrhandler.LastErrMsg
End Sub

Private Sub Class_Terminate()
On Error GoTo ErrHandle

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Class_Terminate")
   Err.Raise gErrhandler.LastErrNo, "Class_Terminate", gErrhandler.LastErrMsg
End Sub
