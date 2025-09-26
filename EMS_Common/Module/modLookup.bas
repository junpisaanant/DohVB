Attribute VB_Name = "modLookup"
Option Explicit

Const MODULE_NAME = "modLookup"

Private Const CONST_SERVICE_OPTION_1 = "1"

' *** RENTER ***
Private Const CONST_LST_RENTER_COL_COUNT = 10

Private Const CONST_RENTER_ID = 0
Private Const CONST_RENTER_TYPE = 1
Private Const CONST_RENTER_CODE = 2
Private Const CONST_RENTER_TITLE_NAME = 3
Private Const CONST_RENTER_FIRST_NAME = 4
Private Const CONST_RENTER_LAST_NAME = 5
Private Const CONST_RENTER_TAX_ID = 6
Private Const CONST_RENTER_CARD_ID = 7
Private Const CONST_STATUS = 8
Private Const CONST_RENTER_DOH_ORDER = 9

Public Function GetRenter(ByVal pRenterCode As String _
                                                   , ByVal pRenterType As String _
                                                  , Optional ByVal pStatus As String = "") As clsRenter
On Error GoTo ErrHandle

Dim pDataCollection As Collection
Dim cRenter As clsRenter

   Set pDataCollection = LstRenter(CONST_SERVICE_OPTION_1, , pRenterCode, , pRenterType, , , , pStatus)
 
   If pDataCollection Is Nothing Then GoTo BEFORE_EXIT
   
   Set cRenter = pDataCollection.Item(1)

   Set GetRenter = cRenter

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetRenter")
   err.Raise gErrhandler.LastErrNo, "GetRenter", gErrhandler.LastErrMsg
End Function

Public Function LstRenter(ByVal pServiceOption As String _
                                                 , Optional ByVal pRenterID As String = "" _
                                                 , Optional ByVal pRenterCode As String = "" _
                                                 , Optional ByVal pRenterName As String = "" _
                                                 , Optional ByVal pRenterType As String = "" _
                                                 , Optional ByVal pRenterTypeNoteQ As String = "" _
                                                 , Optional ByVal pRenterParentID As String = "" _
                                                 , Optional ByVal pRenterTaxID As String = "" _
                                                 , Optional ByVal pStatus As String = "") As Collection
On Error GoTo ErrHandle

Dim pDataCollection As Collection
Dim cRenter As clsRenter

Dim i As Long
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long

Dim sData As String
Dim sRenterNameFlag As String
Dim sRenterTaxIDFlag As String
Dim sRENTER_NAME_LIKE As String
Dim sRENTER_TAX_ID_LIKE As String

   pSASD = gSASc.SASDAlloc

   'input Data
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   
   ' - - - Input Data Optional - - -
   If Not SASDAddVar(gSASc, pSASD, "RENTER_ID", pRenterID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "RENTER_TYPE", pRenterType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "RENTER_TYPE_NOTEQ", pRenterTypeNoteQ) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "RENTER_CODE", pRenterCode) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "RENTER_PARENT_ID", pRenterParentID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "RENTER_STATUS", pStatus) Then GoTo BEFORE_EXIT

   ' - - - Input Data Mandatory - - -
   sRENTER_NAME_LIKE = ReplaceStarWithPercent(Trim$(pRenterName), sRenterNameFlag)
   If sRenterNameFlag = ACTIVE_CODE Then
      If Not SASDAddVar(gSASc, pSASD, "RENTER_NAME", sRENTER_NAME_LIKE) Then GoTo BEFORE_EXIT
   Else
      If Not SASDAddVar(gSASc, pSASD, "RENTER_NAME", Trim$(pRenterName)) Then GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, pSASD, "RENTER_NAME_LIKE", sRenterNameFlag) Then GoTo BEFORE_EXIT

   sRENTER_TAX_ID_LIKE = ReplaceStarWithPercent(Trim$(pRenterTaxID), sRenterTaxIDFlag)
   If sRenterTaxIDFlag = ACTIVE_CODE Then
      If Not SASDAddVar(gSASc, pSASD, "RENTER_TAX_ID", sRENTER_TAX_ID_LIKE) Then GoTo BEFORE_EXIT
   Else
      If Not SASDAddVar(gSASc, pSASD, "RENTER_TAX_ID", Trim$(pRenterTaxID)) Then GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, pSASD, "RENTER_TAX_ID_LIKE", sRenterTaxIDFlag) Then GoTo BEFORE_EXIT
      
   If Not SASDAddVar(gSASc, pSASD, "SERVICE_OPTION", pServiceOption) Then GoTo BEFORE_EXIT

   ' - - - Call Service - - -
   If Not CallService(gSASc, "E2_LstRenter", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
    If Not SASDShow_Return_Get(gSASc, rcode) Then GoTo BEFORE_EXIT

   'Output Data
   sData = SASDGetValue(gSASc, rcode, "RECORD_COUNT")
   RowCount = val(sData)
   
   If RowCount = 0 Then
      GoTo BEFORE_EXIT
   End If

Set pDataCollection = New Collection

   For i = 0 To RowCount - 1
         
         Set cRenter = New clsRenter
      
         cRenter.sRenterID = gSASc.SASDGetValue(rcode, "RENTER_ID" & "[" & i & "]")
         cRenter.sRenterType = gSASc.SASDGetValue(rcode, "RENTER_TYPE" & "[" & i & "]")
         cRenter.sRenterCode = gSASc.SASDGetValue(rcode, "RENTER_CODE" & "[" & i & "]")
         cRenter.sRenterTitleName = gSASc.SASDGetValue(rcode, "RENTER_TITLE_NAME" & "[" & i & "]")
         cRenter.sRenterFirstName = gSASc.SASDGetValue(rcode, "RENTER_FIRST_NAME" & "[" & i & "]")
         cRenter.sRenterLastName = gSASc.SASDGetValue(rcode, "RENTER_LAST_NAME" & "[" & i & "]")
         cRenter.sRenterTaxId = gSASc.SASDGetValue(rcode, "RENTER_TAX_ID" & "[" & i & "]")
         cRenter.sRenterCardID = gSASc.SASDGetValue(rcode, "RENTER_CARD_ID" & "[" & i & "]")
         cRenter.sStatus = gSASc.SASDGetValue(rcode, "STATUS" & "[" & i & "]")
         cRenter.sRenterDohOrder = gSASc.SASDGetValue(rcode, "RENTER_DOH_ORDER" & "[" & i & "]")
         
'         pDataCollection.Add cRenter
         Call pDataCollection.Add(cRenter)
         
   Next i

   Set LstRenter = pDataCollection

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LstRenter")
   err.Raise gErrhandler.LastErrNo, "LstRenter", gErrhandler.LastErrMsg
End Function

Public Function getOrg(ByRef outOrgCode As String, ByRef outOrgSubCode As String, _
                       ByRef outOrgId As String, ByRef outOrgName As String, _
                       Optional orgFullCode As String = "", Optional OrgCode As String = "", _
                       Optional OrgSubCode As String = "", Optional OrgID As String = "") As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim sData As String
Dim sDataOrg As String
Dim aData(1) As String
getOrg = False

   If orgFullCode = "" And (OrgCode = "" Or OrgSubCode = "") Then
      Call GetResMsg(0, GetMsg(Missing_Data, "รหัสศูนย์เครื่องจักรกล"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   
   
   If orgFullCode <> "" And OrgCode = "" Then
      orgFullCode = Replace(orgFullCode, "_", "0")
      orgFullCode = Format_Org(orgFullCode, False)
      OrgCode = mID(orgFullCode, 1, 3)
      OrgSubCode = mID(orgFullCode, 4, 2)
   End If
   
   pSASD = gSASc.SASDAlloc

   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   If Not SASDAddVar(gSASc, pSASD, "ORG_INT_TYPE", "I") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_CODE", OrgCode) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_SUBCODE", OrgSubCode) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "STATUS", "Y") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", OrgID) Then GoTo BEFORE_EXIT


   If Not CallService(gSASc, "E1_GetOrg", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
    If Not SASDShow_Return_Get(gSASc, rcode, , , , "รหัสอ้างอิงศูนย์เครื่องจักรกล") Then GoTo BEFORE_EXIT

   'Output Data
   outOrgId = gSASc.SASDGetValue(rcode, "ORG_ID")
   outOrgName = gSASc.SASDGetValue(rcode, "ORG_NAME")
   outOrgCode = gSASc.SASDGetValue(rcode, "ORG_CODE")
   outOrgSubCode = gSASc.SASDGetValue(rcode, "ORG_SUBCODE")

   getOrg = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "getOrg")
   err.Raise gErrhandler.LastErrNo, "getOrg", gErrhandler.LastErrMsg
End Function

Public Function GetEng(ByRef outEngName As String, sID As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim sData As String
Dim sChek As String
Dim sType As String

GetEng = False
   
   If Len(sID) <> 2 Then GoTo BEFORE_EXIT

   pSASD = gSASc.SASDAlloc

   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   If Not SASDAddVar(gSASc, pSASD, "EQ_TYPE_CODE", sID) Then GoTo BEFORE_EXIT

   If Not CallService(gSASc, "E1_GetEquipType", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   'Check data
   If Not SASDShow_Return_Get(gSASc, rcode, , , , "รหัสเครื่องจักรกล") Then GoTo BEFORE_EXIT

   'Output Data
   If gSASc.SASDGetValue(rcode, "STATUS") = gSTATUS_CANCEL Then
      Call GetResMsg(0, "ข้อมูลรหัสเครื่องจักรกลไม่สามารถใช้งานได้โปรดระบุใหม่", "เนื่องจากข้อมูลรหัสเครื่องจักรกลเป็นสถานะยกเลิกใช้งาน" _
                      , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   Else
      outEngName = gSASc.SASDGetValue(rcode, "EQ_TYPE_NAME")
   End If
   
GetEng = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetEng")
   err.Raise gErrhandler.LastErrNo, "GetEng", gErrhandler.LastErrMsg
End Function
Public Function GetDOH_MINI(DOHNO As String, budgetEqType As String, ByRef outDohId As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long


GetDOH_MINI = False
   

   pSASD = gSASc.SASDAlloc

   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", budgetEqType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "DOH_NO", Format_Machine(DOHNO, False, budgetEqType)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT

   If Not CallService(gSASc, "E1_GetEqStatus", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   'Check data
   If Not SASDShow_Return_Get(gSASc, rcode, , , , "รหัสเครื่องจักรกล") Then GoTo BEFORE_EXIT

   'Output Data
    outDohId = Replace(gSASc.SASDGetValue(rcode, "DOH_ID"), "|", "")

   
GetDOH_MINI = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetDOH_MINI")
   err.Raise gErrhandler.LastErrNo, "GetDOH_MINI", gErrhandler.LastErrMsg
End Function
Public Function GetDOH(DOHNO As String, budgetEqType As String, ByRef outDohId As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long

GetDOH = False
   

   pSASD = gSASc.SASDAlloc

   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", budgetEqType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "DOH_NO", Format_Machine(DOHNO, False, budgetEqType)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT

   If Not CallService(gSASc, "E1_GetEquip", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   'Check data
   If Not SASDShow_Return_Get(gSASc, rcode, , , , "รหัสเครื่องจักรกล") Then GoTo BEFORE_EXIT

   'Output Data
    outDohId = gSASc.SASDGetValue(rcode, "DOH_ID")

   
GetDOH = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetDOH")
   err.Raise gErrhandler.LastErrNo, "GetDOH", gErrhandler.LastErrMsg
End Function


Public Function GetENMake(ByRef sModel As String, ByRef sLabel As String, ByRef sName As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim sData As String
Dim sChek As String
Dim sBrandId As String

   GetENMake = False

   sBrandId = Trim$(sModel)

   pSASD = gSASc.SASDAlloc

   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   If Not SASDAddVar(gSASc, pSASD, "EQ_MAKE_CODE", sBrandId) Then GoTo BEFORE_EXIT

   If Not CallService(gSASc, "E1_GetEquipMake", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Get(gSASc, rcode, , , , sLabel) Then GoTo BEFORE_EXIT

   'Output Data
   If gSASc.SASDGetValue(rcode, "STATUS") = gSTATUS_CANCEL Then
      Call GetResMsg(0, "ข้อมูล" & sLabel & "ไม่สามารถใช้งานได้โปรดระบุใหม่", "เนื่องจากข้อมูล" & sLabel & "เป็นสถานะยกเลิกใช้งาน" _
                      , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   Else
      sName = gSASc.SASDGetValue(rcode, "EQ_MAKE_NAME")
   End If

   GetENMake = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetENMake")
   err.Raise gErrhandler.LastErrNo, "GetENMake", gErrhandler.LastErrMsg
End Function


Public Function GetENModel(ByRef inMakeId As String, ByRef inModelId As String, ByRef sName As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim sData As String
Dim sChek As String
Dim sEngId As String
Dim SEND_NAME As String

   GetENModel = False

   sEngId = Trim$(inMakeId)
   SEND_NAME = Trim$(inModelId)

   pSASD = gSASc.SASDAlloc

   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   If Not SASDAddVar(gSASc, pSASD, "EQ_MAKE_CODE", sEngId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "EQ_MODEL_CODE", SEND_NAME) Then GoTo BEFORE_EXIT

   If Not CallService(gSASc, "E1_GetEquipModel", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Get(gSASc, rcode) Then GoTo BEFORE_EXIT

   'Output Data
   If gSASc.SASDGetValue(rcode, "STATUS") = gSTATUS_CANCEL Then
      Call GetResMsg(0, "ข้อมูลรุ่นเครื่องจักรกลไม่สามารถใช้งานได้โปรดระบุใหม่", "เนื่องจากข้อมูลรุ่นเครื่องจักรกลเป็นสถานะยกเลิกใช้งาน" _
                      , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   Else
      sName = gSASc.SASDGetValue(rcode, "EQ_MODEL_NAME")
   End If

   GetENModel = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetENModel")
   err.Raise gErrhandler.LastErrNo, "GetENModel", gErrhandler.LastErrMsg
End Function

Public Function GetMake(ByRef clsMake As clsMake, ByVal pMakeCode As String) As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim strServiceName As String
   
   GetMake = False
   
   strServiceName = "E6_GetMake"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT:
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "MAKE_CODE", pMakeCode) Then
      GoTo BEFORE_EXIT:
   End If

   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_Get(gSASc, lngSout, lngRetCode, strRetMsg) Then
      GoTo BEFORE_EXIT
   End If
   
   If lngRetCode <> RET_OK Then
      GoTo BEFORE_EXIT
   End If
   
   Set clsMake = New clsMake
   
   clsMake.MakeID = SASDGetValue_Array(gSASc, lngSout, "MAKE_ID", 0)
   clsMake.MakeCode = SASDGetValue_Array(gSASc, lngSout, "MAKE_CODE", 0)
   clsMake.MakeName = SASDGetValue_Array(gSASc, lngSout, "MAKE_NAME", 0)
   clsMake.REMARK = SASDGetValue_Array(gSASc, lngSout, "REMARK", 0)
   clsMake.Status = SASDGetValue_Array(gSASc, lngSout, "STATUS", 0)
   
   GetMake = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetMake")
   err.Raise gErrhandler.LastErrNo, "GetMake", gErrhandler.LastErrMsg
End Function

Public Function GetPart(ByRef clsPart As clsPart, ByVal pMakeID As String, ByVal pPartCode As String, Optional ByVal pPartTypeCode As String, Optional ByVal pPartId As String = "") As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim lngRetCode As Long
   Dim strRetMsg As String
   Dim strServiceName As String
   
   GetPart = False
   
   strServiceName = "E6_GetPart"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT:
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "MAKE_ID", pMakeID) Then
      GoTo BEFORE_EXIT:
   End If
   If pPartId <> "" Then
      If Not SASDAddVar(gSASc, lngSin, "PART_ID", pPartId) Then
         GoTo BEFORE_EXIT:
      End If
   End If
   If Not SASDAddVar(gSASc, lngSin, "PART_CODE", pPartCode) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "PART_TYPE_CODE", pPartTypeCode) Then
      GoTo BEFORE_EXIT:
   End If

   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_Get(gSASc, lngSout, lngRetCode, strRetMsg) Then
      GoTo BEFORE_EXIT
   End If
   
   If lngRetCode <> RET_OK Then
      GoTo BEFORE_EXIT
   End If
   
   Set clsPart = New clsPart
   
   clsPart.PartID = SASDGetValue_Array(gSASc, lngSout, "PART_ID", 0)
   clsPart.PartCode = SASDGetValue_Array(gSASc, lngSout, "PART_CODE", 0)
   clsPart.PartName = SASDGetValue_Array(gSASc, lngSout, "PART_NAME", 0)
   clsPart.PartTypeID = SASDGetValue_Array(gSASc, lngSout, "PART_TYPE_ID", 0)
   clsPart.PartTypeCode = SASDGetValue_Array(gSASc, lngSout, "PART_TYPE_CODE", 0)
   clsPart.PartTypeName = SASDGetValue_Array(gSASc, lngSout, "PART_TYPE_NAME", 0)
   clsPart.UnitID = SASDGetValue_Array(gSASc, lngSout, "UNIT_ID", 0)
   clsPart.UnitCode = SASDGetValue_Array(gSASc, lngSout, "UNIT_CODE", 0)
   clsPart.UnitName = SASDGetValue_Array(gSASc, lngSout, "UNIT_SHORT_NAME", 0)
   clsPart.PartSize = SASDGetValue_Array(gSASc, lngSout, "PART_SIZE", 0)
   clsPart.PartModel = SASDGetValue_Array(gSASc, lngSout, "PART_MODEL", 0)
   clsPart.REMARK = SASDGetValue_Array(gSASc, lngSout, "REMARK", 0)
   clsPart.Status = SASDGetValue_Array(gSASc, lngSout, "STATUS", 0)
   
   GetPart = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetPart")
   err.Raise gErrhandler.LastErrNo, "GetPart", gErrhandler.LastErrMsg
End Function

Public Function GetInventory(ByRef clsInventory As clsInventory, ByVal pMakeID As String, ByVal pPartCode As String, Optional ByVal pPartTypeCode As String, Optional ByVal bCheckPartStatus As Boolean, Optional ByVal pPartId As String = "", Optional ByVal pFlagFuel As String = "") As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim lngRetCode As Long
   Dim strRetMsg As String
   Dim strServiceName As String
   Dim strTmp As String
   Dim sOptionChar As String
   
   GetInventory = False
   
   strServiceName = "E6_GetInventory"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT:
   End If
   
   If bCheckPartStatus Then
      If Not SASDAddVar(gSASc, lngSin, "PART_STATUS_CHECK", "Y") Then GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.ORG_ID) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_TYPE", gCurrBudgetType) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "MAKE_ID", pMakeID) Then
      GoTo BEFORE_EXIT:
   End If
   If pPartId <> "" Then
      If Not SASDAddVar(gSASc, lngSin, "PART_ID", pPartId) Then
         GoTo BEFORE_EXIT:
      End If
   End If
   If Not SASDAddVar(gSASc, lngSin, "PART_CODE", pPartCode) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "PART_TYPE_CODE", pPartTypeCode) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "FLAG_FUEL", pFlagFuel) Then
      GoTo BEFORE_EXIT:
   End If

   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_Get(gSASc, lngSout, lngRetCode, strRetMsg) Then
      GoTo BEFORE_EXIT
   End If
   
   If lngRetCode <> RET_OK Then
      GoTo BEFORE_EXIT
   End If
   
   Set clsInventory = New clsInventory
   
   clsInventory.InvID = SASDGetValue_Array(gSASc, lngSout, "INV_ID", 0)
   clsInventory.PartID = SASDGetValue_Array(gSASc, lngSout, "PART_ID", 0)
   clsInventory.PartCode = SASDGetValue_Array(gSASc, lngSout, "PART_CODE", 0)
   clsInventory.PartName = SASDGetValue_Array(gSASc, lngSout, "PART_NAME", 0)
   clsInventory.PartTypeID = SASDGetValue_Array(gSASc, lngSout, "PART_TYPE_ID", 0)
   clsInventory.PartTypeCode = SASDGetValue_Array(gSASc, lngSout, "PART_TYPE_CODE", 0)
   clsInventory.PartTypeName = SASDGetValue_Array(gSASc, lngSout, "PART_TYPE_NAME", 0)
   clsInventory.UnitID = SASDGetValue_Array(gSASc, lngSout, "UNIT_ID", 0)
   clsInventory.UnitCode = SASDGetValue_Array(gSASc, lngSout, "UNIT_CODE", 0)
   clsInventory.UnitName = SASDGetValue_Array(gSASc, lngSout, "UNIT_SHORT_NAME", 0)
   clsInventory.PartSize = SASDGetValue_Array(gSASc, lngSout, "PART_SIZE", 0)
   clsInventory.PartModel = SASDGetValue_Array(gSASc, lngSout, "PART_MODEL", 0)
   clsInventory.Warehouse = SASDGetValue_Array(gSASc, lngSout, "WAREHOUSE", 0)
   
   strTmp = SASDGetValue_Array(gSASc, lngSout, "LOWER_LIMIT", 0)
   clsInventory.Lower = IIf(strTmp = "", "0", strTmp)
   
   strTmp = SASDGetValue_Array(gSASc, lngSout, "UPPER_LIMIT", 0)
   clsInventory.Upper = IIf(strTmp = "", "0", strTmp)
   
   clsInventory.LastJournal = SASDGetValue_Array(gSASc, lngSout, "LAST_JOURNAL", 0)
   
   strTmp = SASDGetValue_Array(gSASc, lngSout, "BALL_FORWARD", 0)
   clsInventory.BalForward = IIf(strTmp = "", "0", strTmp)
   
   strTmp = SASDGetValue_Array(gSASc, lngSout, "TOT_STOCK", 0)
   clsInventory.TotStock = IIf(strTmp = "", "0", strTmp)
   
   clsInventory.REMARK = SASDGetValue_Array(gSASc, lngSout, "REMARK", 0)
   clsInventory.Status = SASDGetValue_Array(gSASc, lngSout, "STATUS", 0)
   
   GetInventory = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetInventory")
   err.Raise gErrhandler.LastErrNo, "GetInventory", gErrhandler.LastErrMsg
End Function

Public Function GetPartType(ByRef pPartTypeName As String, ByVal pPartTypeCode As String) As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim lngRetCode As Long
   Dim strRetMsg As String
   Dim strServiceName As String
   Dim strTmp As String
   
   GetPartType = False
   
   strServiceName = "E6_GetPartType"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT:
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "PART_TYPE_CODE", pPartTypeCode) Then
      GoTo BEFORE_EXIT:
   End If

   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_Get(gSASc, lngSout, lngRetCode, strRetMsg) Then
      GoTo BEFORE_EXIT
   End If
   
   If lngRetCode <> RET_OK Then
      GoTo BEFORE_EXIT
   End If
   
   pPartTypeName = SASDGetValue_Array(gSASc, lngSout, "PART_TYPE_NAME", 0)
   
   GetPartType = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetPartType")
   err.Raise gErrhandler.LastErrNo, "GetPartType", gErrhandler.LastErrMsg
End Function





Public Function GetRentGroup(ByVal sEqTypeCode As String, sRentGroupCode As String, RentGroupName As String, Optional Caption As String = "กลุ่มเครื่องจักรกล") As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
   GetRentGroup = False


   pSASD = gSASc.SASDAlloc

   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSASc, pSASD, "EQ_TYPE_CODE", sEqTypeCode) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "RENT_GROUP_CODE", sRentGroupCode) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSASc, "E2_GetRentGroup", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_Get(gSASc, rcode, , , , Caption) Then GoTo BEFORE_EXIT

   RentGroupName = gSASc.SASDGetValue(rcode, "RENT_GROUP_NAME")
   
   GetRentGroup = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetRentGroup")
   err.Raise gErrhandler.LastErrNo, "GetRentGroup", gErrhandler.LastErrMsg
End Function

