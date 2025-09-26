Attribute VB_Name = "modLookup_acc"

Option Explicit
Const MODULE_NAME = "modLookup"

Public Enum Enum_GetOrgOptions
   ONLY_CENTER_ORG = 0
   ONLY_NOT_CENTER_ORG
   ALL_ORG
   ORG_POLL
End Enum

Public Enum Enum_EqProductType
   OFFICE = 0
   SURVEY
End Enum

Private Enum UNITCOL
   C_ID = 0
   C_CODE
   C_NAME
   C_SHORT_NAME
   C_COUNT
End Enum

Private Enum GCOL_EQ_TYPE
   C_EQ_TYPE_CODE
   C_EQ_TYPE_NAME
   
   C_EQ_TYPE_ID
   C_REMARK
   C_USE_FLAG
   C_CREATE_USER
   C_CREATE_DATETIME
   C_UPDATE_USER
   C_UPDATE_DATETIME
   
   C_COUNT
End Enum

Public Function GetOrg_Acc(ByRef cClsOrg As clsOrg, mskOrgCode As MaskEdBox, Optional ByVal sSearchOptions As Enum_GetOrgOptions = ALL_ORG, Optional showErrMsg As Boolean = True) As Boolean
On Error GoTo errHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim rowCount As Long
   Dim sData As String
   Dim sSrhOption As String
   Dim lngSRetCode As Long
   
   GetOrg_Acc = False

   If Unformat_Org(mskOrgCode.Text) = "" Then
      MsgBox GetMsg(Missing_Data, "หน่วยงาน"), vbExclamation, MSG_TITLE_EXCLAMATION
      GoTo BEFORE_EXIT
   End If
   
   If Len(Unformat_Org(mskOrgCode.Text)) < 5 Then mskOrgCode.Text = Replace(mskOrgCode.Text, "_", "0")
   
   pSASD = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE", Unformat_Org(mskOrgCode.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "OUTPUT_OPTION", "G") Then GoTo BEFORE_EXIT
   
   Select Case sSearchOptions
      Case ONLY_CENTER_ORG
         sSrhOption = WHERE_ONLY_CENTER_ORG
      Case ONLY_NOT_CENTER_ORG
         sSrhOption = WHERE_ONLY_NOT_CENTER_ORG
      Case ALL_ORG
         sSrhOption = WHERE_ALL_ORG
      Case ORG_POLL
         sSrhOption = WHERE_ORG_POLL
   End Select
   
   If Not SASDAddVar(gSaSc, pSASD, "SRH_OPTION", sSrhOption) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A1_LstOrg", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If showErrMsg Then
      If Not SASDShow_Return_Get(gSaSc, rcode, lngSRetCode, , , "รหัสอ้างอิงหน่วยงาน") Then GoTo BEFORE_EXIT
   Else
      If SASDGetValue(gSaSc, rcode, ret_code) <> "0" Then GoTo BEFORE_EXIT
   End If
         
   Set cClsOrg = New clsOrg
   
   'Output Data
   cClsOrg.ORG_FULLCODE = Format_Org(gSaSc.SASDGetValue(rcode, "ORG_FULLCODE"))
   cClsOrg.ORG_TASK_NAME = gSaSc.SASDGetValue(rcode, "ORG_TASK_NAME")
   cClsOrg.org_name = gSaSc.SASDGetValue(rcode, "ORG_NAME")
   cClsOrg.org_id = gSaSc.SASDGetValue(rcode, "ORG_ID")
   cClsOrg.Org_Center = gSaSc.SASDGetValue(rcode, "ORG_CENTER")
   cClsOrg.ORG_TASK = gSaSc.SASDGetValue(rcode, "ORG_TASK")
   cClsOrg.Org_Level = gSaSc.SASDGetValue(rcode, "ORG_LEVEL")
   cClsOrg.ADDR_NO = gSaSc.SASDGetValue(rcode, "ADDR_NO")
   cClsOrg.ADDR_MOO = gSaSc.SASDGetValue(rcode, "ADDR_MOO")
   cClsOrg.ADDR_BUILDING = gSaSc.SASDGetValue(rcode, "ADDR_BUILDING")
   cClsOrg.ADDR_ROAD = gSaSc.SASDGetValue(rcode, "ADDR_ROAD")
   cClsOrg.ADDR_TUMBON = gSaSc.SASDGetValue(rcode, "ADDR_TUMBON")
   cClsOrg.ADDR_AMPHUR = gSaSc.SASDGetValue(rcode, "ADDR_AMPHUR")
   cClsOrg.PRV_NAME = gSaSc.SASDGetValue(rcode, "PRV_NAME")
   cClsOrg.PRV_CODE = gSaSc.SASDGetValue(rcode, "PRV_CODE")
   cClsOrg.ADDR_POSTCODE = gSaSc.SASDGetValue(rcode, "ADDR_POSTCODE")
   cClsOrg.TEL = gSaSc.SASDGetValue(rcode, "TEL")
   cClsOrg.fax = gSaSc.SASDGetValue(rcode, "FAX")
   cClsOrg.FINANCE_PLACE = gSaSc.SASDGetValue(rcode, "FINANCE_PLACE")
   cClsOrg.AREA_CODE = gSaSc.SASDGetValue(rcode, "AREA_CODE")
   cClsOrg.fund_code = gSaSc.SASDGetValue(rcode, "FUND_CODE")
   cClsOrg.FUND_ORG_CODE = gSaSc.SASDGetValue(rcode, "FUND_ORG_CODE")
   cClsOrg.FUND_ACC_CODE = gSaSc.SASDGetValue(rcode, "FUND_ACC_CODE")
   
   mskOrgCode.tag = SASDGetValue(gSaSc, rcode, "ORG_ID")
   
   GetOrg_Acc = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "getOrg_Acc")
   Err.Raise gErrhandler.LastErrNo, "getOrg_Acc", gErrhandler.LastErrMsg
End Function

Public Function GetOrgById(ByRef cClsOrg As clsOrg, ByVal pOrgID As String, Optional ByVal sSearchOptions As Enum_GetOrgOptions = ALL_ORG, Optional showErrMsg As Boolean = True) As Boolean
On Error GoTo errHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim rowCount As Long
   Dim sData As String
   Dim sSrhOption As String
   Dim lngSRetCode As Long
   
   GetOrgById = False

   If pOrgID = "" Then
      MsgBox GetMsg(Missing_Data, "รหัสอ้างอิงหน่วยงาน"), vbExclamation, MSG_TITLE_EXCLAMATION
      GoTo BEFORE_EXIT
   End If
   
   pSASD = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", pOrgID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "OUTPUT_OPTION", "G") Then GoTo BEFORE_EXIT
   
   Select Case sSearchOptions
      Case ONLY_CENTER_ORG
         sSrhOption = WHERE_ONLY_CENTER_ORG
      Case ONLY_NOT_CENTER_ORG
         sSrhOption = WHERE_ONLY_NOT_CENTER_ORG
      Case ALL_ORG
         sSrhOption = WHERE_ALL_ORG
   End Select
   
   If Not SASDAddVar(gSaSc, pSASD, "SRH_OPTION", sSrhOption) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A1_LstOrg", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   If showErrMsg Then
      If Not SASDShow_Return_Get(gSaSc, rcode, lngSRetCode, , , "รหัสอ้างอิงหน่วยงาน") Then GoTo BEFORE_EXIT
   Else
      If SASDGetValue(gSaSc, rcode, ret_code) <> "0" Then GoTo BEFORE_EXIT
   End If
         
   Set cClsOrg = New clsOrg
   
   cClsOrg.ORG_FULLCODE = Format_Org(gSaSc.SASDGetValue(rcode, "ORG_FULLCODE"))
   cClsOrg.ORG_TASK_NAME = gSaSc.SASDGetValue(rcode, "ORG_TASK_NAME")
   cClsOrg.org_name = gSaSc.SASDGetValue(rcode, "ORG_NAME")
   cClsOrg.org_id = gSaSc.SASDGetValue(rcode, "ORG_ID")
   cClsOrg.Org_Center = gSaSc.SASDGetValue(rcode, "ORG_CENTER")
   cClsOrg.ORG_TASK = gSaSc.SASDGetValue(rcode, "ORG_TASK")
   cClsOrg.Org_Level = gSaSc.SASDGetValue(rcode, "ORG_LEVEL")
   cClsOrg.ADDR_NO = gSaSc.SASDGetValue(rcode, "ADDR_NO")
   cClsOrg.ADDR_MOO = gSaSc.SASDGetValue(rcode, "ADDR_MOO")
   cClsOrg.ADDR_BUILDING = gSaSc.SASDGetValue(rcode, "ADDR_BUILDING")
   cClsOrg.ADDR_ROAD = gSaSc.SASDGetValue(rcode, "ADDR_ROAD")
   cClsOrg.ADDR_TUMBON = gSaSc.SASDGetValue(rcode, "ADDR_TUMBON")
   cClsOrg.ADDR_AMPHUR = gSaSc.SASDGetValue(rcode, "ADDR_AMPHUR")
   cClsOrg.PRV_NAME = gSaSc.SASDGetValue(rcode, "PRV_NAME")
   cClsOrg.PRV_CODE = gSaSc.SASDGetValue(rcode, "PRV_CODE")
   cClsOrg.ADDR_POSTCODE = gSaSc.SASDGetValue(rcode, "ADDR_POSTCODE")
   cClsOrg.TEL = gSaSc.SASDGetValue(rcode, "TEL")
   cClsOrg.fax = gSaSc.SASDGetValue(rcode, "FAX")
   cClsOrg.FINANCE_PLACE = gSaSc.SASDGetValue(rcode, "FINANCE_PLACE")
   cClsOrg.AREA_CODE = gSaSc.SASDGetValue(rcode, "AREA_CODE")
   cClsOrg.fund_code = gSaSc.SASDGetValue(rcode, "FUND_CODE")
   cClsOrg.FUND_ORG_CODE = gSaSc.SASDGetValue(rcode, "FUND_ORG_CODE")
   cClsOrg.FUND_ACC_CODE = gSaSc.SASDGetValue(rcode, "FUND_ACC_CODE")
   
   GetOrgById = True
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetOrgById")
   Err.Raise gErrhandler.LastErrNo, "GetOrgById", gErrhandler.LastErrMsg
End Function


Public Function LoadGfmis(ByRef gfmisCode As String, ByRef txtMsgDetail As String, _
                               ByRef outCode As String, ByRef outName As String, ByRef outId As String) As Boolean
On Error GoTo errHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim blnEOF As Boolean

   LoadGfmis = False

   
   pSASD = gSaSc.SASDAlloc
   If Trim$(gfmisCode) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, " รหัส GFMIS"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "GFMIS_ACC_CODE", gfmisCode) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, "A5_GetGFMISAccLookup", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode, , , , txtMsgDetail) Then GoTo BEFORE_EXIT

   outName = SASDGetValue(gSaSc, rcode, "GFMIS_ACC_NAME")
   outId = SASDGetValue(gSaSc, rcode, "GFMIS_ACC_ID")
   outCode = SASDGetValue(gSaSc, rcode, "GFMIS_ACC_CODE")
   
   LoadGfmis = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
errHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadGfmis")
   Err.Raise gErrhandler.LastErrNo, "LoadGfmis", gErrhandler.LastErrMsg
End Function

Public Function GetAccountLookup(inBGYear As String, inAccCode As String, ByRef outAccId As String, ByRef outAccCode As String, ByRef outAccName As String, Optional Caption As String = "รหัสบัญชี", Optional srhFlag As String = "", Optional sOrgId As String = "", Optional sOrgCenter As String = "") As Boolean
On Error GoTo errHandle


   Dim pSASD As Long
   Dim rcode As Long
   Dim rowCount As Long
   Dim i As Long
   Dim pCode As String
   Dim useOrgId As String
   Dim useOrgCenter As String
   
   If sOrgId <> "" Then
      useOrgId = sOrgId
   Else
      useOrgId = gUser.org_id
   End If
   
   If sOrgCenter <> "" Then
      useOrgCenter = sOrgCenter
   Else
      useOrgCenter = gUser.Org_Center
   End If
         
   GetAccountLookup = False
   
   If Trim$(inAccCode) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "รหัสบัญชี"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(inAccCode)) > 20 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "รหัสบัญชี", " [ไม่เกิน 20 ตัวอักษร]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   
   If Not SASDAddVar(gSaSc, pSASD, "SRH_FLAG", srhFlag) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", inBGYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", useOrgId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CENTER", useOrgCenter) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "ACC_CODE", inAccCode) Then GoTo BEFORE_EXIT
   If Not modUtil.CallService(gSaSc, "A5_GetAccountLookup", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode, , , , Caption) Then GoTo BEFORE_EXIT

   outAccId = SASDGetValue(gSaSc, rcode, "ACC_ID")
   outAccCode = SASDGetValue(gSaSc, rcode, "ACC_CODE")
   outAccName = SASDGetValue(gSaSc, rcode, "ACC_NAME")
      
   GetAccountLookup = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
errHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetAccountLookup")
   Err.Raise gErrhandler.LastErrNo, "GetAccountLookup", gErrhandler.LastErrMsg
End Function

Public Function OnCmdOrgClick(mskOrg As MaskEdBox, txtOrgName As SmartTextBox, _
                              Optional cClsOrg As clsOrg = Nothing, _
                              Optional sSearchOptions As Enum_GetOrgOptions = ALL_ORG) As Boolean
On Error GoTo errHandle
Dim sSrhOption As String
   Dim frm As frmACCL002
   Set frm = New frmACCL002
   
OnCmdOrgClick = False
   
   Select Case sSearchOptions
      Case ONLY_CENTER_ORG
         sSrhOption = WHERE_ONLY_CENTER_ORG
      Case ONLY_NOT_CENTER_ORG
         sSrhOption = WHERE_ONLY_NOT_CENTER_ORG
      Case ALL_ORG
         sSrhOption = WHERE_ALL_ORG
      Case ORG_POLL
         sSrhOption = WHERE_ORG_POLL
   End Select
   
   frm.SearchOptions = sSrhOption  'IIf(sSearchOptions = "", WHERE_ALL_ORG, sSearchOptions)
   
   Load frm
   frm.Show vbModal
   
   If frm.Cancel Then GoTo BEFORE_EXIT
   
   mskOrg.Text = frm.gORG_CODE
   mskOrg.tag = frm.gORG_ID
   txtOrgName.Text = frm.gORG_NAME
   If Not cClsOrg Is Nothing Then Set cClsOrg = frm.CLS_ORG
  
OnCmdOrgClick = True
  
BEFORE_EXIT:
   Unload frm
   Exit Function
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OnCmdOrgClick")
   Err.Raise gErrhandler.LastErrNo, "OnCmdOrgClick", gErrhandler.LastErrMsg
End Function

Public Function OnCmdOfficeMatClick(txtOfficeMatCode As control, _
                        Optional txtOfficeMatName As control = Nothing, _
                        Optional ByVal pStatus As String = "", _
                        Optional clsOM As clsOfficeMat = Nothing, _
                        Optional GetOnlyMatCode As Boolean) As Boolean
On Error GoTo errHandle
   
   Dim frmOM As frmACCL004
   
   OnCmdOfficeMatClick = False
   
   Set frmOM = New frmACCL004
   frmOM.P_STATUS = pStatus
   Load frmOM
   frmOM.Show vbModal
   
   If Not frmOM.P_SELECTED Then
      GoTo BEFORE_EXIT
   End If
   
   txtOfficeMatCode.Text = frmOM.P_OFFICE_MAT_CODE
   txtOfficeMatCode.id = frmOM.P_OFFICE_MAT_ID

   If Not GetOnlyMatCode Then
      If Not GetOfficeMat(txtOfficeMatCode, txtOfficeMatName, clsOM) Then GoTo BEFORE_EXIT
   End If
   
   OnCmdOfficeMatClick = True
   
BEFORE_EXIT:
   If Not frmOM Is Nothing Then Set frmOM = Nothing
   Exit Function
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OnCmdOfficeMatClick")
   Err.Raise gErrhandler.LastErrNo, "OnCmdOfficeMatClick", gErrhandler.LastErrMsg
End Function

Public Function GetOfficeMat(txtOfficeMatCode As control, _
                                          Optional txtOfficeMatName As control = Nothing, _
                                          Optional clsOM As clsOfficeMat = Nothing) As Boolean
On Error GoTo errHandle
   
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim strOrgID As String
   Dim strOfficeMatCode As String
   Dim strOfficeMatID As String
   Dim strStatus As String
   
   Dim colOM As Collection
   Dim clsOffMat As clsOfficeMat
   Dim i As Integer
   Dim rowCount As Integer
   Dim cls As clsPipeData
   
   Dim frmOM As frmACCL004
   
   GetOfficeMat = False
   
   strServiceName = "E10_GetInvOfficeMat"

   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   strOrgID = gUser.org_id
   strOfficeMatCode = txtOfficeMatCode.Text
   strOfficeMatID = txtOfficeMatCode.id
   strStatus = FLAG_Y
   
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", strOrgID) Then
      GoTo BEFORE_EXIT
   End If
   If strOfficeMatID <> "" Then
      If Not SASDAddVar(gSaSc, lngSin, "OFFICE_MAT_ID", strOfficeMatID) Then
         GoTo BEFORE_EXIT
      End If
   Else
      If Not SASDAddVar(gSaSc, lngSin, "OFFICE_MAT_CODE", strOfficeMatCode) Then
         GoTo BEFORE_EXIT
      End If
   End If
   If Not SASDAddVar(gSaSc, lngSin, "STATUS", strStatus) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
      
   If Not SASDShow_Return_Get(gSaSc, lngSout, lngRetCode, strRetMsg) Then
      GoTo BEFORE_EXIT
   End If
   
   rowCount = val(SASDGetValue(gSaSc, lngSout, row_count))
   
   Set colOM = New Collection
   Set cls = New clsPipeData
   
   With cls
      Call .init(gSaSc, columnpipe, rowCount, Enum_OffMatInvData.C_COUNT, lngSout)
      
      Call .SetValue(Enum_OffMatInvData.C_OFFICE_MAT_ID, "OFFICE_MAT_ID")
      Call .SetValue(Enum_OffMatInvData.C_OFFICE_MAT_CODE, "OFFICE_MAT_CODE")
      Call .SetValue(Enum_OffMatInvData.C_OFFICE_MAT_NAME, "OFFICE_MAT_NAME")
      Call .SetValue(Enum_OffMatInvData.C_OFFICE_MAT_TYPE_ID, "OFFICE_MAT_TYPE_ID")
      Call .SetValue(Enum_OffMatInvData.C_OFFICE_MAT_TYPE_CODE, "OFFICE_MAT_TYPE_CODE")
      Call .SetValue(Enum_OffMatInvData.C_OFFICE_MAT_TYPE_NAME, "OFFICE_MAT_TYPE_NAME")
      Call .SetValue(Enum_OffMatInvData.C_UNIT_ID, "UNIT_ID")
      Call .SetValue(Enum_OffMatInvData.C_UNIT_CODE, "UNIT_CODE")
      Call .SetValue(Enum_OffMatInvData.C_UNIT_SHORT_NAME, "UNIT_SHORT_NAME")
      Call .SetValue(Enum_OffMatInvData.C_UNIT_NAME, "UNIT_NAME")
      Call .SetValue(Enum_OffMatInvData.C_OFFICE_MAT_MAKE_ID, "OFFICE_MAT_MAKE_ID")
      Call .SetValue(Enum_OffMatInvData.C_OFFICE_MAT_MAKE_CODE, "OFFICE_MAT_MAKE_CODE")
      Call .SetValue(Enum_OffMatInvData.C_OFFICE_MAT_MAKE_NAME, "OFFICE_MAT_MAKE_NAME")
      Call .SetValue(Enum_OffMatInvData.C_OFFICE_MAT_SIZE, "OFFICE_MAT_SIZE")
      Call .SetValue(Enum_OffMatInvData.C_UPPER_LIMIT, "UPPER_LIMIT")
      Call .SetValue(Enum_OffMatInvData.C_LOWER_LIMIT, "LOWER_LIMIT")
      Call .SetValue(Enum_OffMatInvData.C_REMARK, "REMARK")
      Call .SetValue(Enum_OffMatInvData.C_STATUS, "STATUS")
      Call .SetValue(Enum_OffMatInvData.C_WARE_HOUSE, "WARE_HOUSE")
      Call .SetValue(Enum_OffMatInvData.C_LAST_JOURNAL, "LAST_JOURNAL")
      Call .SetValue(Enum_OffMatInvData.C_BAL_FORWARD, "BAL_FORWARD")
      Call .SetValue(Enum_OffMatInvData.C_AVAILABLE_STOCK, "AVAILABLE_STOCK")
      Call .SetValue(Enum_OffMatInvData.C_TOTAL_STOCK, "TOTAL_STOCK")
      Call .SetValue(Enum_OffMatInvData.C_IN_OUT_STOCK, "IN_OUT_STOCK")
      Call .SetValue(Enum_OffMatInvData.C_NONE_IN_OUT_STOCK, "NONE_IN_OUT_STOCK")
      Call .SetValue(Enum_OffMatInvData.C_INV_REMARK, "INV_REMARK")
      Call .SetValue(Enum_OffMatInvData.C_INV_STATUS, "INV_STATUS")
      Call .SetValue(Enum_OffMatInvData.C_CREATE_USER, "CREATE_USER")
      Call .SetValue(Enum_OffMatInvData.C_CREATE_DATETIME, "CREATE_DATETIME")
      Call .SetValue(Enum_OffMatInvData.C_UPDATE_USER, "UPDATE_USER")
      Call .SetValue(Enum_OffMatInvData.C_UPDATE_DATETIME, "UPDATE_DATETIME")
      
      For i = 0 To rowCount - 1
         Set clsOffMat = New clsOfficeMat
         
         clsOffMat.P_OFFICE_MAT_ID = .GetValue(Enum_OffMatInvData.C_OFFICE_MAT_ID)
         clsOffMat.P_OFFICE_MAT_CODE = .GetValue(Enum_OffMatInvData.C_OFFICE_MAT_CODE)
         clsOffMat.P_OFFICE_MAT_NAME = .GetValue(Enum_OffMatInvData.C_OFFICE_MAT_NAME)
         clsOffMat.P_OFFICE_MAT_TYPE_ID = .GetValue(Enum_OffMatInvData.C_OFFICE_MAT_TYPE_ID)
         clsOffMat.P_OFFICE_MAT_TYPE_CODE = .GetValue(Enum_OffMatInvData.C_OFFICE_MAT_TYPE_CODE)
         clsOffMat.P_OFFICE_MAT_TYPE_NAME = .GetValue(Enum_OffMatInvData.C_OFFICE_MAT_TYPE_NAME)
         clsOffMat.p_unit_id = .GetValue(Enum_OffMatInvData.C_UNIT_ID)
         clsOffMat.p_unit_code = .GetValue(Enum_OffMatInvData.C_UNIT_CODE)
         clsOffMat.P_UNIT_SHORT_NAME = .GetValue(Enum_OffMatInvData.C_UNIT_SHORT_NAME)
         clsOffMat.p_unit_name = .GetValue(Enum_OffMatInvData.C_UNIT_NAME)
         clsOffMat.P_OFFICE_MAT_MAKE_ID = .GetValue(Enum_OffMatInvData.C_OFFICE_MAT_MAKE_ID)
         clsOffMat.P_OFFICE_MAT_MAKE_CODE = .GetValue(Enum_OffMatInvData.C_OFFICE_MAT_MAKE_CODE)
         clsOffMat.P_OFFICE_MAT_MAKE_NAME = .GetValue(Enum_OffMatInvData.C_OFFICE_MAT_MAKE_NAME)
         clsOffMat.P_OFFICE_MAT_SIZE = .GetValue(Enum_OffMatInvData.C_OFFICE_MAT_SIZE)
         clsOffMat.P_UPPER_LIMIT = .GetValue(Enum_OffMatInvData.C_UPPER_LIMIT)
         clsOffMat.P_LOWER_LIMIT = .GetValue(Enum_OffMatInvData.C_LOWER_LIMIT)
         clsOffMat.P_REMARK = .GetValue(Enum_OffMatInvData.C_REMARK)
         clsOffMat.P_STATUS = .GetValue(Enum_OffMatInvData.C_STATUS)
         clsOffMat.P_WARE_HOUSE = .GetValue(Enum_OffMatInvData.C_WARE_HOUSE)
         clsOffMat.P_LAST_JOURNAL = .GetValue(Enum_OffMatInvData.C_LAST_JOURNAL)
         clsOffMat.P_BAL_FORWARD = .GetValue(Enum_OffMatInvData.C_BAL_FORWARD)
         clsOffMat.P_AVAILABLE_STOCK = .GetValue(Enum_OffMatInvData.C_AVAILABLE_STOCK)
         clsOffMat.P_TOTAL_STOCK = .GetValue(Enum_OffMatInvData.C_TOTAL_STOCK)
         clsOffMat.P_IN_OUT_STOCK = .GetValue(Enum_OffMatInvData.C_IN_OUT_STOCK)
         clsOffMat.P_NONE_IN_OUT_STOCK = .GetValue(Enum_OffMatInvData.C_NONE_IN_OUT_STOCK)
         clsOffMat.P_INV_REMARK = .GetValue(Enum_OffMatInvData.C_INV_REMARK)
         clsOffMat.P_INV_STATUS = .GetValue(Enum_OffMatInvData.C_INV_STATUS)
         clsOffMat.P_CREATE_USER = .GetValue(Enum_OffMatInvData.C_CREATE_USER)
         clsOffMat.P_CREATE_DATETIME = .GetValue(Enum_OffMatInvData.C_CREATE_DATETIME)
         clsOffMat.P_UPDATE_USER = .GetValue(Enum_OffMatInvData.C_UPDATE_USER)
         clsOffMat.P_UPDATE_DATETIME = .GetValue(Enum_OffMatInvData.C_UPDATE_DATETIME)

         colOM.Add clsOffMat
      Next i
   End With
   
   If colOM.count > 1 Then
      Set frmOM = New frmACCL004
      
      frmOM.ShowDataFromColClsOM = True
      frmOM.ColOfClsOM = colOM
      Load frmOM
      Call CenterForm(frmOM)
      frmOM.Show vbModal
      
      If Not frmOM.P_SELECTED Then
         GoTo BEFORE_EXIT
      End If
      
      Set clsOM = frmOM.P_CLS_OFFICE_MAT
      
      txtOfficeMatCode.Text = clsOM.P_OFFICE_MAT_CODE
      txtOfficeMatCode.id = clsOM.P_OFFICE_MAT_ID
      txtOfficeMatCode.tag = clsOM.P_OFFICE_MAT_ID
      
      If Not txtOfficeMatName Is Nothing Then
         txtOfficeMatName.Text = clsOM.P_OFFICE_MAT_NAME
      End If
   ElseIf colOM.count = 1 Then
      If Not clsOM Is Nothing Then
         Set clsOM = colOM.Item(1)
      End If
      
      txtOfficeMatCode.Text = clsOM.P_OFFICE_MAT_CODE
      txtOfficeMatCode.id = clsOM.P_OFFICE_MAT_ID
      txtOfficeMatCode.tag = clsOM.P_OFFICE_MAT_ID
      
      If Not txtOfficeMatName Is Nothing Then
         txtOfficeMatName.Text = clsOM.P_OFFICE_MAT_NAME
      End If
   Else
      txtOfficeMatCode.Text = ""
      txtOfficeMatCode.id = ""
      txtOfficeMatCode.tag = ""
      
      If Not txtOfficeMatName Is Nothing Then
         txtOfficeMatName.Text = ""
      End If
   End If
   
   GetOfficeMat = True
   
BEFORE_EXIT:
   If Not cls Is Nothing Then Set cls = Nothing
   If Not clsOffMat Is Nothing Then Set clsOffMat = Nothing
   If Not colOM Is Nothing Then Set colOM = Nothing
   If Not frmOM Is Nothing Then Set frmOM = Nothing
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
errHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetOfficeMat")
   Err.Raise gErrhandler.LastErrNo, "GetOfficeMat", gErrhandler.LastErrMsg
End Function

Public Function GetOfficeMatMake(txtOfficeMatMakeCode As control, txtOfficeMatMakeName As control) As Boolean
On Error GoTo errHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim sServiceName As String
   
   GetOfficeMatMake = False

   sServiceName = "E10_GetOfficeMatMake"

   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, lngSin, "OFFICE_MAT_MAKE_CODE", txtOfficeMatMakeCode.Text) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, lngSout) Then GoTo BEFORE_EXIT
   
   txtOfficeMatMakeCode.Text = SASDGetValue(gSaSc, lngSout, "OFFICE_MAT_MAKE_CODE")
   txtOfficeMatMakeCode.id = SASDGetValue(gSaSc, lngSout, "OFFICE_MAT_MAKE_ID")
   txtOfficeMatMakeName.Text = SASDGetValue(gSaSc, lngSout, "OFFICE_MAT_MAKE_NAME")

   GetOfficeMatMake = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
errHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetOfficeMatMake")
   Err.Raise gErrhandler.LastErrNo, "GetOfficeMatMake", gErrhandler.LastErrMsg
End Function

Public Function OnCmdSupplierClick(ByVal pOrgID As String, _
                        ByRef txtSupplierCode As control, _
                        ByRef txtSupplierName As control, _
                        Optional clsSupp As clsSupplier = Nothing) As Boolean
On Error GoTo errHandle
   
   Dim frmSupp As frmACCL005
   
   OnCmdSupplierClick = False
   
   Set frmSupp = New frmACCL005
   frmSupp.P_ORG_ID = pOrgID
   Load frmSupp
   frmSupp.Show vbModal
   
   If Not frmSupp.P_SELECTED Then
      GoTo BEFORE_EXIT
   End If
   
   txtSupplierCode.Text = frmSupp.P_SUPPLIER_CODE
   txtSupplierCode.tag = frmSupp.P_SUPPLIER_ID
   txtSupplierCode.id = frmSupp.P_SUPPLIER_ID
   txtSupplierName.Text = frmSupp.P_SUPPLIER_NAME
   
   If Not clsSupp Is Nothing Then
      Set clsSupp = frmSupp.P_CLS_SUPPLIER
   End If
   
   OnCmdSupplierClick = True
   
BEFORE_EXIT:
   If Not frmSupp Is Nothing Then Unload frmSupp: Set frmSupp = Nothing
   Exit Function
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OnCmdSupplierClick")
   Err.Raise gErrhandler.LastErrNo, "OnCmdSupplierClick", gErrhandler.LastErrMsg
End Function

Public Function GetSupplier(ByVal pOrgID As String, _
                                             ByRef txtSupplierCode As control, _
                                             ByRef txtSupplierName As control, _
                                             Optional ByRef clsSupp As clsSupplier = Nothing) As Boolean
On Error GoTo errHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim strOrgID As String
   Dim strSupplierCode As String
   
   GetSupplier = False

   strServiceName = "A1_LstSupplier"

   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   
   strOrgID = pOrgID
   strSupplierCode = txtSupplierCode.Text
   
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", strOrgID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "SUPPLIER_CODE", strSupplierCode) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_Get(gSaSc, lngSout, lngRetCode, strRetMsg, True, "ผู้จำหน่าย") Then
      GoTo BEFORE_EXIT
   End If
   
   txtSupplierCode.Text = GetDataSinglePipe(SASDGetValue(gSaSc, lngSout, "SUPPLIER_CODE"))
   txtSupplierCode.id = GetDataSinglePipe(SASDGetValue(gSaSc, lngSout, "SUPPLIER_ID"))
   txtSupplierCode.tag = GetDataSinglePipe(SASDGetValue(gSaSc, lngSout, "SUPPLIER_ID"))
   txtSupplierName.Text = GetDataSinglePipe(SASDGetValue(gSaSc, lngSout, "SUPPLIER_NAME"))
   
   If Not clsSupp Is Nothing Then
      Set clsSupp = New clsSupplier
      
      clsSupp.P_SUPPLIER_ID = GetDataSinglePipe(SASDGetValue(gSaSc, lngSout, "SUPPLIER_ID"))
      clsSupp.P_SUPPLIER_CODE = GetDataSinglePipe(SASDGetValue(gSaSc, lngSout, "SUPPLIER_CODE"))
      clsSupp.P_SUPPLIER_NAME = GetDataSinglePipe(SASDGetValue(gSaSc, lngSout, "SUPPLIER_NAME"))
      clsSupp.P_ADDRESS = GetDataSinglePipe(SASDGetValue(gSaSc, lngSout, "ADDRESS"))
      clsSupp.P_PROVINCE_ID = GetDataSinglePipe(SASDGetValue(gSaSc, lngSout, "PRV_ID"))
      clsSupp.P_PROVINCE_NAME = GetDataSinglePipe(SASDGetValue(gSaSc, lngSout, "PRV_NAME"))
      clsSupp.P_POST_CODE = GetDataSinglePipe(SASDGetValue(gSaSc, lngSout, "POST_CODE"))
      clsSupp.P_PHONE = GetDataSinglePipe(SASDGetValue(gSaSc, lngSout, "PHONE"))
      clsSupp.P_FAX = GetDataSinglePipe(SASDGetValue(gSaSc, lngSout, "FAX"))
      clsSupp.P_REMARK = GetDataSinglePipe(SASDGetValue(gSaSc, lngSout, "REMARK"))
      clsSupp.P_STATUS = GetDataSinglePipe(SASDGetValue(gSaSc, lngSout, "STATUS"))
      
      clsSupp.P_GFMIS_BOOK_NAME = GetDataSinglePipe(SASDGetValue(gSaSc, lngSout, "BOOK_NAME"))
      clsSupp.P_GFMIS_BOOK_NO = GetDataSinglePipe(SASDGetValue(gSaSc, lngSout, "BOOK_NO"))
      clsSupp.P_GFMIS_BANK_NAME = GetDataSinglePipe(SASDGetValue(gSaSc, lngSout, "BANK_NAME"))
   End If

   GetSupplier = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
errHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetOfficeMatMake")
   Err.Raise gErrhandler.LastErrNo, "GetOfficeMatMake", gErrhandler.LastErrMsg
End Function

Public Function GetRevenueType(inBudgetYear As String, inTypeCode As String, outTypeName As String, outTypeId As String, Optional outAccId As String = "")
On Error GoTo errHandle
   
   Dim pSASD As Long
   Dim rcode As Long
   Dim rowCount As Long
   Dim i As Long
   Dim pCode As String
         
   GetRevenueType = False
   
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
     
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", inBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REVENUE_TYPE_CODE", inTypeCode) Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSaSc, "A5_GetRevenueTypeLookUp", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   outTypeId = SASDGetValue(gSaSc, rcode, "REVENUE_TYPE_ID")
   outTypeName = SASDGetValue(gSaSc, rcode, "REVENUE_TYPE_NAME")
   outAccId = SASDGetValue(gSaSc, rcode, "ACC_ID")
      
   GetRevenueType = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
errHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetRevenueType")
   Err.Raise gErrhandler.LastErrNo, "GetRevenueType", gErrhandler.LastErrMsg
End Function

Public Function OnCmdEqTypeClick(pProductType As Enum_EqProductType, _
                        txtEqTypeCode As control, _
                        Optional txtEqTypeName As control = Nothing, _
                        Optional ByVal pUseFlag As String = "", _
                        Optional cls As clsEqType = Nothing) As Boolean
On Error GoTo errHandle
   
   Dim frm As frmACCL007
   
   OnCmdEqTypeClick = False
   
   Set frm = New frmACCL007
   frm.P_PRODUCT_TYPE = pProductType
   frm.P_USE_FLAG = pUseFlag
   Load frm
   frm.Show vbModal
   
   If Not frm.P_IS_SELECTED Then
      GoTo BEFORE_EXIT
   End If
   
   txtEqTypeCode.Text = frm.P_CLS.P_EQ_TYPE_CODE
   txtEqTypeCode.id = frm.P_CLS.P_EQ_TYPE_ID
   
   If Not txtEqTypeName Is Nothing Then
      txtEqTypeName.Text = frm.P_CLS.P_EQ_TYPE_NAME
   End If
   
   OnCmdEqTypeClick = True
   
BEFORE_EXIT:
   If Not frm Is Nothing Then Set frm = Nothing
   Exit Function
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OnCmdEqTypeClick")
   Err.Raise gErrhandler.LastErrNo, "OnCmdEqTypeClick", gErrhandler.LastErrMsg
End Function

Public Function GetEqType(productType As Enum_EqProductType, _
                                                         txtEqTypeCode As control, _
                                                         Optional txtEqTypeName As control = Nothing, _
                                                         Optional clsET As clsEqType = Nothing) As Boolean
On Error GoTo errHandle
   
   Dim lngSin As Long
   Dim lngSout As Long
   Dim rowCount As Long
   Dim pData() As String
   Dim sServiceName As String
   Dim i As Long
   Dim cls As clsPipeData
   
   Dim sName As String
   Dim sEqTypeCode As String
   Dim sUseFlag As String
   
   GetEqType = False
   
   sEqTypeCode = Trim(txtEqTypeCode.Text)
   sUseFlag = FLAG_Y
   
   Select Case productType
      Case Enum_EqProductType.OFFICE
         sServiceName = "A4_LstOffEqType"
         sName = "OFF_EQ_TYPE_CODE"
         
      Case Enum_EqProductType.SURVEY
         sServiceName = "A4_LstSurveyType"
         sName = "SURVEY_TYPE_CODE"
         
      Case Else
         Call MsgBox(GetMsg(Missing_Data, "Product Type"), vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
   End Select
   
   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, sName, sEqTypeCode) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "USE_FLAG", sUseFlag) Then GoTo BEFORE_EXIT
   
   
   If Not modUtil.CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, lngSout) Then GoTo BEFORE_EXIT
   
   rowCount = val(SASDGetValue(gSaSc, lngSout, "ROW_COUNT"))
   
   Set cls = New clsPipeData
   If Not cls.init(gSaSc, columnpipe, rowCount, GCOL_EQ_TYPE.C_COUNT, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   Select Case productType
      Case Enum_EqProductType.OFFICE
         Call cls.SetValue(GCOL_EQ_TYPE.C_EQ_TYPE_ID, "OFF_EQ_TYPE_ID")
         Call cls.SetValue(GCOL_EQ_TYPE.C_EQ_TYPE_CODE, "OFF_EQ_TYPE_CODE")
         Call cls.SetValue(GCOL_EQ_TYPE.C_EQ_TYPE_NAME, "OFF_EQ_TYPE_NAME")
         
      Case Enum_EqProductType.SURVEY
         Call cls.SetValue(GCOL_EQ_TYPE.C_EQ_TYPE_ID, "SURVEY_TYPE_ID")
         Call cls.SetValue(GCOL_EQ_TYPE.C_EQ_TYPE_CODE, "SURVEY_TYPE_CODE")
         Call cls.SetValue(GCOL_EQ_TYPE.C_EQ_TYPE_NAME, "SURVEY_TYPE_NAME")
         
   End Select
   
   Call cls.SetValue(GCOL_EQ_TYPE.C_REMARK, "REMARK")
   Call cls.SetValue(GCOL_EQ_TYPE.C_USE_FLAG, "USE_FLAG")
   Call cls.SetValue(GCOL_EQ_TYPE.C_CREATE_USER, "CREATE_USER")
   Call cls.SetValue(GCOL_EQ_TYPE.C_CREATE_DATETIME, "CREATE_DATETIME")
   Call cls.SetValue(GCOL_EQ_TYPE.C_UPDATE_USER, "UPDATE_USER")
   Call cls.SetValue(GCOL_EQ_TYPE.C_UPDATE_DATETIME, "UPDATE_DATETIME")
   
   Set clsET = New clsEqType
   
   clsET.P_EQ_TYPE_ID = cls.GetValue(GCOL_EQ_TYPE.C_EQ_TYPE_ID)
   clsET.P_EQ_TYPE_CODE = cls.GetValue(GCOL_EQ_TYPE.C_EQ_TYPE_CODE)
   clsET.P_EQ_TYPE_NAME = cls.GetValue(GCOL_EQ_TYPE.C_EQ_TYPE_NAME)
   clsET.P_REMARK = cls.GetValue(GCOL_EQ_TYPE.C_REMARK)
   clsET.P_USE_FLAG = cls.GetValue(GCOL_EQ_TYPE.C_USE_FLAG)
   clsET.P_CREATE_USER = cls.GetValue(GCOL_EQ_TYPE.C_CREATE_USER)
   clsET.P_CREATE_DATETIME = cls.GetValue(GCOL_EQ_TYPE.C_CREATE_DATETIME)
   clsET.P_UPDATE_USER = cls.GetValue(GCOL_EQ_TYPE.C_UPDATE_USER)
   clsET.P_UPDATE_DATETIME = cls.GetValue(GCOL_EQ_TYPE.C_UPDATE_DATETIME)
   
   txtEqTypeCode.Text = clsET.P_EQ_TYPE_CODE
   txtEqTypeCode.id = clsET.P_EQ_TYPE_ID
   txtEqTypeName.Text = clsET.P_EQ_TYPE_NAME
   
   GetEqType = True
   
BEFORE_EXIT:
   If Not cls Is Nothing Then Set cls = Nothing
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
errHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetEqType")
   Err.Raise gErrhandler.LastErrNo, "GetEqType", gErrhandler.LastErrMsg
End Function

Public Sub LoadP2PicCalen(ByRef cmdCalen1 As CommandButton, Optional cmdCalen2 As CommandButton = Nothing _
                                                          , Optional cmdCalen3 As CommandButton = Nothing)
On Error GoTo errHandle

   cmdCalen1.Picture = LoadResPicture("CALENDAR", 0)
   
   If Not cmdCalen2 Is Nothing Then
      cmdCalen2.Picture = LoadResPicture("CALENDAR", 0)
   End If
   
   If Not cmdCalen3 Is Nothing Then
      cmdCalen3.Picture = LoadResPicture("CALENDAR", 0)
   End If
   
BEFORE_EXIT:
   Exit Sub
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadPicCalen")
   Err.Raise gErrhandler.LastErrNo, "LoadPicCalen", gErrhandler.LastErrMsg
End Sub
Public Function GetCboRenterTypeCode(cboRenterType As ComboBox) As String
   Select Case cboRenterType.listindex
      Case 0: GetCboRenterTypeCode = RENTER_TYPE_CODE_A
      Case 1: GetCboRenterTypeCode = RENTER_TYPE_CODE_B
      Case 2: GetCboRenterTypeCode = RENTER_TYPE_CODE_C
      Case 3: GetCboRenterTypeCode = RENTER_TYPE_CODE_D
   End Select
   

End Function

Public Function E2_GetRenter(ByRef txtRenterCode As control, ByRef txtRenterName As control, cboRenterType As ComboBox, Optional bShowDataNotfount As Boolean = True) As Boolean
On Error GoTo errHandle
Dim pSASD_In As Long
Dim pSASD_Out As Long
Dim renterTitleName As String
Dim renterFirstName As String
Dim renterLastName As String
Dim sRenterType As String
Dim sRenterCode As String
   pSASD_In = gSaSc.SASDAlloc
   
   
   sRenterType = GetCboRenterTypeCode(cboRenterType)
   sRenterCode = txtRenterCode.Text
   If Not SASDClear(gSaSc, pSASD_In) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD_In, "SERVICE_OPTION", "1") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD_In, "RENTER_TYPE", sRenterType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD_In, "RENTER_CODE", sRenterCode) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "E2_GetRenter", pSASD_In, pSASD_Out, CALL_SERVICE_TIMEOUT_TRANSECTION, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, pSASD_Out, , , bShowDataNotfount) Then GoTo BEFORE_EXIT
   
   txtRenterCode.Text = SASDGetValue(gSaSc, pSASD_Out, "RENTER_CODE")
   txtRenterCode.tag = SASDGetValue(gSaSc, pSASD_Out, "RENTER_ID")
   renterTitleName = SASDGetValue(gSaSc, pSASD_Out, "RENTER_TITLE_NAME")
   renterFirstName = SASDGetValue(gSaSc, pSASD_Out, "RENTER_FIRST_NAME")
   renterLastName = SASDGetValue(gSaSc, pSASD_Out, "RENTER_LAST_NAME")
   txtRenterName.Text = renterTitleName & renterFirstName & " " & renterLastName
   txtRenterName.tag = SASDGetValue(gSaSc, pSASD_Out, "RENTER_TYPE")
   
   E2_GetRenter = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD_In, pSASD_Out)
   Exit Function
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "E2_GetRenter")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace Then
      MsgBox gErrhandler.ErrorStack
   End If
   Resume BEFORE_EXIT
End Function
Public Function Format_RenterName(pTitleName As String, pFirstName As String, pLastName As String) As String
On Error GoTo errHandle

   Format_RenterName = pTitleName & pFirstName & IIf(pLastName <> "", " " & pLastName, "")
   
BEFORE_EXIT:
   Exit Function
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Format_RenterName")
   Err.Raise gErrhandler.LastErrNo, "Format_renterName", gErrhandler.LastErrMsg
End Function
Public Function AccGetRenter(cboRenterType As ComboBox, ByRef txtRenterCode As control, ByRef txtRenterName As control, mCls As clsRenter) As Boolean
On Error GoTo errHandle
Dim pSASD_In As Long
Dim pSASD_Out As Long
Dim renterTitleName As String
Dim renterFirstName As String
Dim renterLastName As String
Dim sRenterType As String
Dim sRenterCode As String
Dim rcode As Long

   pSASD_In = gSaSc.SASDAlloc
   sRenterType = GetCboRenterTypeCode(cboRenterType)

   sRenterCode = txtRenterCode.Text
   If Not AccValidate_Lengh(sRenterCode, "รหัสผู้เช่า", 5, 5, True) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDClear(gSaSc, pSASD_In) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD_In, "RENTER_TYPE", sRenterType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD_In, "RENTER_CODE", sRenterCode) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD_In, "LST_OPTION", "2") Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A2_LstRenter", pSASD_In, pSASD_Out, CALL_SERVICE_TIMEOUT_TRANSECTION, Load_Data_Fail) Then GoTo BEFORE_EXIT
   Call SASDShow_Return_Get(gSaSc, pSASD_Out, , , False)
   
   rcode = SASDGetValue(gSaSc, pSASD_Out, ret_code)
   
   If rcode = RET_DATA_NOT_FOUND Then
      MsgBox "ไม่พบข้อมูลผู้เช่า", vbExclamation, MSG_TITLE_EXCLAMATION
      GoTo BEFORE_EXIT
   ElseIf rcode <> RET_OK Then
      GoTo BEFORE_EXIT
   End If
   
   Set mCls = New clsRenter
   
   txtRenterCode.Text = SASDGetValue(gSaSc, pSASD_Out, "RENTER_CODE")
   txtRenterCode.tag = SASDGetValue(gSaSc, pSASD_Out, "RENTER_ID")
   mCls.sRenterCode = SASDGetValue(gSaSc, pSASD_Out, "RENTER_CODE")
   mCls.sRenterID = SASDGetValue(gSaSc, pSASD_Out, "RENTER_ID")

   mCls.sRenterTitleName = SASDGetValue(gSaSc, pSASD_Out, "RENTER_TITLE_NAME")
   mCls.sRenterFirstName = SASDGetValue(gSaSc, pSASD_Out, "RENTER_FIRST_NAME")
   mCls.sRenterLastName = SASDGetValue(gSaSc, pSASD_Out, "RENTER_LAST_NAME")
   mCls.sRenterName = mCls.gRenterTitleName & mCls.gRenterFirstName & " " & mCls.gRenterLastName
   txtRenterName.Text = SASDGetValue(gSaSc, pSASD_Out, "RENTER_NAME")
   txtRenterName.tag = SASDGetValue(gSaSc, pSASD_Out, "RENTER_TYPE")
   mCls.sRenterType = SASDGetValue(gSaSc, pSASD_Out, "RENTER_TYPE")

   mCls.sRenterTaxId = SASDGetValue(gSaSc, pSASD_Out, "RENTER_TAX_ID")
   mCls.sRenterTel = SASDGetValue(gSaSc, pSASD_Out, "RENTER_TEL")
   mCls.sRenterAddr = SASDGetValue(gSaSc, pSASD_Out, "RENTER_ADDR")
   mCls.sRenterFax = SASDGetValue(gSaSc, pSASD_Out, "RENTER_FAX")

Dim ctl As control
  
   AccGetRenter = True
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD_In, pSASD_Out)

   Exit Function
errHandle:
   Call CallSASDFree(gSaSc, pSASD_In, pSASD_Out)
   Call gErrhandler.LogError(MODULE_NAME, "AccGetRenter")
   Err.Raise gErrhandler.LastErrNo, "AccGetRenter", gErrhandler.LastErrMsg
End Function

Public Function OnCmdRenterClick(txtRenterCode As control, txtRenterName As control, cboRenterType As ComboBox, Optional mCls As clsRenter = Nothing)
On Error GoTo errHandle
Dim k As Long
Dim frm As frmACCL003
Dim sRenterType As String
Dim sRenterID As String
Dim sRenterName As String
Dim sRenterCode As String


   Set frm = New frmACCL003
   frm.LOCK_CBO = True
   frm.RENTER_TYPE = GetRenterTypeCode(cboRenterType.Text)
   Load frm
   frm.Show vbModal
   If frm.Cancel Then GoTo BEFORE_EXIT
   Set mCls = frm.pRenterData
   sRenterType = frm.RENTER_TYPE
   sRenterID = frm.RENTER_ID
   sRenterCode = frm.RENTER_CODE
   sRenterName = frm.RENTER_TITLE_NAME & " " & frm.RENTER_FIRST_NAME & " " & frm.RENTER_LAST_NAME
   
   k = -1
   Select Case sRenterType
      Case RENTER_TYPE_CODE_A: k = 0
      Case RENTER_TYPE_CODE_B: k = 1
      Case RENTER_TYPE_CODE_C: k = 2
      Case RENTER_TYPE_CODE_D: k = 3
   End Select
   cboRenterType.listindex = k
   
   txtRenterCode.Text = sRenterCode
   txtRenterCode.tag = sRenterID
   txtRenterName.Text = sRenterName
BEFORE_EXIT:
   Exit Function
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OnCmdRenterClick")
   Err.Raise gErrhandler.LastErrNo, "OnCmdRenterClick", gErrhandler.LastErrMsg
End Function

Public Function A4_GetUnit(ByVal inUnitCode As String, ByVal inUnitName As String, ByVal inUnitShortName As String _
               , Optional ByRef outUnitID As String, Optional ByRef outUnitCode As String _
               , Optional ByRef outUnitName As String, Optional ByRef outUnitShortName As String _
            ) As Boolean
On Error GoTo errHandle
Dim pSASD As Long
Dim rcode As Long
Dim sServiceName As String
Dim i As Integer
Dim rowCount As Integer
Dim cls As clsPipeData

A4_GetUnit = False

   sServiceName = "A4_LstUnit"

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", "1") Then GoTo BEFORE_EXIT
   
   If inUnitCode = "" And inUnitName = "" And inUnitShortName = "" Then
      GoTo BEFORE_EXIT
   End If

   If Not inUnitCode = "" Then
      If Not SASDAddVar(gSaSc, pSASD, "UNIT_CODE", inUnitCode) Then GoTo BEFORE_EXIT
   End If
   
   If Not inUnitName = "" Then
      If Not SASDAddVar(gSaSc, pSASD, "UNIT_NAME", inUnitName) Then GoTo BEFORE_EXIT
   End If
   
   If Not inUnitShortName = "" Then
      If Not SASDAddVar(gSaSc, pSASD, "UNIT_SHORT_NAME", inUnitShortName) Then GoTo BEFORE_EXIT
   End If
   
   If Not modUtil.CallService(gSaSc, sServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   rowCount = val(SASDGetValue(gSaSc, rcode, "ROW_COUNT"))
   
   Set cls = New clsPipeData
   
   With cls
   
      Call .init(gSaSc, columnpipe, rowCount, UNITCOL.C_COUNT, rcode)
      
      Call .SetValue(UNITCOL.C_ID, "UNIT_ID")
      Call .SetValue(UNITCOL.C_CODE, "UNIT_CODE")
      Call .SetValue(UNITCOL.C_NAME, "UNIT_NAME")
      Call .SetValue(UNITCOL.C_SHORT_NAME, "UNIT_SHORT_NAME")
      
      outUnitID = .GetValue(UNITCOL.C_ID)
      outUnitCode = .GetValue(UNITCOL.C_CODE)
      outUnitName = .GetValue(UNITCOL.C_NAME)
      outUnitShortName = .GetValue(UNITCOL.C_SHORT_NAME)
   
   End With
   
A4_GetUnit = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
errHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetUnit")
   Err.Raise gErrhandler.LastErrNo, "GetUnit", gErrhandler.LastErrMsg
End Function


Public Function OnCmdDohNOClick(mskDohNo As MaskEdBox) As Boolean
On Error GoTo errHandle
'
'   Set frm = New frmEMSS128_3
'
'   frm.gFlagCheckboxInGrid = False
'
'   Load frm
'   frm.Show vbModal
'   If frm.SelectCancel Then GoTo BEFORE_EXIT
'

   
   OnCmdDohNOClick = True
BEFORE_EXIT:
   Exit Function
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OnCmdDohNOClick")
   Err.Raise gErrhandler.LastErrNo, "OnCmdDohNOClick", gErrhandler.LastErrMsg
End Function

Public Function GetDOH_Acc(mskDohNo As MaskEdBox) As Boolean
On Error GoTo errHandle
Dim pSASD As Long
Dim rcode As Long
Dim budgetEqType As String

GetDOH_Acc = False
   

   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not Validate_MskMachine(mskDohNo, True) Then
      GoTo BEFORE_EXIT
   End If
      
   budgetEqType = "F"
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", budgetEqType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOH_NO", Format_Machine(mskDohNo.Text, False, budgetEqType)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.org_id) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "E1_GetEqStatus", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   If Not SASDShow_Return_Get(gSaSc, rcode, , , , "รหัสเครื่องจักรกล") Then GoTo BEFORE_EXIT

   mskDohNo.tag = Replace(gSaSc.SASDGetValue(rcode, "DOH_ID"), "|", "")
   
GetDOH_Acc = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
errHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetDOH_Acc")
   Err.Raise gErrhandler.LastErrNo, "GetDOH_Acc", gErrhandler.LastErrMsg
End Function
