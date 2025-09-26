VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ClsRptEMSF802"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Implements clsReport
Private Const MODULE_NAME As String = "ClsRptEMSF802"
Private Const REPORT_NAME As String = "รายงานการตรวจสภาพเครื่องจักรกล เพื่อจำหน่าย"
Private Const REPORT_NAME2 As String = "ค่าเครื่องจักรกล ของกรมทางหลวง"

Private WithEvents mVSP As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mParam As New Collection
Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean
Private mdteNow As Date
Private mCArrReportN As CgrdArray
Private mCArrReportL1 As CgrdArray 'array for level 1

Private mCol() As Long
Private mBudgetEquipTypeDesc  As String
Private mLastYofPage As Double 'Y position after print record each page
Private mStartYofRect As Double 'Y position of draw Recttangle
Private mStartYofHeader As Double
Private mStartYofHeader2 As Double
Private mStartYofIndex As Double
Private mStartYofPrintDetail As Double
Private mPrintColumn As Long ' current print column
Private mblPrintBottomLine As Boolean
Private mblPrintLeftRightLine As Boolean

Private Const MAX_LEVEL1 = 12

Private Const CONST_FORMAT_COL1 = "^!3|<!11|^!3|^!3|^3 |<11 |^3 |^3 |^3 |<10 |^3 |^3 |^3 |<10 |^3 |^3 |^3 |<13 |^3 |^3" & VSP_NEW_LINE '20 cols
Private Const CONST_FORMAT_COL2 = "^3 |<11 |^3 |^3 |^!3|<!11|^!3|^!3|^3 |<10 |^3 |^3 |^3 |<10 |^3 |^3 |^3 |<13 |^3 |^3" & VSP_NEW_LINE '20 cols
Private Const CONST_FORMAT_COL3 = "^3 |<11 |^3 |^3 |^3 |<11 |^3 |^3 |^!3|<!10|^!3|^!3|^3 |<10 |^3 |^3 |^3 |<13 |^3 |^3" & VSP_NEW_LINE '20 cols
Private Const CONST_FORMAT_COL4 = "^3 |<11 |^3 |^3 |^3 |<11 |^3 |^3 |^3 |<10 |^3 |^3 |^!3|<!10|^!3|^!3|^3 |<13 |^3 |^3" & VSP_NEW_LINE '20 cols
Private Const CONST_FORMAT_COL5 = "^3 |<11 |^3 |^3 |^3 |<11 |^3 |^3 |^3 |<10 |^3 |^3 |^3 |<10 |^3 |^3 |^!3|<!13|^!3|^!3" & VSP_NEW_LINE '20 cols

Private mBorderWidth As Double
Private mBorderHeight As Double

Private mPic_width As String
Private mPic_height As String

Private mLineDiff As Double

'/* variable for service E8_GetJN2 return

Private mJN2_ID As String
Private mJN1_D_ID As String
Private mBUDGET_YEAR As String
Private mDOC_NO_JN1 As String
Private mOrg_ID As String
Private mDoc_Date As String
Private mDOH_NO As String
Private mDoh_Name As String
Private mEQ_MAKE_NAME As String
Private mEQ_MODEL_NAME As String
Private mMETER As String
Private mFLAG_METER_DAMAGE As String
Private mENGINE_NUM As String
Private mCHASSIS_NUM As String
Private mORG_ID_OPERATE As String
Private mORG_CODE_OPERATE As String
Private mDRIVER_NAME As String
Private mEQ_IND_ID As String
Private mSUM_AMOUNT As String
Private mFLAG_CAN_OPERATE As String
Private mOPERATE_STOP_DATE As String
Private mFLAG_CAN_REPAIR As String
Private mREPAIR_DATE As String
Private mORG_ID_REPAIR As String
Private mORG_CODE_REPAIR As String
Private mPURCHASE_YEAR As String
Private mIND_PURCHASE_YEAR As String
Private mIND_CURR_YEAR As String
Private mPURCHASE_AMOUNT As String
Private mDEFINE_WORK_YEAR As String
Private mREAL_LIFE As String
Private mVALUE_RUIN As String
Private mVALUE_CURRENT As String
Private mDEPRECIATION_YEAR As String
Private mDEPRECIATION_TOTAL As String
Private mVALUE_FINANCE_MINISRY As String
Private mVALUE_MACHINE As String
Private mVALUE_MAC_UNDER As String
Private mVALUE_BODY As String
Private mVALUE_TOOL_OTHER As String
Private mREMARK_OTHER As String
Private mVALUE_OTHER As String
Private mEQUIP_VALUE As String
Private mFLAG_DISPOSAL As String
Private mCOMMITTEE_OPINION As String
Private mEQ_IND_DATE As String
Private mCOMMITTEE_NAME1 As String
Private mCOMMITTEE_NAME2 As String
Private mCOMMITTEE_NAME3 As String
Private mIMAGE_ID As String
Private mIMAGE_TYPE As String
Private mFLAG_OFFICER_DISPOSAL As String
Private mREASON_DISPOSAL_NAME As String
Private mOFFICER_OPINION As String
Private mPRE_OFFICER_NAME As String
Private mPRE_OFFICER_DATE As String
Private mPRE_CREATE_USER As String
Private mPRE_CREATE_DATETIME As String
Private mFLAG_APPROVE As String
Private mAPPROVE_DATE As String
Private mAPP_CREATE_USER As String
Private mAPP_CREATE_DATETIME As String
Private mCREATE_USER As String
Private mCREATE_DATETIME As String
Private mUPDATE_USER As String
Private mUPDATE_DATETIME As String

Private mPOSITION1 As String
Private mPOSITION2 As String
Private mPOSITION3 As String

Private Const CONST_N_COLCOUNT = 10
Private Const CONST_N_EQ_SYSTEM_ID = 0
Private Const CONST_N_EQ_SYSTEM_LEVEL = 1
Private Const CONST_N_REF_EQ_SYSTEM_ID = 2
Private Const CONST_N_EQ_SYSTEM_CODE = 3
Private Const CONST_N_EQ_SYSTEM_NAME = 4
Private Const CONST_N_EQ_IND_ID = 5
Private Const CONST_N_REPAIR_TYPE_ID = 6
Private Const CONST_N_REPAIR_TYPE_CODE = 7
Private Const CONST_N_REPAIR_TYPE_NAME = 8
Private Const CONST_N_AMOUNT = 9

'/* EQ_SYSTEM_LEVEL=1 */
Private Const CONST_L1_COLCOUNT = 3
Private Const CONST_L1_EQ_SYSTEM_CODE = 0
Private Const CONST_L1_EQ_SYSTEM_NAME = 1
Private Const CONST_L1_AMOUNT = 2


Private Sub Class_Initialize()
On Error GoTo ErrHandle
   
   mblnPrintHeader = True
   mblnNewPage = True
   mdteNow = Now
   
   Set mCArrReportN = New CgrdArray
   Set mCArrReportL1 = New CgrdArray
   mCArrReportN.init (CONST_N_COLCOUNT)
   mCArrReportL1.init (CONST_L1_COLCOUNT)
   
   mBudgetEquipTypeDesc = GetBudgetEquiptTypeDesc(gCurrBudgetEquipType)
   
   mStartYofIndex = 11162.4    '(font 12=10992) (font 11=11162.4)
   
   mBorderWidth = 1440 * 5.35
   mBorderHeight = 1440 * 2.1 '1440 * 2.33
   
   mLineDiff = 312   '(font 12=333.6) (font 11=312)
   
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Class_Initialize")
   Err.Raise gErrhandler.LastErrNo, "Class_Initialize", gErrhandler.LastErrMsg
End Sub

Private Sub Class_Terminate()
On Error GoTo ErrHandle

   Call ClearParam
   Set mCArrReportN = Nothing
   Set mCArrReportL1 = Nothing
   Exit Sub
   
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "Class_Terminate")
    Err.Raise gErrhandler.LastErrNo, "Class_Terminate", gErrhandler.LastErrMsg
End Sub


Private Property Set clsReport_VSPrinter(RHS As SVSP)
On Error GoTo ErrHandle
   Set mVSP = RHS
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropSet_clsReport_VSPrinter")
   Err.Raise gErrhandler.LastErrNo, "PropSet_clsReport_VSPrinter", gErrhandler.LastErrMsg
End Property

Private Property Let clsReport_CGridArrayIndex(RHS As Long)

End Property

Private Property Set clsReport_CGridArray(RHS As CgrdArray)
End Property

Private Sub clsReport_AddParam(ByVal Item As Variant, ByVal Key As String)
On Error GoTo ErrHandle
    Call mParam.Add(Item, Key)
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "clsReport_AddParam")
    Err.Raise gErrhandler.LastErrNo, "clsReport_AddParam", gErrhandler.LastErrMsg
End Sub

Private Sub clsReport_ClearParam()
On Error GoTo ErrHandle
    Call ClearParam
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "clsReport_ClearParam")
    Err.Raise gErrhandler.LastErrNo, "clsReport_ClearParam", gErrhandler.LastErrMsg
End Sub

Private Function clsReport_ExcelPrint(ErrCode As Long) As Boolean
End Function

Private Function clsReport_Previews(ErrCode As Long) As Boolean
On Error GoTo ErrHandle
   If mVSP Is Nothing Then Exit Function
   clsReport_Previews = Previews(ErrCode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Previews")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Previews", gErrhandler.LastErrMsg

End Function

Private Function clsReport_Prints(ErrCode As Long) As Boolean
On Error GoTo ErrHandle
   If mVSP Is Nothing Then Exit Function
   clsReport_Prints = Prints(ErrCode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Prints")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Prints", gErrhandler.LastErrMsg

End Function






Private Function Previews(ErrCode As Long) As Boolean
On Error GoTo ErrHandle
   Previews = Operate(True, ErrCode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Previews")
   Err.Raise gErrhandler.LastErrNo, "Previews", gErrhandler.LastErrMsg
End Function

Private Function Prints(ErrCode As Long) As Boolean
On Error GoTo ErrHandle
   Prints = Operate(False, ErrCode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Prints")
   Err.Raise gErrhandler.LastErrNo, "Prints", gErrhandler.LastErrMsg

End Function

Private Function GetData(ErrCode As Long) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim i As Long
Dim pDataN() As String
Dim pDataL1() As String
Dim strTemp As String
Dim pData() As String
Dim pData2() As String
Dim sMsgThai As String

   GetData = False
   
   pSASD = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", mParam("SERVICE_OPTION")) Then GoTo BEFORE_EXIT
   
   If mParam("SERVICE_OPTION") = "S" Then
      If Not SASDAddVar(gSaSc, pSASD, "JN2_ID", mParam("JN2_ID_DOC_NO")) Then GoTo BEFORE_EXIT
   Else
      If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "DOC_NO", mParam("JN2_ID_DOC_NO")) Then GoTo BEFORE_EXIT
      If Trim$(mParam("ORG_ID")) <> "" Then
         If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mParam("ORG_ID")) Then GoTo BEFORE_EXIT
      Else
         If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
      End If
   End If
   'If Not SASDAddVar(gSASc, pSASD, "DOH_NO", mParam("DOH_NO")) Then GoTo BEFORE_EXIT
'   If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT


'   rcode = gSASc.CallService("E8_GetJN2", pSASD, CALL_SERVICE_TIMEOUT)
   If Not modUtil.CallService(gSaSc, "E8_GetJN2", pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT
   If rcode <= 0 Then
      Call GetResMsg(ERR_CODE_LOAD_FAIL, , "E8_GetJN2" & " " & gSaSc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
      Call EndProgram
      GoTo BEFORE_EXIT
   End If
   
   sMsgThai = gSaSc.SASDGetValue(rcode, "RET_MSG_TH")
   strTemp = gSaSc.SASDGetValue(rcode, "RET_CODE")
   If val(strTemp) = RET_DATA_NOT_FOUND Then
      ErrCode = ERR_CODE_NO_DATA
      If Len(sMsgThai) = 0 Then
         Call GetResMsg(0, GetMsg(No_Data_Found, "เลขที่ จน.2"), , vbInformation, MSG_TITLE_INFORMATION)
      Else
         Call MsgBox(sMsgThai, vbExclamation)
      End If
      GoTo BEFORE_EXIT
   ElseIf val(strTemp) >= RET_INVALID_NOT_NULL Then
      strTemp = gSaSc.SASDGetValue(rcode, "RET_MSG")
      Call GetResMsg(ERR_CODE_LOAD_FAIL, , strTemp, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If
   
   mJN2_ID = SASDGetValue(gSaSc, rcode, "JN2_ID")
   mJN1_D_ID = SASDGetValue(gSaSc, rcode, "JN1_D_ID")
   mDOC_NO_JN1 = SASDGetValue(gSaSc, rcode, "DOC_NO_JN1")
   mBUDGET_YEAR = SASDGetValue(gSaSc, rcode, "BUDGET_YEAR")
   mDoc_Date = UserDateToThai(SASDGetValue(gSaSc, rcode, "DOC_DATE"))
   
   mDOH_NO = Format_Machine(SASDGetValue(gSaSc, rcode, "DOH_NO"))
'   mDoh_Name = SASDGetValue(gSASc, rcode, "DOH_NAME")
   pData2() = Split(SASDGetValue(gSaSc, rcode, "DOH_NAME"), " ")
   If UBound(pData2()) > 0 Then
      mDoh_Name = pData2(0)
   End If
   
   
   pData() = Split(SASDGetValue(gSaSc, rcode, "EQ_MAKE_MODEL_NAME"), "/")
   If UBound(pData()) > 0 Then
      mEQ_MAKE_NAME = pData(0)
      mEQ_MODEL_NAME = pData(1)
   End If
   'mEQ_MAKE_MODEL_NAME = SASDGetValue(gSASc, rcode, "EQ_MAKE_MODEL_NAME")
   mMETER = SASDGetValue(gSaSc, rcode, "METER")
   mFLAG_METER_DAMAGE = SASDGetValue(gSaSc, rcode, "FLAG_METER_DAMAGE")
   
   mENGINE_NUM = SASDGetValue(gSaSc, rcode, "ENGINE_NUM")
   mCHASSIS_NUM = SASDGetValue(gSaSc, rcode, "CHASSIS_NUM")
   mORG_CODE_OPERATE = Format_OrgAddress(SASDGetValue(gSaSc, rcode, "ORG_CODE_OPERATE"))
   mORG_ID_OPERATE = SASDGetValue(gSaSc, rcode, "ORG_ID_OPERATE")
   mDRIVER_NAME = SASDGetValue(gSaSc, rcode, "DRIVER_NAME")
   mEQ_IND_ID = SASDGetValue(gSaSc, rcode, "EQ_IND_ID")
   mSUM_AMOUNT = Format_Number(SASDGetValue(gSaSc, rcode, "SUM_AMOUNT"), 2, True)
   mFLAG_CAN_OPERATE = SASDGetValue(gSaSc, rcode, "FLAG_CAN_OPERATE")
   mOPERATE_STOP_DATE = UserDateToThai(SASDGetValue(gSaSc, rcode, "OPERATE_STOP_DATE"), True)
   mFLAG_CAN_REPAIR = SASDGetValue(gSaSc, rcode, "FLAG_CAN_REPAIR")
   mREPAIR_DATE = UserDateToThai(SASDGetValue(gSaSc, rcode, "REPAIR_DATE"), True)
   mORG_CODE_REPAIR = Format_OrgAddress(SASDGetValue(gSaSc, rcode, "ORG_CODE_REPAIR"))
   mORG_ID_REPAIR = SASDGetValue(gSaSc, rcode, "ORG_ID_REPAIR")
   mPURCHASE_YEAR = SASDGetValue(gSaSc, rcode, "PURCHASE_YEAR")
   mIND_PURCHASE_YEAR = Format_Number(SASDGetValue(gSaSc, rcode, "IND_PURCHASE_YEAR"), 2, True)
   mIND_CURR_YEAR = Format_Number(SASDGetValue(gSaSc, rcode, "IND_CURR_YEAR"), 2, True)
   mPURCHASE_AMOUNT = Format_Number(SASDGetValue(gSaSc, rcode, "PURCHASE_AMOUNT"), 2)
   mDEFINE_WORK_YEAR = SASDGetValue(gSaSc, rcode, "DEFINE_WORK_YEAR")
   mREAL_LIFE = SASDGetValue(gSaSc, rcode, "REAL_LIFE")
   mVALUE_RUIN = Format_Number(SASDGetValue(gSaSc, rcode, "VALUE_RUIN"), 2)
   mVALUE_CURRENT = Format_Number(SASDGetValue(gSaSc, rcode, "VALUE_CURRENT"), 2)
   mDEPRECIATION_YEAR = Format_Number(SASDGetValue(gSaSc, rcode, "DEPRECIATION_YEAR"), 2)
   mDEPRECIATION_TOTAL = Format_Number(SASDGetValue(gSaSc, rcode, "DEPRECIATION_TOTAL"), 2)
   mVALUE_FINANCE_MINISRY = Format_Number(SASDGetValue(gSaSc, rcode, "VALUE_FINANCE_MINISTRY"), 2)
   mVALUE_MACHINE = Format_Number(SASDGetValue(gSaSc, rcode, "VALUE_MACHINE"), 2)
   mVALUE_MAC_UNDER = Format_Number(SASDGetValue(gSaSc, rcode, "VALUE_MAC_UNDER"), 2)
   mVALUE_BODY = Format_Number(SASDGetValue(gSaSc, rcode, "VALUE_BODY"), 2)
   mVALUE_TOOL_OTHER = Format_Number(SASDGetValue(gSaSc, rcode, "VALUE_TOOL_OTHER"), 2)
   
   
   mREMARK_OTHER = SASDGetValue(gSaSc, rcode, "REMARK_OTHER")
   mVALUE_OTHER = Format_Number(SASDGetValue(gSaSc, rcode, "VALUE_OTHER"), 2)
   mEQUIP_VALUE = Format_Number(SASDGetValue(gSaSc, rcode, "EQUIP_VALUE"), 2)
   mFLAG_DISPOSAL = SASDGetValue(gSaSc, rcode, "FLAG_DISPOSAL")
   
   mIMAGE_TYPE = SASDGetValue(gSaSc, rcode, "IMAGE_TYPE")
   mIMAGE_ID = SASDGetValue(gSaSc, rcode, "IMAGE_ID")
   mCOMMITTEE_OPINION = SASDGetValue(gSaSc, rcode, "COMMITTEE_OPINION")
   mEQ_IND_DATE = UserDateToThai(SASDGetValue(gSaSc, rcode, "EQ_IND_DATE"), True)
   mCOMMITTEE_NAME1 = SASDGetValue(gSaSc, rcode, "COMMITTEE_NAME1")
   mCOMMITTEE_NAME2 = SASDGetValue(gSaSc, rcode, "COMMITTEE_NAME2")
   mCOMMITTEE_NAME3 = SASDGetValue(gSaSc, rcode, "COMMITTEE_NAME3")
   mFLAG_OFFICER_DISPOSAL = SASDGetValue(gSaSc, rcode, "FLAG_OFFICER_DISPOSAL")
   
   
   mREASON_DISPOSAL_NAME = SASDGetValue(gSaSc, rcode, "REASON_DISPOSAL_NAME")
   mOFFICER_OPINION = SASDGetValue(gSaSc, rcode, "OFFICER_OPINION")
   mPRE_OFFICER_NAME = SASDGetValue(gSaSc, rcode, "PRE_OFFICER_NAME")
   mPRE_OFFICER_DATE = UserDateToThai(SASDGetValue(gSaSc, rcode, "PRE_OFFICER_DATE"))
   mPRE_CREATE_USER = SASDGetValue(gSaSc, rcode, "PRE_CREATE_USER")
   mPRE_CREATE_DATETIME = UserDateToThai(SASDGetValue(gSaSc, rcode, "PRE_CREATE_DATETIME"))
   mFLAG_APPROVE = SASDGetValue(gSaSc, rcode, "FLAG_APPROVE")
   
   
   mAPPROVE_DATE = UserDateToThai(SASDGetValue(gSaSc, rcode, "APPROVE_DATE"), True)
   mAPP_CREATE_USER = SASDGetValue(gSaSc, rcode, "APP_CREATE_USER")
   mAPP_CREATE_DATETIME = UserDateToThai(SASDGetValue(gSaSc, rcode, "APP_CREATE_DATETIME"))
   
   mCREATE_USER = SASDGetValue(gSaSc, rcode, "CREATE_USER")
   mCREATE_DATETIME = UserDateToThai(SASDGetValue(gSaSc, rcode, "CREATE_DATETIME"))
   mUPDATE_USER = SASDGetValue(gSaSc, rcode, "UPDATE_USER")
   mUPDATE_DATETIME = UserDateToThai(SASDGetValue(gSaSc, rcode, "UPDATE_DATETIME"))

   mPOSITION1 = Trim$(SASDGetValue(gSaSc, rcode, "POSITION1"))
   mPOSITION2 = Trim$(SASDGetValue(gSaSc, rcode, "POSITION2"))
   mPOSITION3 = Trim$(SASDGetValue(gSaSc, rcode, "POSITION3"))
   
   
   Rowcount = val(gSaSc.SASDGetValue(rcode, "ROW_COUNT"))

   ReDim pDataN(CONST_N_COLCOUNT - 1) As String
   ReDim pDataL1(CONST_L1_COLCOUNT - 1) As String

   For i = 0 To Rowcount - 1
      pDataN(CONST_N_EQ_SYSTEM_LEVEL) = SASDGetValue_Array(gSaSc, rcode, "EQ_SYSTEM_LEVEL", i)
      pDataN(CONST_N_REF_EQ_SYSTEM_ID) = SASDGetValue_Array(gSaSc, rcode, "REF_EQ_SYSTEM_ID", i)
      pDataN(CONST_N_EQ_SYSTEM_ID) = SASDGetValue_Array(gSaSc, rcode, "EQ_SYSTEM_ID", i)
      pDataN(CONST_N_EQ_SYSTEM_CODE) = SASDGetValue_Array(gSaSc, rcode, "EQ_SYSTEM_CODE", i)
      pDataN(CONST_N_EQ_SYSTEM_NAME) = SASDGetValue_Array(gSaSc, rcode, "EQ_SYSTEM_NAME", i)
      pDataN(CONST_N_REPAIR_TYPE_ID) = SASDGetValue_Array(gSaSc, rcode, "REPAIR_TYPE_ID", i)
      pDataN(CONST_N_REPAIR_TYPE_CODE) = SASDGetValue_Array(gSaSc, rcode, "REPAIR_TYPE_CODE", i)
      pDataN(CONST_N_REPAIR_TYPE_NAME) = SASDGetValue_Array(gSaSc, rcode, "REPAIR_TYPE_NAME", i)
      pDataN(CONST_N_EQ_IND_ID) = SASDGetValue_Array(gSaSc, rcode, "EQ_IND_D_ID", i)
      pDataN(CONST_N_AMOUNT) = SASDGetValue_Array(gSaSc, rcode, "AMOUNT", i)
      
      If pDataN(CONST_N_EQ_IND_ID) = "-1" Then
         pDataN(CONST_N_EQ_IND_ID) = ""
      End If
      
      mCArrReportN.Add pDataN
      
      If pDataN(CONST_N_EQ_SYSTEM_LEVEL) = "1" Then
         pDataL1(CONST_L1_EQ_SYSTEM_CODE) = SASDGetValue_Array(gSaSc, rcode, "EQ_SYSTEM_CODE", i)
         pDataL1(CONST_L1_EQ_SYSTEM_NAME) = SASDGetValue_Array(gSaSc, rcode, "EQ_SYSTEM_NAME", i)
         pDataL1(CONST_L1_AMOUNT) = SASDGetValue_Array(gSaSc, rcode, "AMOUNT", i)
         mCArrReportL1.Add pDataL1
      End If
   Next
   
   
   
   
   GetData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   Err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Function

Private Sub CheckNewColumn(ByVal strprint As String)
On Error GoTo ErrHandle
Dim strFormat As String
Dim tmpFormat As String
Dim blnFBold As Boolean
Dim lngFSize As Long
Dim tblBorder As TableBorderSettings

With mVSP

      lngFSize = .FontSize
      blnFBold = .FontBold
      tblBorder = .TableBorder
      
      .FontSize = 11

      If mPrintColumn = 1 Then
         strFormat = CONST_FORMAT_COL1
         strprint = strprint & String$(16, "|") & VSP_NEW_LINE
         
      ElseIf mPrintColumn = 2 Then
         strFormat = CONST_FORMAT_COL2
         strprint = String$(4, "|") & strprint & String$(12, "|") & VSP_NEW_LINE
         
      ElseIf mPrintColumn = 3 Then
         strFormat = CONST_FORMAT_COL3
         strprint = String$(8, "|") & strprint & String$(8, "|") & VSP_NEW_LINE
         
      ElseIf mPrintColumn = 4 Then
         strFormat = CONST_FORMAT_COL4
         strprint = String$(12, "|") & strprint & String$(4, "|") & VSP_NEW_LINE
         
      ElseIf mPrintColumn = 5 Then
         strFormat = CONST_FORMAT_COL5
         strprint = String$(16, "|") & strprint & VSP_NEW_LINE
         
      End If
      
      tmpFormat = VSP_CalTable(strFormat, .PageWidth - .MarginLeft - .MarginRight, mCol, VSP_NEW_LINE)
      .CalcTable = tmpFormat & strprint

      If .currentY + .TextHei > mStartYofIndex Then 'check more than position of index
         mPrintColumn = mPrintColumn + 1
         .currentY = mStartYofPrintDetail 'new column
         If mPrintColumn > 5 Then
            .NewPage
            mPrintColumn = 1
         End If
      End If
      
      .FontSize = lngFSize
      .FontBold = blnFBold
      .TableBorder = tblBorder
      
End With
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckNewColumn")
   Err.Raise gErrhandler.LastErrNo, "CheckNewColumn", gErrhandler.LastErrMsg
End Sub


Private Sub PrintDataByColumn(i As Long, pFlagPrintAmountHeader As Boolean)
On Error GoTo ErrHandle
Dim strFormat As String
Dim strprint As String
Dim blnFBold As Boolean
Dim lngFSize As Long
Dim tblBorder As TableBorderSettings

With mVSP


      lngFSize = .FontSize
      blnFBold = .FontBold
      tblBorder = .TableBorder

   
   
      strprint = mCArrReportN(i, CONST_N_EQ_SYSTEM_CODE) & "|" & _
                 mCArrReportN(i, CONST_N_EQ_SYSTEM_NAME) & "|" & _
                 mCArrReportN(i, CONST_N_EQ_IND_ID) & "|" & _
                 mCArrReportN(i, CONST_N_REPAIR_TYPE_CODE)


      Call CheckNewColumn(strprint)
   
      If mPrintColumn = 1 Then
      
         
         strFormat = CONST_FORMAT_COL1
      
         strprint = mCArrReportN(i, CONST_N_EQ_SYSTEM_CODE) & "|" & _
               mCArrReportN(i, CONST_N_EQ_SYSTEM_NAME) & "|" & _
               mCArrReportN(i, CONST_N_EQ_IND_ID) & "|" & _
               mCArrReportN(i, CONST_N_REPAIR_TYPE_CODE) & "|" & _
                 "|" & _
                 "|" & _
                 "|" & _
                 "|" & _
                 "|" & _
                 "|" & _
                 "|" & _
                 "|" & _
                 "|" & _
                 "|" & _
                 "|" & _
                 "|" & _
                 "|" & _
                 "|" & _
                 "|" & _
                 VSP_NEW_LINE
         pFlagPrintAmountHeader = False
         
      ElseIf mPrintColumn = 2 Then
      
         
         strFormat = CONST_FORMAT_COL2
   
         strprint = "|" & _
                 "|" & _
                 "|" & _
                 "|" & _
               mCArrReportN(i, CONST_N_EQ_SYSTEM_CODE) & "|" & _
               mCArrReportN(i, CONST_N_EQ_SYSTEM_NAME) & "|" & _
               mCArrReportN(i, CONST_N_EQ_IND_ID) & "|" & _
               mCArrReportN(i, CONST_N_REPAIR_TYPE_CODE) & "|" & _
                 "|" & _
                 "|" & _
                 "|" & _
                 "|" & _
                 "|" & _
                 "|" & _
                 "|" & _
                 "|" & _
                 "|" & _
                 "|" & _
                 "|" & _
                 VSP_NEW_LINE
      ElseIf mPrintColumn = 3 Then
         
         
         strFormat = CONST_FORMAT_COL3
         strprint = "|" & _
                 "|" & _
                 "|" & _
                 "|" & _
                 "|" & _
                 "|" & _
                 "|" & _
                 "|" & _
               mCArrReportN(i, CONST_N_EQ_SYSTEM_CODE) & "|" & _
               mCArrReportN(i, CONST_N_EQ_SYSTEM_NAME) & "|" & _
               mCArrReportN(i, CONST_N_EQ_IND_ID) & "|" & _
               mCArrReportN(i, CONST_N_REPAIR_TYPE_CODE) & "|" & _
                 "|" & _
                 "|" & _
                 "|" & _
                 "|" & _
                 "|" & _
                 "|" & _
                 "|" & _
                 VSP_NEW_LINE
      ElseIf mPrintColumn = 4 Then
         
         
         strFormat = CONST_FORMAT_COL4
         strprint = "|" & _
                 "|" & _
                 "|" & _
                 "|" & _
                 "|" & _
                 "|" & _
                 "|" & _
                 "|" & _
                 "|" & _
                 "|" & _
                 "|" & _
                 "|" & _
               mCArrReportN(i, CONST_N_EQ_SYSTEM_CODE) & "|" & _
               mCArrReportN(i, CONST_N_EQ_SYSTEM_NAME) & "|" & _
               mCArrReportN(i, CONST_N_EQ_IND_ID) & "|" & _
               mCArrReportN(i, CONST_N_REPAIR_TYPE_CODE) & "|" & _
                "|" & _
                "|" & _
                "|" & _
                VSP_NEW_LINE
      ElseIf mPrintColumn = 5 Then
         If pFlagPrintAmountHeader = False Then
         
            .FontSize = 12
            
            .currentY = mStartYofHeader
            strFormat = "^78|^!3|^!13|^!3|^!3" & VSP_NEW_LINE '5 cols
            strprint = "||รายละเอียด|ดัชนีสภาพ|ประเภทการซ่อม" & VSP_NEW_LINE
            .StartTable
               Call .AddTable(strFormat, "", strprint, mCol, , , , , False)
               Call .TableCell(1, tcVertical, 1, 4)
               Call .TableCell(1, tcVertical, 1, 5)
            .EndTable
            pFlagPrintAmountHeader = True
         End If
         
         
         strFormat = CONST_FORMAT_COL5
         
         strprint = "|" & _
                 "|" & _
                 "|" & _
                 "|" & _
                 "|" & _
                 "|" & _
                 "|" & _
                 "|" & _
                 "|" & _
                 "|" & _
                 "|" & _
                 "|" & _
                 "|" & _
                 "|" & _
                 "|" & _
                 "|" & _
               mCArrReportN(i, CONST_N_EQ_SYSTEM_CODE) & "|" & _
               mCArrReportN(i, CONST_N_EQ_SYSTEM_NAME) & "|" & _
               mCArrReportN(i, CONST_N_EQ_IND_ID) & "|" & _
               mCArrReportN(i, CONST_N_REPAIR_TYPE_CODE) & VSP_NEW_LINE
      End If

      .FontSize = 11
      
      Call .AddTable(strFormat, "", strprint, mCol)
      
      mLastYofPage = .currentY
      
      If mPrintColumn = 1 Then
         Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 1, 4) 'bottom line of each record
      ElseIf mPrintColumn = 2 Then
         Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 5, 8) 'bottom line of each record
      ElseIf mPrintColumn = 3 Then
         Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 9, 12) 'bottom line of each record
      ElseIf mPrintColumn = 4 Then
         Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 13, 16) 'bottom line of each record
      ElseIf mPrintColumn = 5 Then
         Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 17, 20) 'bottom line of each record
      End If
   
   
      .FontSize = lngFSize
      .FontBold = blnFBold
      .TableBorder = tblBorder
   
End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckStartNewColumn")
   Err.Raise gErrhandler.LastErrNo, "CheckStartNewColumn", gErrhandler.LastErrMsg
End Sub




Private Function Get_Picture() As Boolean
On Error GoTo ErrHandle
Dim Smtis As clsSmtis
Dim sPathFile As String, sFileName As String
Dim FileID As Long
Dim RetPicWidth As String
Dim RetPicHeight As String

   Get_Picture = False
   Set Smtis = New clsSmtis
   If mIMAGE_TYPE <> "" And mIMAGE_ID <> "" Then
      sPathFile = gAppPathSmtis
      sFileName = Format_Machine(mDOH_NO, False) & "." & mIMAGE_TYPE
      FileID = mIMAGE_ID
      If Not Smtis.Connect(frmEMSS803.SmartTisC, gSmtisConnectType.EQUIP) Then GoTo BEFORE_EXIT
      If Not Smtis.RecvFile(frmEMSS803.SmartTisC, sPathFile, sFileName, FileID) Then GoTo BEFORE_EXIT
      mPic_width = VB.LoadPicture(sPathFile & sFileName).Width
      mPic_height = VB.LoadPicture(sPathFile & sFileName).Height

      Call PictureResize(mPic_height, mPic_width, mBorderHeight, mBorderWidth, RetPicHeight, RetPicWidth)

      mPic_height = RetPicHeight
      mPic_width = RetPicWidth
'
      Call Smtis.DisConnect(frmEMSS803.SmartTisC)
   End If



   Get_Picture = True

BEFORE_EXIT:
    If Not Smtis Is Nothing Then Set Smtis = Nothing
   Exit Function
ErrHandle:
    If Not Smtis Is Nothing Then Set Smtis = Nothing
   Call gErrhandler.LogError(MODULE_NAME, "Get_Picture")
   Err.Raise gErrhandler.LastErrNo, "Get_Picture", gErrhandler.LastErrMsg
End Function


Private Function Operate(blnPreview As Boolean, ErrCode As Long) As Boolean
On Error GoTo ErrHandle
Dim strFormat As String
Dim strprint As String
Dim i As Long
Dim page As Integer
Dim dblSumAmount As Double
Dim blPrintAmountHeader As Boolean 'flag for check print amount header
Dim StartYofMachineDetail As Double
Dim dblTotal As Double '2.1+...+2.4
Dim pic As IPictureDisp
Dim lastY As Double
Dim pStartYofTotal  As Double 'Y position of รวมค่าซ่อมทั้งสิ้น



   Operate = False
   
   If Not GetData(ErrCode) Then GoTo BEFORE_EXIT
   
   
With mVSP
   .Orientation = orLandscape
   .MarginLeft = 500 'G_MARGINLEFT
   .MarginRight = 500 'G_MARGINRIGHT
   .MarginTop = G_MARGINTOP
   .MarginBottom = 400 'G_MARGINBOTTOM - 350
   .newlineSymbol = VSP_NEW_LINE
   .TableSep = VSP_TABLE_SEP
   .StartDoc (True)


   .FontName = G_FONTNAMEDETAIL
   .FontSize = 12 'G_FONTSIZEDETAIL
   .FontBold = G_FONTBOLDDETAIL
   
   
   
   
   
   
   mPrintColumn = 1
   
   
   mblPrintLeftRightLine = True
   mblPrintBottomLine = True
   
   For i = 1 To mCArrReportN.ItemCount
   
      Call PrintDataByColumn(i, blPrintAmountHeader)
   
   Next i
   
   
   
   
   '           "20              |20              |19              |19              |22"
   strFormat = "^!3|<!11|^!3|^!3|^!3|<!11|^!3|^!3|^!3|<!10|^!3|^!3|^!3|<!10|^!3|^!3|^!3|<!13|^!3|^!3" & VSP_NEW_LINE '20 cols

   'Draw line column of last page
   If mPrintColumn = 1 Then
      For i = 1 To 5
         Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, i, mStartYofHeader, mStartYofIndex)
      Next i
   ElseIf mPrintColumn = 2 Then
      For i = 1 To 9
         Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, i, mStartYofHeader, mStartYofIndex)
      Next i
   ElseIf mPrintColumn = 3 Then
      For i = 1 To 13
         Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, i, mStartYofHeader, mStartYofIndex)
      Next i
   ElseIf mPrintColumn = 4 Then
      For i = 1 To 17
         Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, i, mStartYofHeader, mStartYofIndex)
      Next i
   ElseIf mPrintColumn = 5 Then
      For i = 1 To 21
         Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, i, mStartYofHeader, mStartYofIndex)
      Next i
   End If
   
   '/* ================ start Fix position ================= */
   If mPrintColumn = 5 Then
      Call .NewPage
   End If
   .currentY = mStartYofHeader
   
   .FontSize = 11
  
  '            "78 |22"
   strFormat = "^78|^!3|^!19" & VSP_NEW_LINE '3 cols
   strprint = "||ราคาประเมินการปรับซ่อม" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 3, 3)
   
   mStartYofHeader2 = .currentY
   
   '           "78 |22"
   strFormat = "^78|^!3|^!12|^!7" & VSP_NEW_LINE '4 cols
   strprint = "||ระบบ|จำนวนเงิน" & vbCrLf & " (บาท)" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
    
   .currentY = mStartYofPrintDetail
   
   Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 4, mStartYofHeader2, .currentY) 'this line protect space from head and data of Amount
   
   '           "78  |22"
   strFormat = "^!78|^!3|<!12|>!7" & VSP_NEW_LINE '4 cols
   For i = 1 To MAX_LEVEL1 'mCArrReportL1.ItemCount 'Fix 12 record
      strprint = "|" & _
           mCArrReportL1(i, CONST_L1_EQ_SYSTEM_CODE) & "|" & _
           mCArrReportL1(i, CONST_L1_EQ_SYSTEM_NAME) & "|" & _
           Format(mCArrReportL1(i, CONST_L1_AMOUNT), "#,##0.00") & VSP_NEW_LINE
'      CheckNewPage
      Call .AddTable(strFormat, "", strprint, mCol)
      dblSumAmount = dblSumAmount + val(Format(mCArrReportL1(i, CONST_L1_AMOUNT), "###0.00"))
      Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 2, 4) ' line split each L1
   Next i
   
   
   pStartYofTotal = mStartYofIndex - 2335.2
   
   '/* print empty 2 line
   If Format(.currentY + mLineDiff, "###0.00") <= Format(pStartYofTotal, "###0.00") Then
      strprint = "|||" & VSP_NEW_LINE
      Call .AddTable(strFormat, "", strprint, mCol)
      Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 2, 4)
   End If
   If Format(.currentY + mLineDiff, "###0.00") <= Format(pStartYofTotal, "###0.00") Then
      strprint = "|||" & VSP_NEW_LINE
      Call .AddTable(strFormat, "", strprint, mCol)
      Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 2, 4)
   End If
   '*/
   
   ' text Height of /* to  */   =2335.2
   '/*
   '           "^78|^!3|<!12|>!7;" '4 cols
   strFormat = "^!78|^!15    |>!7" & VSP_NEW_LINE '3 cols
   strprint = "|รวมค่าซ่อมทั้งสิ้น|" & mSUM_AMOUNT & VSP_NEW_LINE
   CheckNewPage
   Call .AddTable(strFormat, "", strprint, mCol)
   Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 2, 3)
   
   '           "^78|^!3|<!12 |>!7;" '4 cols
   strFormat = "<!78|<!15     |^!7" & VSP_NEW_LINE '3 cols
   strprint = "|สรุปดัชนีสภาพเครื่องจักร|" & mEQ_IND_ID & VSP_NEW_LINE
   CheckNewPage
   Call .AddTable(strFormat, "", strprint, mCol)
   Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 2, 3)
   
'               "^78|^!3|<!12|>!7;" '4 cols
   strFormat = "^!78|<15     |^!7" & VSP_NEW_LINE '3 cols
   
   strprint = "|สามารถปฏิบัติงาน" & "|" & ChangeFlagToString(mFLAG_CAN_OPERATE) & VSP_NEW_LINE
   CheckNewPage
   Call .AddTable(strFormat, "", strprint, mCol)
   Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 2, 3)
   
   strprint = "|หยุดปฏิบัติงานตั้งแต่" & "|" & mOPERATE_STOP_DATE & VSP_NEW_LINE
   CheckNewPage
   Call .AddTable(strFormat, "", strprint, mCol)
   Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 2, 3)
   
   strprint = "|สามารถซ่อมได้หรือไม่" & "|" & ChangeFlagToString(mFLAG_CAN_REPAIR) & VSP_NEW_LINE
   CheckNewPage
   Call .AddTable(strFormat, "", strprint, mCol)
   
   strprint = "|ควรซ่อมที่" & "|" & mORG_CODE_REPAIR & VSP_NEW_LINE
   CheckNewPage
   Call .AddTable(strFormat, "", strprint, mCol)
   Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 2, 3)

   strprint = "|ควรเตรียมการซ่อม" & "|" & mREPAIR_DATE & VSP_NEW_LINE
   CheckNewPage
   Call .AddTable(strFormat, "", strprint, mCol)
   Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 2, 3)
  '*/
  
  
   
  
'   '/* Print Machine detail
   '/* Column 1 */

   mblnPrintHeader = False
   mblnNewPage = False
   
   Call .NewPage

   mblPrintLeftRightLine = False
   mblPrintBottomLine = False

   .FontName = G_FONTNAMEDETAIL
   .FontSize = G_FONTSIZEDETAIL
   .FontBold = True 'G_FONTBOLDDETAIL

   lastY = .currentY
   
   .FontName = G_FONTNAMETOP
   .FontSize = G_FONTSIZETOP
   .FontBold = G_FONTBOLDTOP
   strFormat = "^49|1|>46|>4" & VSP_NEW_LINE
   strprint = "เครื่องจักรกลที่ควรจำหน่ายให้กรอกข้อมูล ข้อ 1-4 ด้วย" & "|||จน.2" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
   .currentY = lastY
   
  .FontName = G_FONTNAMEDETAIL
   .FontSize = G_FONTSIZEDETAIL
   .FontBold = True 'G_FONTBOLDDETAIL
   'strPrint = "||หน้าที่|" & .CurrentPage & ";"
   strprint = "|||" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   

   StartYofMachineDetail = .currentY

   strFormat = "<49|1|<50" & VSP_NEW_LINE
   strprint = "1. ราคาประเมินมูลค่าตามวิธีของกระทรวงการคลัง" & "||" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)

   .FontName = G_FONTNAMEDETAIL
   .FontSize = 12 'G_FONTSIZEDETAIL
   .FontBold = G_FONTBOLDDETAIL
   
   
   '           "1|<48                        |1|<50;"
   strFormat = "!1|^!4|^!11|^!10|^!7|^!6|^!10|1|<50" & VSP_NEW_LINE
   Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 2, 7) 'top line of header
   strprint = "|ปี พ.ศ.|ดัชนีราคาผู้บริโภค|ราคาซื้อได้มา|กำหนดอายุ|อายุใช้งาน|ค่าซาก" & "||" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)

   Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 3, 3)

   '           "!1|^!4|^!11   |^!10|^!7|^!6|^!10|1|<50;"
   strFormat = "!1|^!4|^!5|^!6|^!10|^!7|^!6|^!10|1|<50" & VSP_NEW_LINE
   strprint = "|ที่ซื้อ|ปีที่ซื้อ|ปีที่รายงาน|(บาท)|ใช้งาน(ปี)|จริง(ปี)|" & "||" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
   
   Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 2, 8) 'bottom line of header
   
   '           "1 |^4 |^11    |^10 |^7 |^6 |^10 |1|<50;"
   strFormat = "!1|^!4|>!5|>!6|>!10|^!7|^!6|>!10|1|<50" & VSP_NEW_LINE
   strprint = "|" & mPURCHASE_YEAR & "|" & mIND_PURCHASE_YEAR & "|" & mIND_CURR_YEAR & "|" & mPURCHASE_AMOUNT & "|" & mDEFINE_WORK_YEAR & "|" & mREAL_LIFE & "|" & mVALUE_RUIN & "||" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
   Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 2, 8) 'bottom line of data
   
   Call .AddTable("1|99" & VSP_NEW_LINE, "", "|" & VSP_NEW_LINE, mCol) 'line feed
   
   
   
   '           "1|^4|^11  |^10|^7|^6|^10|1|<50;"
   strFormat = "1|<16   |3|^26       |>3|1|<50" & VSP_NEW_LINE
   strprint = "|ราคาปัจจุบัน|=|ราคาซื้อ * ดัชนีราคาผู้บริโภคปีที่รายงาน|" & "||" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
   Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 4, 4) 'line div operator

   strprint = "|||ดัชนีราคาผู้บริโภคปีที่ซื้อ|" & "||" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
   strprint = "||=|" & mVALUE_CURRENT & "|บาท" & "||" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
   Call .AddTable("1|99" & VSP_NEW_LINE, "", "|" & VSP_NEW_LINE, mCol) 'line feed
   
   
   
   
   strprint = "|ค่าเสื่อมราคาในแต่ละปี|=|ราคาปัจจุบัน - ค่าซาก|" & "||" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
   Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 4, 4) 'line div operator
   
   strprint = "|||กำหนดอายุการใช้งาน|" & "||" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
   strprint = "||=|" & mDEPRECIATION_YEAR & "|บาท" & "||" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
   Call .AddTable("1|99" & VSP_NEW_LINE, "", "|" & VSP_NEW_LINE, mCol) 'line feed
   
   
   
   strprint = "|ค่าเสื่อมราคารวม|=|ค่าเสื่อมราคาในแต่ละปี * อายุใช้งานจริง|" & "||" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
   strprint = "||=|" & mDEPRECIATION_TOTAL & "|บาท" & "||" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
   Call .AddTable("1|99" & VSP_NEW_LINE, "", "|" & VSP_NEW_LINE, mCol) 'line feed
      
   strprint = "|มูลค่าตามวิธีของกระทรวงการคลัง|=|ราคาปัจจุบัน - ค่าเสื่อมราคารวม|" & "||" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
   '04/02/2549
   If val(mVALUE_FINANCE_MINISRY) < 0 Then 'comment don't worry comma >> val(-20,031) = -20 this example is right
      mVALUE_FINANCE_MINISRY = "0.00"
   End If
   '04/02/2549
   strprint = "||=|" & mVALUE_FINANCE_MINISRY & "|บาท" & "||" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
   Call .AddTable("1|99" & VSP_NEW_LINE, "", "|" & VSP_NEW_LINE, mCol) 'line feed
   
   .FontName = G_FONTNAMEDETAIL
   .FontSize = G_FONTSIZEDETAIL
   .FontBold = True 'G_FONTBOLDDETAIL
   
   strFormat = "<49|1|<50" & VSP_NEW_LINE
   strprint = "2. ราคาประเมินมูลค่าตามสภาพที่เป็นจริง" & "||" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
   .FontName = G_FONTNAMEDETAIL
   .FontSize = 12 'G_FONTSIZEDETAIL
   .FontBold = G_FONTBOLDDETAIL
   
   strFormat = "1|<15|>30|>3|1|<50" & VSP_NEW_LINE
   strprint = "|2.1 เครื่องยนต์|" & mVALUE_MACHINE & "|บาท||" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
   strprint = "|2.2 เครื่องล่าง|" & mVALUE_MAC_UNDER & "|บาท||" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
   strprint = "|2.3 ตัวถังและกระบะ|" & mVALUE_BODY & "|บาท||" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
   strprint = "|2.4 อุปกรณ์อื่นๆ|" & mVALUE_TOOL_OTHER & "|บาท||" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
   dblTotal = dblTotal + val(Format(mVALUE_MACHINE, "###0.00")) + val(Format(mVALUE_MAC_UNDER, "###0.00")) + val(Format(mVALUE_BODY, "###0.00")) + val(Format(mVALUE_TOOL_OTHER, "###0.00"))
   
   
   strprint = "|รวมมูลค่าตามสภาพที่เป็นจริง|" & Format(dblTotal, "#,##0.00") & "|บาท||" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
   .FontName = G_FONTNAMEDETAIL
   .FontSize = G_FONTSIZEDETAIL
   .FontBold = True 'G_FONTBOLDDETAIL
   
   .FreeLine
   
   lastY = .currentY
   
   strFormat = "<20|>26|>3|1|<50" & VSP_NEW_LINE
   strprint = "3. อื่นๆ " & mREMARK_OTHER & "||||" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
   
   .FontName = G_FONTNAMEDETAIL
   .FontSize = 12 'G_FONTSIZEDETAIL
   .FontBold = G_FONTBOLDDETAIL
   
   .currentY = lastY
   strprint = "|" & Format(mVALUE_OTHER, "#,##0.00") & "|บาท||" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   

   
   mStartYofRect = .currentY
   
   strprint = "รวมมูลค่าทั้งสิ้น|" & Format(val(Format(mVALUE_OTHER, "###0.00")) + dblTotal, "#,##0.00") & "|บาท||" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   Call DrawRectangle(mVSP, mCol, strFormat, mStartYofRect, .currentY, 2)
   
   
   Call .AddTable(strFormat, "", "||||" & VSP_NEW_LINE, mCol) ' line feed
   
   mStartYofRect = .currentY
   
   '04/02/2549
   Dim tempEquipValue As Double
   tempEquipValue = sval(mPURCHASE_AMOUNT) * ((sval(mDEFINE_WORK_YEAR) - sval(mREAL_LIFE)) / sval(mDEFINE_WORK_YEAR))
   If tempEquipValue < 0 Then
      tempEquipValue = 0
   End If
   mEQUIP_VALUE = FormatNumber(tempEquipValue, 2, vbTrue)
   '04/02/2549
     
   lastY = .currentY
   
   .FontBold = True
   
   strprint = "4. มูลค่าสุทธิของทรัพย์สิน||||" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
    
   .currentY = lastY
   
   .FontBold = False
   
   strprint = "|" & mEQUIP_VALUE & "|บาท||" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   Call DrawRectangle(mVSP, mCol, strFormat, mStartYofRect, .currentY, 2)
   
   '/* Column 2 */
   
   .currentY = StartYofMachineDetail
   
   .FontName = G_FONTNAMEDETAIL
   .FontSize = G_FONTSIZEDETAIL
   .FontBold = True 'G_FONTBOLDDETAIL
   
   
   lastY = .currentY
   
   strFormat = "<49|1|<1|<42|>7" & VSP_NEW_LINE
   strprint = "||" & "|4.ภาพถ่ายของเครื่องจักรกล  " & mDOH_NO & "|" & VSP_NEW_LINE  '04/02/2549
   Call .AddTable(strFormat, "", strprint, mCol)
   
   
   .currentY = lastY
   .FontName = G_FONTNAMEHEADER
   .FontSize = 12 'G_FONTSIZEHEADER
   .FontBold = G_FONTBOLDHEADER
   strprint = "||" & "||หน้าที่" & Space$(2) & .CurrentPage & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
   
   .FontName = G_FONTNAMEDETAIL
   .FontSize = 12 'G_FONTSIZEDETAIL
   .FontBold = G_FONTBOLDDETAIL
   
   .currentX = 8647.2 '22/6/2004
   
   If mIMAGE_ID <> "" Then
      If Not Get_Picture() Then
         GoTo BEFORE_EXIT
      End If
      Set pic = VB.LoadPicture(gAppPathSmtis & Format_Machine(mDOH_NO, False) & "." & mIMAGE_TYPE)
      Call PictureDrawCenter(mVSP, pic, .currentY, .currentX, mPic_height, mPic_width, mBorderHeight, mBorderWidth)
   End If

   strFormat = "<49|1|<1|<49" & VSP_NEW_LINE
   mStartYofRect = .currentY
   For i = 1 To 9 '10
      Call .AddTable(strFormat, "", "|||" & VSP_NEW_LINE, mCol)
   Next i
   Call DrawRectangle(mVSP, mCol, strFormat, mStartYofRect, .currentY, 4)
   
   

   Call .AddTable(strFormat, "", "|||" & VSP_NEW_LINE, mCol) ' line feed

   
   
   mStartYofRect = .currentY
   
   '           "<49|1|<1|<49;"
   strFormat = "<49|1|<1|<7|^42" & VSP_NEW_LINE
   strprint = "||" & "||" & "" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol) 'line feed
   Call .AddTable(strFormat, "", strprint, mCol) 'line feed
   Call DrawRectangle(mVSP, mCol, strFormat, mStartYofRect, .currentY, 5)
   strprint = "||" & "||" & "ลอกลายหมายเลขคัชซีส์/ตัวถัง" & Space$(1) & "(" & Space$(1) & mCHASSIS_NUM & Space$(1) & ")" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
   
   mStartYofRect = .currentY
   Call .AddTable(strFormat, "", "||||" & VSP_NEW_LINE, mCol) ' line feed
   
   strprint = "||" & "||" & "" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   Call DrawRectangle(mVSP, mCol, strFormat, mStartYofRect, .currentY, 5)
   strprint = "||" & "||" & "ลอกลายหมายเลขเครื่องยนต์" & Space$(1) & "(" & Space$(1) & mENGINE_NUM & Space$(1) & ")" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)

   
'/* comment 24/7/2004
'   strFormat = "<49|1|<1|<19|<30;"
'   strPrint = "||" & "|" & "ความเห็นของคณะกรรมการ /ระบุหมายเลขคัชซีส์,เครื่องยนต์  กรณีไม่ตรง|" & mCOMMITTEE_OPINION & ";"
'   Call .AddTable(strFormat, "", strPrint, mCol)
'*/

'/* add 24/7/2004
'   .FreeLine
   strFormat = "<49|1|<1|<15|2|<15|2|<15" & VSP_NEW_LINE
   If mFLAG_DISPOSAL = FLAG_Y Then
      strprint = "||" & "|" & "ความเห็นของคณะกรรมการ|" & ChangeFlagToSymbol(FLAG_Y) & "|ควรจำหน่าย|" & ChangeFlagToSymbol(FLAG_N) & "|ควรระงับ" & VSP_NEW_LINE
   ElseIf mFLAG_DISPOSAL = FLAG_N Then
      strprint = "||" & "|" & "ความเห็นของคณะกรรมการ|" & ChangeFlagToSymbol(FLAG_N) & "|ควรจำหน่าย|" & ChangeFlagToSymbol(FLAG_Y) & "|ควรระงับ" & VSP_NEW_LINE
   End If
   .StartTable
   Call .AddTable(strFormat, "", strprint, mCol)
   Call .TableCell("Wingdings", tcFontName, 1, 5)
   Call .TableCell("Wingdings", tcFontName, 1, 7)
   .EndTable


   strFormat = "<49|1|<1|<15|<34" & VSP_NEW_LINE
   strprint = "||" & "|" & "หมายเหตุ|" & Left$(mCOMMITTEE_OPINION, 144) & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol, , , , , , , True)
   .FreeLine
'*/

   
   strFormat = "<49|1|<1|<7|<42" & VSP_NEW_LINE
   strprint = "||" & "||" & "ตรวจสภาพวันที่" & Space$(3) & mEQ_IND_DATE & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
   
   strprint = "||" & "||" & "(ลงชื่อ)" & String$(60, ".") & "ประธานกรรมการสอบหาข้อเท็จจริง" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
   '           "<49|1|<1|<7|<42;"
      strFormat = "<49|1|<1|<7|^5|^20|<1|17" & VSP_NEW_LINE
   strprint = "||" & "||" & "(|" & mCOMMITTEE_NAME1 & "|)|" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
      strFormat = "<49|1|<1|<7|^5|^20|<1|17" & VSP_NEW_LINE
   strprint = "||" & "||" & "ตำแหน่ง|" & mPOSITION1 & "||" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
   
   
   '           "<49|1|<1|<49;"
   strFormat = "<49|1|<1|<7|<42" & VSP_NEW_LINE
   strprint = "||" & "||" & "(ลงชื่อ)" & String$(60, ".") & "กรรมการสอบหาข้อเท็จจริง" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
   '           "<49|1|<1|<7|<42;"
   strFormat = "<49|1|<1|<7|^5|^20|<1|<17" & VSP_NEW_LINE
   strprint = "||" & "||" & "(|" & mCOMMITTEE_NAME2 & "|)|" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
   strFormat = "<49|1|<1|<7|^5|^20|<1|17" & VSP_NEW_LINE
   strprint = "||" & "||" & "ตำแหน่ง|" & mPOSITION2 & "||" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
   
   
   
   '           "<49|1|<1|<49;"
   strFormat = "<49|1|<1|<7|<42" & VSP_NEW_LINE
   strprint = "||" & "||" & "(ลงชื่อ)" & String$(60, ".") & "กรรมการสอบหาข้อเท็จจริง" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
   '           "<49|1|<1|<7|<42;"
      strFormat = "<49|1|<1|<7|^5|^20|<1|17" & VSP_NEW_LINE
   strprint = "||" & "||" & "(|" & mCOMMITTEE_NAME3 & "|)|" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
      strFormat = "<49|1|<1|<7|^5|^20|<1|17" & VSP_NEW_LINE
   strprint = "||" & "||" & "ตำแหน่ง|" & mPOSITION3 & "||" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
   
   
'/* comment 23/7/2004
'   Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 4, 8)
'
'   strFormat = "<49|1|<1|7|^2|<16|^2|<15|7;"
'   If mFLAG_DISPOSAL = FLAG_Y Then
'      strPrint = "||" & "||" & ChangeFlagToSymbol(FLAG_Y) & "|ควรจำหน่าย|" & ChangeFlagToSymbol(FLAG_N) & "|ควรระงับ|;"
'   ElseIf mFLAG_DISPOSAL = FLAG_N Then
'      strPrint = "||" & "||" & ChangeFlagToSymbol(FLAG_N) & "|ควรจำหน่าย|" & ChangeFlagToSymbol(FLAG_Y) & "|ควรระงับ|;"
'   End If
'   .StartTable
'   Call .AddTable(strFormat, "", strPrint, mCol)
'   Call .TableCell("Wingdings", tcFontName, 1, 5)
'   Call .TableCell("Wingdings", tcFontName, 1, 7)
'   .EndTable
'
'
'
'   strFormat = "<49|1|<1|<34|<15;"
'   If Trim$(mPRE_OFFICER_DATE) <> "" Then
'      strPrint = "||" & "|เหตุผลการพิจารณา" & Space$(2) & mREASON_DISPOSAL_NAME & "|" & "วันที่" & Space$(2) & val(Mid(mPRE_OFFICER_DATE, 1, 2)) & " เดือน" & Space$(2) & IIf(Trim$(mPRE_OFFICER_DATE) <> "", ShortMonthTH(val(Mid(mPRE_OFFICER_DATE, 4, 5))), "") & " ปี" & Space$(2) & Mid$(mPRE_OFFICER_DATE, 7, 4) & ";"
'      'strPrint = "||" & "|เหตุผลการพิจารณา" & Space$(2) & mREASON_DISPOSAL_NAME & "|" & "วันที่"mPRE_OFFICER_DATE, 1, 2)) & " เดือน" & Space$(2) & IIf(Trim$(mPRE_OFFICER_DATE) <> "", ShortMonthTH(val(Mid(mPRE_OFFICER_DATE, 4, 5))) & " ปี" & Space$(2) & Mid$(mPRE_OFFICER_DATE, 7, 4) & ";"
'   Else
'      strPrint = "||" & "|เหตุผลการพิจารณา" & Space$(2) & mREASON_DISPOSAL_NAME & "|"
'   End If
'   Call .AddTable(strFormat, "", strPrint, mCol)
   

'   strFormat = "<49|1|<1|<49;"
'   strPrint = "||" & "|ความเห็นเพิ่มเติมของเจ้าหน้าที่ผู้ตรวจเครื่องจักรกล" & Space$(2) & mOFFICER_OPINION & ";"
'   Call .AddTable(strFormat, "", strPrint, mCol)
'
'
'      '           "<49|1|<1|<49;"
'   strFormat = "<49|1|<1|<7|<42;"
'   strPrint = "||" & "||" & "(ลงชื่อ)" & String$(60, ".") & "เจ้าหน้าที่ผู้ตรวจเครื่องจักรกล" & ";"
'   Call .AddTable(strFormat, "", strPrint, mCol)
'
'      '           "<49|1|<1|<7|<42;"
'   strFormat = "<49|1|<1|<7|<1|^20|<1|<20;"
'   strPrint = "||" & "||" & "(|" & mPRE_OFFICER_NAME & "|)|" & ";"
'   Call .AddTable(strFormat, "", strPrint, mCol)
'*/

   Call DrawLineVerticalSpecial(mVSP, mCol, "50|50" & VSP_NEW_LINE, 2, .MarginTop, .PageHeight - .MarginBottom) 'line split column

   
   
   .EndDoc
   
    

   
   

   For page = 1 To .PageCount
      .StartOverlay page
      .currentY = mStartYofIndex
      .FontName = G_FONTNAMEPAGEDATE
      .FontSize = 12 'G_FONTSIZEPAGEDATE
      .FontBold = G_FONTBOLDPAGEDATE
      
      If page <> .PageCount Then
          .currentX = 3000
         .Text = "ดัชนีสภาพฯ" & Space$(5) & "0 = จำหน่าย (1%)" & Space$(5) & "1 = ซ่อมปรับปรุงสภาพ ทั้งคัน (10%)" & Space$(5) & "2 = ซ่อมปรับปรุงสภาพ (30%)" & Space$(5) & "3 = ซ่อมบำรุง (50%)" & Space$(5) & "4 = ใช้งานได้ดี (70%)" & Space$(5) & "5 = เครื่องจักรฯใหม่ (90%)"
      End If
           
      .EndOverlay
   Next page
   
End With
   
   
   Operate = True


BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Operate")
   Err.Raise gErrhandler.LastErrNo, "Operate", gErrhandler.LastErrMsg
End Function

Private Function sval(value As String) As Double
   value = Replace$(value, ",", "")
   sval = val(value)
End Function

Private Function ChangeFlagToSymbol(pFlag As String) As String
   If pFlag = FLAG_Y Then
      ChangeFlagToSymbol = "ค"
   ElseIf pFlag = FLAG_N Then
      ChangeFlagToSymbol = "ก"
   End If
End Function


Private Function ChangeFlagToString(pFlag As String) As String
   If pFlag = FLAG_Y Then
      ChangeFlagToString = "ได้"
   ElseIf pFlag = FLAG_N Then
      ChangeFlagToString = "ไม่ได้"
   End If
End Function

Private Sub CheckNewPage()
On Error GoTo ErrHandle
With mVSP
      If .currentY >= mStartYofIndex Then   'check more than position of index
         .NewPage
      End If
End With
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckNewPage")
   Err.Raise gErrhandler.LastErrNo, "CheckNewPage", gErrhandler.LastErrMsg
End Sub

Private Sub ClearParam()
On Error GoTo ErrHandle
    Dim i As Integer
    For i = 1 To mParam.count
        mParam.Remove 1
    Next i
    Set mParam = Nothing
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "ClearParam")
    Err.Raise gErrhandler.LastErrNo, "ClearParam", gErrhandler.LastErrMsg
End Sub


Private Sub PrintHeader()
On Error GoTo ErrHandle
Dim strFormat As String
Dim strprint As String
Dim blnFBold As Boolean
Dim lngFSize As Long
Dim tblBorder As TableBorderSettings

   If Not mblnPrintHeader Then GoTo BEFORE_EXIT

With mVSP

   lngFSize = .FontSize
   blnFBold = .FontBold
   tblBorder = .TableBorder

   .FontName = G_FONTNAMEHEADER
   .FontSize = 12 'G_FONTSIZEHEADER
   .FontBold = G_FONTBOLDHEADER

   Call .DrawLine(.MarginLeft, .currentY, .PageWidth - .MarginRight, .currentY) 'top line of header

   mStartYofHeader = .currentY

 '             "20              |20              |19              |19              |22"
   strFormat = "^!3|^!11|^!3|^!3|^!3|^!11|^!3|^!3|^!3|^!10|^!3|^!3|^!3|^!10|^!3|^!3|^!3|<19" & VSP_NEW_LINE '18 cols
   strprint = "รหัสระบบ|รายละเอียด|ดัชนีสภาพ|ประเภทการซ่อม|รหัสระบบ|รายละเอียด|ดัชนีสภาพ|ประเภทการซ่อม|รหัสระบบ|รายละเอียด|ดัชนีสภาพ|ประเภทการซ่อม|รหัสระบบ|รายละเอียด|ดัชนีสภาพ|ประเภทการซ่อม|รหัสระบบ|" & VSP_NEW_LINE
   .StartTable
      Call .AddTable(strFormat, "", strprint, mCol, , , , , False)
      Call .TableCell(1, tcVertical, 1, 1)
      Call .TableCell(1, tcVertical, 1, 3)
      Call .TableCell(1, tcVertical, 1, 4)
      Call .TableCell(1, tcVertical, 1, 5)
      Call .TableCell(1, tcVertical, 1, 7)
      Call .TableCell(1, tcVertical, 1, 8)
      Call .TableCell(1, tcVertical, 1, 9)
      Call .TableCell(1, tcVertical, 1, 11)
      Call .TableCell(1, tcVertical, 1, 12)
      Call .TableCell(1, tcVertical, 1, 13)
      Call .TableCell(1, tcVertical, 1, 15)
      Call .TableCell(1, tcVertical, 1, 16)
      Call .TableCell(1, tcVertical, 1, 17)
   .EndTable
   Call .DrawLine(.MarginLeft, .currentY, .PageWidth - .MarginRight, .currentY) 'bottom line of header
   
   mStartYofPrintDetail = .currentY


   .FontSize = lngFSize
   .FontBold = blnFBold
   .TableBorder = tblBorder

End With


    
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub

Private Sub mVSP_EndPage()
On Error GoTo ErrHandle
Dim strFormat As String

   If mblPrintBottomLine = True Then
      Call mVSP.DrawLine(mVSP.MarginLeft, mStartYofIndex, mVSP.PageWidth - mVSP.MarginRight, mStartYofIndex) 'bottom line of page
   End If

   If mblPrintLeftRightLine = True Then
      strFormat = "1|99" & VSP_NEW_LINE
      Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 1, mStartYofHeader, mStartYofIndex)
      Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 3, mStartYofHeader, mStartYofIndex)
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_EndPage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_EndPage", gErrhandler.LastErrMsg
End Sub

Private Sub mVSP_NewPage()
On Error GoTo ErrHandle
Dim strFormat As String
Dim strprint As String
Dim lastY As Double
Dim strTemp As String
Dim blnFBold As Boolean
Dim lngFSize As Long
Dim tblBorder As TableBorderSettings

   If Not mblnNewPage Then GoTo BEFORE_EXIT

With mVSP

   lngFSize = .FontSize
   blnFBold = .FontBold
   tblBorder = .TableBorder


   lastY = .currentY

   .FontName = G_FONTNAMETOP
   .FontSize = G_FONTSIZETOP
   .FontBold = G_FONTBOLDTOP
   strFormat = "<10|^80|>10" & VSP_NEW_LINE
   strprint = "|" & mBudgetEquipTypeDesc & REPORT_NAME2 & "|จน.2" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
   .currentY = lastY
   
   .FontName = G_FONTNAMEPAGEDATE
   .FontSize = 12 'G_FONTSIZEPAGEDATE
   .FontBold = G_FONTBOLDPAGEDATE
   strprint = mBudgetEquipTypeDesc & "||" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
   
   lastY = .currentY
   
   .FontName = G_FONTNAMETOP
   .FontSize = G_FONTSIZETOP
   .FontBold = G_FONTBOLDTOP
   strprint = "|" & REPORT_NAME & "|" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
   .currentY = lastY
   
   .FontName = G_FONTNAMEPAGEDATE
   .FontSize = 12 'G_FONTSIZEPAGEDATE
   .FontBold = G_FONTBOLDPAGEDATE
   strFormat = "<5|<95" & VSP_NEW_LINE
   If Trim$(mParam("ORG_ID")) <> "" Then
      strprint = "หน่วยงาน|" & Trim$(mParam("ORG_CODE")) & " " & Trim$(mParam("ORG_NAME")) & VSP_NEW_LINE
   Else
      strprint = "หน่วยงาน|" & gUser.Org_FullName & VSP_NEW_LINE
   End If
   Call .AddTable(strFormat, "", strprint, mCol)
   

   mStartYofRect = .currentY

   .FontName = G_FONTNAMEDETAIL
   .FontSize = 12 'G_FONTSIZEDETAIL
   .FontBold = G_FONTBOLDDETAIL
   strFormat = "^14|^17|^17|^11|^12|^5|^11|<1|^8|^4" & VSP_NEW_LINE '10 cols
   strprint = "ประเภทเครื่องจักรกล|ยี่ห้อ|รุ่น|||เลขที่|" & mParam("JN2_DOC_NO") & "||สำเนาฉบับที่|" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
   Call DrawRectangle(mVSP, mCol, strFormat, mStartYofRect, .currentY, 1)
   Call DrawRectangle(mVSP, mCol, strFormat, mStartYofRect, .currentY, 2)
   Call DrawRectangle(mVSP, mCol, strFormat, mStartYofRect, .currentY, 3)
   Call DrawRectangle(mVSP, mCol, strFormat, mStartYofRect, .currentY, 6)
   Call DrawRectangle(mVSP, mCol, strFormat, mStartYofRect, .currentY, 7)
   Call DrawRectangle(mVSP, mCol, strFormat, mStartYofRect, .currentY, 9)
   Call DrawRectangle(mVSP, mCol, strFormat, mStartYofRect, .currentY, 10)
   
   mStartYofRect = .currentY
   strFormat = "^14|^17|^17|^11|^12|^5|^11|<1|>8|<4" & VSP_NEW_LINE '10 cols
   strprint = mDoh_Name & "|" & mEQ_MAKE_NAME & "|" & mEQ_MODEL_NAME & "||||||หน้าที่|" & .CurrentPage & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
   Call DrawRectangle(mVSP, mCol, strFormat, mStartYofRect, .currentY, 1)
   Call DrawRectangle(mVSP, mCol, strFormat, mStartYofRect, .currentY, 2)
   Call DrawRectangle(mVSP, mCol, strFormat, mStartYofRect, .currentY, 3)
   
   
   .currentY = .currentY + 100
   mStartYofRect = .currentY
   
   '           "^14|^17|^17|^11|^17|^5|^6|<1|^10|^2;"  '10 cols
   strFormat = "^14|^17|^17|^11|^17|^11  |<1|^4|^4|^4" & VSP_NEW_LINE  '10 cols
   strprint = "หมายเลขเครื่องจักร|หมายเลขคัชซีล์|หมายเลขเครื่องยนต์|อยู่ที่|พนักงานขับ/ควบคุม|มิเตอร์ กม/ชม.||วันที่|เดือน|พ.ศ." & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
   Call DrawRectangle(mVSP, mCol, strFormat, mStartYofRect, .currentY, 1)
   Call DrawRectangle(mVSP, mCol, strFormat, mStartYofRect, .currentY, 2)
   Call DrawRectangle(mVSP, mCol, strFormat, mStartYofRect, .currentY, 3)
   Call DrawRectangle(mVSP, mCol, strFormat, mStartYofRect, .currentY, 4)
   Call DrawRectangle(mVSP, mCol, strFormat, mStartYofRect, .currentY, 5)
   Call DrawRectangle(mVSP, mCol, strFormat, mStartYofRect, .currentY, 6)
   Call DrawRectangle(mVSP, mCol, strFormat, mStartYofRect, .currentY, 8)
   Call DrawRectangle(mVSP, mCol, strFormat, mStartYofRect, .currentY, 9)
   Call DrawRectangle(mVSP, mCol, strFormat, mStartYofRect, .currentY, 10)
   
   
   If mFLAG_METER_DAMAGE = FLAG_Y Then
      strTemp = " หรือ เสีย"
   Else
      strTemp = ""
   End If
   
   mStartYofRect = .currentY
   
   '           "^14|^17|^17|^11|^17|^11  |<1|^4   |^4   |^4;"  '10 cols
   strFormat = "^14|^17|^17|^11|^17|^11  |<1|^2|^2|^2|^2|^2|2^" & VSP_NEW_LINE  '13 cols
   strprint = mDOH_NO & "|" & mCHASSIS_NUM & "|" & mENGINE_NUM & "|" & mORG_CODE_OPERATE & "|" & mDRIVER_NAME & "|" & Format(mMETER, "###0") & strTemp & "||" & Mid$(mDoc_Date, 1, 1) & "|" & Mid$(mDoc_Date, 2, 1) & "|" & Mid$(mDoc_Date, 4, 1) & "|" & Mid$(mDoc_Date, 5, 1) & "|" & Mid$(mDoc_Date, 9, 1) & "|" & Mid$(mDoc_Date, 10, 1) & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
   Call DrawRectangle(mVSP, mCol, strFormat, mStartYofRect, .currentY, 1)
   Call DrawRectangle(mVSP, mCol, strFormat, mStartYofRect, .currentY, 2)
   Call DrawRectangle(mVSP, mCol, strFormat, mStartYofRect, .currentY, 3)
   Call DrawRectangle(mVSP, mCol, strFormat, mStartYofRect, .currentY, 4)
   Call DrawRectangle(mVSP, mCol, strFormat, mStartYofRect, .currentY, 5)
   Call DrawRectangle(mVSP, mCol, strFormat, mStartYofRect, .currentY, 6)
   Call DrawRectangle(mVSP, mCol, strFormat, mStartYofRect, .currentY, 8)
   Call DrawRectangle(mVSP, mCol, strFormat, mStartYofRect, .currentY, 9)
   Call DrawRectangle(mVSP, mCol, strFormat, mStartYofRect, .currentY, 10)
   Call DrawRectangle(mVSP, mCol, strFormat, mStartYofRect, .currentY, 11)
   Call DrawRectangle(mVSP, mCol, strFormat, mStartYofRect, .currentY, 12)
   Call DrawRectangle(mVSP, mCol, strFormat, mStartYofRect, .currentY, 13)
   
   .currentY = .currentY + 100
   
   PrintHeader
   
   .FontName = G_FONTNAMEDETAIL
   .FontSize = 12 'G_FONTSIZEDETAIL
   .FontBold = G_FONTBOLDDETAIL
   
   
   .FontSize = lngFSize
   .FontBold = blnFBold
   .TableBorder = tblBorder
   
   
End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_NewPage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_NewPage", gErrhandler.LastErrMsg

End Sub


 
 


 
 
 
