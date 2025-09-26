VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSF401"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Implements clsReport
Private Const MODULE_NAME As String = "clsRptEMSF401"
Private Const REPORT_NAME As String = "ใบรายงานขอซ่อมเครื่องจักร/ยานพาหนะ/อุปกรณ์"

Private Const CONST_SERVICE_OPTION_ENTER = "E"
Private Const CONST_SERVICE_OPTION_SEARCH = "S"

Private Const CONST_PRIVATE_FLAG_JOB_LUBRICATE = "L"
Private Const CONST_PRIVATE_FLAG_JOB_REPAIR = "R"

Private Const CONST_PRIVATE_FLAG_PART = "P"
Private Const CONST_PRIVATE_FLAG_REPAIR = "R"


Private WithEvents mVSP As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mParam As New Collection
Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean
Private mdteNow As Date
Private mCArrReportN As CGrdArray
Private mCArrReportM As CGrdArray
Private mCArrReportP As CGrdArray
Private mCArrReportQ As CGrdArray
Private mCArrReportR As CGrdArray

Private mCol() As Long

Private mLastYofPage As Double 'Y position after print record each page
Private mStartYofRect As Double 'Y position of draw Recttangle
Private mStartYofHeader As Double
Private mblPrintLeftLine As Boolean

Private mStartYofPageNo As Double

Private mBudgetEquipTypeDesc  As String
Private mLastYofHeader As Double


'/* variable of service E4_GetRepairReq return  */
Private mREPAIR_REQ_ID As String
Private mOrg_ID As String
Private mORG_CODE_SCODE As String
Private mOrg_Name As String
Private mDOC_NO As String
Private mDOC_DATE As String
Private mBUDGET_YEAR As String
Private mPeriod As String
Private mDOH_ID As String
Private mDOH_NO As String
Private mEQ_MAKE_CODE As String
Private mEQ_MAKE_NAME As String
Private mEQ_MODEL_CODE As String
Private mEQ_MODEL_NAME As String
Private mORG_ID_OPERATE As String
Private mORG_CODE_SCODE_OPERATE As String
Private mORG_NAME_OPERATE As String
Private mPRESENT_NAME As String
Private mFlAG_CHANGE_ENGINE As String
Private mENGINE_NUM_OLD As String
Private mENGINE_NUM_NEW As String
Private mED2_NO_IN As String
Private mED2_NO_OUT As String
Private mMETER_CHECK As String
Private mDRIVER_NAME As String
Private mREPORT_NAME As String
Private mREPORT_POSITION As String
Private mREPORT_DATE As String
Private mFLAG_APPROVE As String
Private mAPPROVE_NAME As String
Private mAPPROVE_POSITION As String
Private mAPPROVE_DATE As String
Private mCREATE_USER As String
Private mCREATE_DATETIME As String
Private mUPDATE_USER As String
Private mUPDATE_DATETIME As String
Private mIN_REPAIR_DATE As String
Private mIN_METER_D As String
Private mIN_METER_T As String
Private mIN_CHECK_NAME As String
Private mIN_CHECK_POSITION As String
Private mIN_BOSS_NAME As String
Private mIN_BOSS_POSITION As String
Private mOUT_REPAIR_DATE As String
Private mOUT_METER_D As String
Private mOUT_METER_T  As String
Private mOUT_CHECK_NAME As String
Private mOUT_CHECK_POSITION As String
Private mOUT_BOSS_NAME As String
Private mOUT_BOSS_POSITION As String
Private mREPAIR_TYPE_ID  As String
Private mREPAIR_TYPE_CODE As String
Private mREPAIR_TYPE_NAME As String
Private mFLAG_COLLECT_OWNER As String
Private mDOC_STATUS As String
Private mFLAG_OBSTACLE As String
Private mOBSTACLE As String
Private mCLOSE_NAME As String
Private mCLOSE_POSITION As String
Private mCLOSE_DATE As String
Private mEqStatusName As String
Private mLastCloseDate As String
Private mLastRepairCost As String
Private mLastIndicator As String

Private mRepairReqType As String

Private Const CONST_N_COLCOUNT = 5
Private Const CONST_N_REPAIR_DESC = 0
Private Const CONST_N_EQ_SYSTEM_ID = 1
Private Const CONST_N_EQ_SYSTEM_CODE = 2
Private Const CONST_N_EQ_SYSTEM_NAME = 3
Private Const CONST_N_ESTIMATE_EXPENSE = 4

Private Const CONST_M_COLCOUNT = 3
Private Const CONST_M_P405_DOC_ID = 0
Private Const CONST_M_P405_DOC_NO = 1
Private Const CONST_M_DOC_STATUS = 2

Private Const CONST_P_COLCOUNT = 3
Private Const CONST_P_P104_DOC_ID = 0
Private Const CONST_P_P104_DOC_NO = 1
Private Const CONST_P_P104_DOC_STATUS = 2

Private Const CONST_Q_COLCOUNT = 4
Private Const CONST_Q_EXP_EQ_SYSTEM_ID = 0
Private Const CONST_Q_EXP_EQ_SYSTEM_CODE = 1
Private Const CONST_Q_EXP_EQ_SYSTEM_NAME = 2
Private Const CONST_Q_EXP_EXP_AMOUNT = 3

Private Const CONST_R_COLCOUNT = 3
Private Const CONST_R_DOC_ID = 0
Private Const CONST_R_DOC_NO = 1
Private Const CONST_R_DOC_STATUS = 2


Private Sub Class_Initialize()
On Error GoTo ErrHandle
   
   mblnPrintHeader = True
   mblnNewPage = True
   mdteNow = Now
   
   Set mCArrReportM = New CGrdArray
   Set mCArrReportN = New CGrdArray
   Set mCArrReportP = New CGrdArray
   Set mCArrReportQ = New CGrdArray
   Set mCArrReportR = New CGrdArray
   
   mCArrReportM.init (CONST_M_COLCOUNT)
   mCArrReportN.init (CONST_N_COLCOUNT)
   mCArrReportP.init (CONST_P_COLCOUNT)
   mCArrReportQ.init (CONST_Q_COLCOUNT)
   mCArrReportR.init (CONST_R_COLCOUNT)
   
   mBudgetEquipTypeDesc = GetBudgetEquiptTypeDesc(gCurrBudgetEquipType)
   
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Class_Initialize")
   err.Raise gErrhandler.LastErrNo, "Class_Initialize", gErrhandler.LastErrMsg
End Sub

Private Sub Class_Terminate()
On Error GoTo ErrHandle

   Call ClearParam
   Set mCArrReportM = Nothing
   Set mCArrReportN = Nothing
   Set mCArrReportP = Nothing
   Set mCArrReportQ = Nothing
   
   Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "Class_Terminate")
    err.Raise gErrhandler.LastErrNo, "Class_Terminate", gErrhandler.LastErrMsg
End Sub


Private Property Set clsReport_VSPrinter(RHS As SVSP)
On Error GoTo ErrHandle
   Set mVSP = RHS
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropSet_clsReport_VSPrinter")
   err.Raise gErrhandler.LastErrNo, "PropSet_clsReport_VSPrinter", gErrhandler.LastErrMsg
End Property

Private Property Let clsReport_CGridArrayIndex(RHS As Long)

End Property

Private Property Set clsReport_CGridArray(RHS As CGrdArray)

End Property

Private Sub clsReport_AddParam(ByVal Item As Variant, ByVal Key As String)
On Error GoTo ErrHandle
    Call mParam.Add(Item, Key)
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "clsReport_AddParam")
    err.Raise gErrhandler.LastErrNo, "clsReport_AddParam", gErrhandler.LastErrMsg
End Sub

Private Sub clsReport_ClearParam()
On Error GoTo ErrHandle
    Call ClearParam
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "clsReport_ClearParam")
    err.Raise gErrhandler.LastErrNo, "clsReport_ClearParam", gErrhandler.LastErrMsg
End Sub

Private Function clsReport_ExcelPrint(errcode As Long) As Boolean
End Function

Private Function clsReport_Previews(errcode As Long) As Boolean
On Error GoTo ErrHandle
   If mVSP Is Nothing Then Exit Function
   clsReport_Previews = Previews(errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Previews")
   err.Raise gErrhandler.LastErrNo, "clsReport_Previews", gErrhandler.LastErrMsg

End Function

Private Function clsReport_Prints(errcode As Long) As Boolean
On Error GoTo ErrHandle
   If mVSP Is Nothing Then Exit Function
   clsReport_Prints = Prints(errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Prints")
   err.Raise gErrhandler.LastErrNo, "clsReport_Prints", gErrhandler.LastErrMsg

End Function






Private Function Previews(errcode As Long) As Boolean
On Error GoTo ErrHandle
   Previews = Operate(True, errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Previews")
   err.Raise gErrhandler.LastErrNo, "Previews", gErrhandler.LastErrMsg
End Function

Private Function Prints(errcode As Long) As Boolean
On Error GoTo ErrHandle
   Prints = Operate(False, errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Prints")
   err.Raise gErrhandler.LastErrNo, "Prints", gErrhandler.LastErrMsg

End Function

Private Function GetData(errcode As Long) As Boolean
On Error GoTo ErrHandle


Dim pSASD As Long
Dim lngSout As Long
Dim RowCount As Long
Dim i As Long
Dim pDataM() As String
Dim pDataN() As String
Dim pDataQ() As String
Dim pDataP() As String
Dim pDataR() As String
   
   GetData = False

   mCArrReportM.Clear
   mCArrReportN.Clear
   mCArrReportP.Clear
   mCArrReportQ.Clear
   mCArrReportR.Clear
   
   pSASD = gSASc.SASDAlloc

   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSASc, pSASD, "SERVICE_OPTION", mParam("SERVICE_OPTION")) Then GoTo BEFORE_EXIT
   
   Select Case mParam("SERVICE_OPTION")
   Case CONST_SERVICE_OPTION_ENTER
      If Not SASDAddVar(gSASc, pSASD, "DOC_NO", mParam("DOC_NO")) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", mParam("BUDGET_EQUIP_TYPE")) Then GoTo BEFORE_EXIT
   Case CONST_SERVICE_OPTION_SEARCH
      If Not SASDAddVar(gSASc, pSASD, "REPAIR_REQ_ID", mParam("REPAIR_REQ_ID")) Then GoTo BEFORE_EXIT
   End Select
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", mParam("ORG_ID")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_CENTER", mParam("ORG_CENTER")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "FORM_TYPE", "F") Then GoTo BEFORE_EXIT
  
   If Not CallService(gSASc, "E4_GetRepairReq", pSASD, lngSout) Then GoTo BEFORE_EXIT
   
   If Not SASDShow_Return_Get(gSASc, lngSout) Then GoTo BEFORE_EXIT
   
   
   mREPAIR_REQ_ID = gSASc.SASDGetValue(lngSout, "REPAIR_REQ_ID")
   mOrg_ID = gSASc.SASDGetValue(lngSout, "ORG_ID")
   mORG_CODE_SCODE = Format_OrgAddress(gSASc.SASDGetValue(lngSout, "ORG_CODE_SCODE"))
   mOrg_Name = gSASc.SASDGetValue(lngSout, "ORG_NAME")
   mDOC_NO = gSASc.SASDGetValue(lngSout, "DOC_NO")
   mDOC_DATE = UserDateToThai(gSASc.SASDGetValue(lngSout, "DOC_DATE"))
   mBUDGET_YEAR = gSASc.SASDGetValue(lngSout, "BUDGET_YEAR")
   mPeriod = gSASc.SASDGetValue(lngSout, "PERIOD")
   mDOH_ID = gSASc.SASDGetValue(lngSout, "DOH_ID")
   mDOH_NO = Format_Machine(gSASc.SASDGetValue(lngSout, "DOH_NO"))
'   If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
'      selFormatMask = gConstMachineMask9
'   Else ' นอกเงินทุน
'      selFormatMask = gConstMachineMask8
'   End If
'   mskMachineID.Text = FormatMask(gSASc.SASDGetValue(lngSout, "DOH_NO"), selFormatMask)
   mEQ_MAKE_CODE = gSASc.SASDGetValue(lngSout, "EQ_MAKE_CODE")
   mEQ_MAKE_NAME = gSASc.SASDGetValue(lngSout, "EQ_MAKE_NAME")
   mEQ_MODEL_CODE = gSASc.SASDGetValue(lngSout, "EQ_MODEL_CODE")
   mEQ_MODEL_NAME = gSASc.SASDGetValue(lngSout, "EQ_MODEL_NAME")
   mORG_ID_OPERATE = gSASc.SASDGetValue(lngSout, "ORG_ID_OPERATE")
   mORG_CODE_SCODE_OPERATE = FormatMask(gSASc.SASDGetValue(lngSout, "ORG_CODE_SCODE_OPERATE"), gConstOrg)
   mORG_NAME_OPERATE = gSASc.SASDGetValue(lngSout, "ORG_NAME_OPERATE")
   mPRESENT_NAME = gSASc.SASDGetValue(lngSout, "PRESENT_NAME")
   
   mRepairReqType = gSASc.SASDGetValue(lngSout, "REPAIR_REQ_TYPE")
   
   mFlAG_CHANGE_ENGINE = gSASc.SASDGetValue(lngSout, "FLAG_CHANGE_ENGINE")
   If mFlAG_CHANGE_ENGINE = FLAG_Y Then
      mENGINE_NUM_OLD = gSASc.SASDGetValue(lngSout, "ENGINE_NUM_OLD")
      mENGINE_NUM_NEW = gSASc.SASDGetValue(lngSout, "ENGINE_NUM_NEW")
   End If
   
   mED2_NO_IN = gSASc.SASDGetValue(lngSout, "ED2_NO_IN")
   mED2_NO_OUT = gSASc.SASDGetValue(lngSout, "ED2_NO_OUT")
   mMETER_CHECK = gSASc.SASDGetValue(lngSout, "METER_CHECK")
   mDRIVER_NAME = gSASc.SASDGetValue(lngSout, "DRIVER_NAME")
   mREPORT_NAME = gSASc.SASDGetValue(lngSout, "REPORT_NAME")
   mREPORT_POSITION = gSASc.SASDGetValue(lngSout, "REPORT_POSITION")
   mREPORT_DATE = UserDateToThai(gSASc.SASDGetValue(lngSout, "REPORT_DATE"))
   
   mFLAG_APPROVE = gSASc.SASDGetValue(lngSout, "FLAG_APPROVE")
   mAPPROVE_NAME = gSASc.SASDGetValue(lngSout, "APPROVE_NAME")
   mAPPROVE_POSITION = gSASc.SASDGetValue(lngSout, "APPROVE_POSITION")
   mAPPROVE_DATE = UserDateToThai(gSASc.SASDGetValue(lngSout, "APPROVE_DATE"))
   
   mCREATE_USER = gSASc.SASDGetValue(lngSout, "CREATE_USER")
   mCREATE_DATETIME = UserDateToThai(gSASc.SASDGetValue(lngSout, "CREATE_DATETIME"))
   mUPDATE_USER = gSASc.SASDGetValue(lngSout, "UPDATE_USER")
   mUPDATE_DATETIME = UserDateToThai(gSASc.SASDGetValue(lngSout, "UPDATE_DATETIME"))
   mIN_REPAIR_DATE = UserDateToThai(gSASc.SASDGetValue(lngSout, "IN_REPAIR_DATE"))
   
   mIN_METER_D = gSASc.SASDGetValue(lngSout, "IN_METER_D")
   mIN_METER_T = gSASc.SASDGetValue(lngSout, "IN_METER_T")
   mIN_CHECK_NAME = gSASc.SASDGetValue(lngSout, "IN_CHECK_NAME")
   mIN_CHECK_POSITION = gSASc.SASDGetValue(lngSout, "IN_CHECK_POSITION")
   mIN_BOSS_NAME = gSASc.SASDGetValue(lngSout, "IN_BOSS_NAME")
   mIN_BOSS_POSITION = gSASc.SASDGetValue(lngSout, "IN_BOSS_POSITION")
   mOUT_REPAIR_DATE = UserDateToThai(gSASc.SASDGetValue(lngSout, "OUT_REPAIR_DATE"))
   
   mOUT_METER_D = gSASc.SASDGetValue(lngSout, "OUT_METER_D")
   mOUT_METER_T = gSASc.SASDGetValue(lngSout, "OUT_METER_T")
   mOUT_CHECK_NAME = gSASc.SASDGetValue(lngSout, "OUT_CHECK_NAME")
   mOUT_CHECK_POSITION = gSASc.SASDGetValue(lngSout, "OUT_CHECK_POSITION")
   mOUT_BOSS_NAME = gSASc.SASDGetValue(lngSout, "OUT_BOSS_NAME")
   mOUT_BOSS_POSITION = gSASc.SASDGetValue(lngSout, "OUT_BOSS_POSITION")
   mREPAIR_TYPE_ID = gSASc.SASDGetValue(lngSout, "REPAIR_TYPE_ID")
   mREPAIR_TYPE_CODE = gSASc.SASDGetValue(lngSout, "REPAIR_TYPE_CODE")
   mREPAIR_TYPE_NAME = gSASc.SASDGetValue(lngSout, "REPAIR_TYPE_NAME")
   
   mFLAG_COLLECT_OWNER = gSASc.SASDGetValue(lngSout, "FLAG_COLLECT_OWNER")
   
   mDOC_STATUS = gSASc.SASDGetValue(lngSout, "DOC_STATUS")
   If mDOC_STATUS = "C" Then
      mFLAG_OBSTACLE = gSASc.SASDGetValue(lngSout, "FLAG_OBSTACLE")
      If mFLAG_OBSTACLE = FLAG_Y Then
         mOBSTACLE = gSASc.SASDGetValue(lngSout, "OBSTACLE")
      End If
      mCLOSE_DATE = UserDateToThai(gSASc.SASDGetValue(lngSout, "CLOSE_DATE"))
   End If
   
   mCLOSE_NAME = gSASc.SASDGetValue(lngSout, "CLOSE_NAME")
   mCLOSE_POSITION = gSASc.SASDGetValue(lngSout, "CLOSE_POSITION")
   
   mEqStatusName = SASDGetValue(gSASc, lngSout, "EQ_STATUS_NAME")
   mLastCloseDate = ThaiDate(SASDGetValue(gSASc, lngSout, "LAST_CLOSE_DATE"))
   mLastRepairCost = Format_Number(SASDGetValue(gSASc, lngSout, "LAST_REPAIR_COST"))
   mLastIndicator = SASDGetValue(gSASc, lngSout, "LAST_INDICATOR")


   RowCount = gSASc.SASDGetValue(lngSout, "COUNT_N")
   ReDim pDataN(CONST_N_COLCOUNT - 1) As String

   For i = 0 To RowCount - 1
      pDataN(CONST_N_REPAIR_DESC) = SASDGetValue_Array(gSASc, lngSout, "REPAIR_DESC", i)
      pDataN(CONST_N_EQ_SYSTEM_ID) = SASDGetValue_Array(gSASc, lngSout, "EQ_SYSTEM_ID", i)
      pDataN(CONST_N_EQ_SYSTEM_CODE) = SASDGetValue_Array(gSASc, lngSout, "EQ_SYSTEM_CODE", i)
      pDataN(CONST_N_EQ_SYSTEM_NAME) = SASDGetValue_Array(gSASc, lngSout, "EQ_SYSTEM_NAME", i)
      pDataN(CONST_N_ESTIMATE_EXPENSE) = SmartIIf(pDataN(CONST_N_EQ_SYSTEM_CODE) = "", "", Format_Number(SASDGetValue_Array(gSASc, lngSout, "ESTIMATE_EXPENSE", i), 2, True))
      
      mCArrReportN.Add pDataN
   Next i

   
   RowCount = gSASc.SASDGetValue(lngSout, "P405_COUNT_M")
   ReDim pDataM(CONST_M_COLCOUNT - 1) As String

   For i = 0 To RowCount - 1
      pDataM(CONST_M_P405_DOC_ID) = SASDGetValue_Array(gSASc, lngSout, "P405_DOC_ID", i)
      pDataM(CONST_M_P405_DOC_NO) = SASDGetValue_Array(gSASc, lngSout, "P405_DOC_NO", i)
      pDataM(CONST_M_DOC_STATUS) = SASDGetValue_Array(gSASc, lngSout, "DOC_STATUS", i)
      
      mCArrReportM.Add pDataM
   Next i

   
   RowCount = gSASc.SASDGetValue(lngSout, "P104_COUNT_P")
   ReDim pDataP(CONST_P_COLCOUNT - 1) As String

   For i = 0 To RowCount - 1
      pDataP(CONST_P_P104_DOC_ID) = SASDGetValue_Array(gSASc, lngSout, "P104_DOC_ID", i)
      pDataP(CONST_P_P104_DOC_NO) = SASDGetValue_Array(gSASc, lngSout, "P104_DOC_NO", i)
      pDataP(CONST_P_P104_DOC_STATUS) = SASDGetValue_Array(gSASc, lngSout, "P104_DOC_STATUS", i)

      mCArrReportP.Add pDataP
   Next i

   
   RowCount = gSASc.SASDGetValue(lngSout, "EXP_COUNT_Q")
   ReDim pDataQ(CONST_Q_COLCOUNT - 1) As String

   For i = 0 To RowCount - 1
      pDataQ(CONST_Q_EXP_EQ_SYSTEM_ID) = SASDGetValue_Array(gSASc, lngSout, "EXP_EQ_SYSTEM_ID", i)
      pDataQ(CONST_Q_EXP_EQ_SYSTEM_CODE) = SASDGetValue_Array(gSASc, lngSout, "EXP_EQ_SYSTEM_CODE", i)
      pDataQ(CONST_Q_EXP_EQ_SYSTEM_NAME) = SASDGetValue_Array(gSASc, lngSout, "EXP_EQ_SYSTEM_NAME", i)
      pDataQ(CONST_Q_EXP_EXP_AMOUNT) = Format_Number(SASDGetValue_Array(gSASc, lngSout, "EXP_EXP_AMOUNT", i), 2, True)

      mCArrReportQ.Add pDataQ
   Next i
   
   
   RowCount = gSASc.SASDGetValue(lngSout, "EA2_COUNT")
   ReDim pDataR(CONST_R_COLCOUNT - 1) As String

   For i = 0 To RowCount - 1
      pDataR(CONST_R_DOC_ID) = SASDGetValue_Array(gSASc, lngSout, "EA2_DOC_ID", i)
      pDataR(CONST_R_DOC_NO) = SASDGetValue_Array(gSASc, lngSout, "EA2_DOC_NO", i)
      pDataR(CONST_R_DOC_STATUS) = SASDGetValue_Array(gSASc, lngSout, "EA2_DOC_STATUS", i)

      mCArrReportR.Add pDataR
   Next i
   

   GetData = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Function

Private Function ConCatDocNo(ByVal pCArr As CGrdArray, pStartRecord As Long, pEndrecord As Long) As String
On Error GoTo ErrHandle
Dim strTemp As String
Dim i As Long

   ConCatDocNo = ""
   
   For i = pStartRecord To pEndrecord
      
      strTemp = strTemp & IIf(Len(pCArr(i, CONST_M_P405_DOC_NO)) > 0, " " & pCArr(i, CONST_M_P405_DOC_NO) & ",", "")
      
   Next i
   If Len(Trim$(strTemp)) > 0 Then
      strTemp = Left$(strTemp, Len(strTemp) - 1)   'remove last comma
   End If

   ConCatDocNo = strTemp

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ConCatDocNo")
   err.Raise gErrhandler.LastErrNo, "ConCatDocNo", gErrhandler.LastErrMsg
End Function

Private Function Operate(blnPreview As Boolean, errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim strprint As String
Dim strFormat As String
Dim i  As Long
Dim dblSumAmount As Double
Dim page As Integer
Dim YOfPrintRemark As Double
Dim YOfPrintRemark1 As Double
Dim LastY As Long
Dim curPage As Integer
Dim DetailOrder As Integer

Dim CurrentY_BF_DrawPosition As Double
Dim CurrentY_AF_DrawPosition As Double

Dim PositionBoxSize As Double
Dim PositionHeight As Double

   Operate = False
   
   If Not GetData(errcode) Then GoTo BEFORE_EXIT
   
With mVSP
   .PaperSize = pprA4
   .Orientation = orLandscape
   .MarginLeft = G_MARGINLEFT
   .MarginRight = G_MARGINRIGHT
   .MarginTop = G_MARGINTOP
   .MarginBottom = G_MARGINBOTTOM
   .newlineSymbol = VSP_NEW_LINE
   .TableSep = VSP_TABLE_SEP
   .StartDoc (True)
   
   .FontName = G_FONTNAMEDETAIL
   .FontSize = 12 'G_FONTSIZEDETAIL
   .FontBold = G_FONTBOLDDETAIL

   
   
   strFormat = "^!4|<!19|^!4|<!14|>8|<1|<50" & VSP_NEW_LINE
   
   mblPrintLeftLine = True

   DetailOrder = IIf(mRepairReqType <> "C", 1, 0)

   For i = 1 To mCArrReportN.ItemCount
      strprint = IIf(DetailOrder = 0, "", DetailOrder) & "|" & _
                  mCArrReportN(i, CONST_N_REPAIR_DESC) & "|" & _
                  mCArrReportN(i, CONST_N_EQ_SYSTEM_CODE) & "|" & _
                  mCArrReportN(i, CONST_N_EQ_SYSTEM_NAME) & "|" & _
                  mCArrReportN(i, CONST_N_ESTIMATE_EXPENSE) & "||" & VSP_NEW_LINE
      Call .AddTable(strFormat, "", strprint, mCol)
      mLastYofPage = .currentY
      DetailOrder = DetailOrder + 1
   Next i
   
   ' ==================== Start Fix Position ================================
   
   ' height from meter_check to margin bottom =3336
   If .currentY + 4000 > .PageHeight - .MarginBottom Then
   '/* draw line column of N */
      Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 1, mStartYofHeader, .PageHeight - .MarginBottom)
      Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 2, mStartYofHeader, .PageHeight - .MarginBottom)
      Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 3, mStartYofHeader, .PageHeight - .MarginBottom)
      Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 4, mStartYofHeader, .PageHeight - .MarginBottom)
      Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 5, mStartYofHeader, .PageHeight - .MarginBottom)
      Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 6, mStartYofHeader, .PageHeight - .MarginBottom)
      Call .NewPage
   End If
   
   mblPrintLeftLine = False
   
   .currentY = mStartYofHeader
   
   mStartYofRect = .currentY
   
   strFormat = "<49|<1|^50" & VSP_NEW_LINE
   strprint = "||เฉพาะโรงงาน" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   Call DrawRectangle(mVSP, mCol, strFormat, mStartYofRect, .currentY, 3)
   
   strFormat = "<49|<!1|    ^!19|    ^!19|    ^!12" & VSP_NEW_LINE
   strprint = "||ED2 เข้า : " & mED2_NO_IN & "|ED2 ออก : " & mED2_NO_OUT & " |ค่าซ่อมจริง" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 3, 4)
   
   strFormat = "<49|<!1|    ^!19|    ^!19|    ^!12" & VSP_NEW_LINE
   strprint = "||งานตรวจสอบเข้า|งานตรวจสอบออก|" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 3, 5)
   
   
   strFormat = "<49|<!1|<!7|<!12|<!8|<!11|^!4|^!8" & VSP_NEW_LINE '6 col for position
   strprint = "||วันที่เข้าซ่อม|" & mIN_REPAIR_DATE & " |วันที่ซ่อมเสร็จ|" & mOUT_REPAIR_DATE & "|รหัส|ราคา" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 3, 6)
   
   strprint = "||มิเตอร์เข้าซ่อม|" & FormatMeter(mIN_METER_T, mIN_METER_D) & " |มิเตอร์ซ่อมเสร็จ|" & FormatMeter(mOUT_METER_T, mOUT_METER_D) & "|ระบบ|" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol, , , , , False)
   Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 3, 8)
   
   
   '==================== Print ค่าซ่อมจริง fix 10 record =====================
   
'********************************************************************************************************

   strFormat = "<49|<!1| <!19  |  <!19  |^!4|>!8" & VSP_NEW_LINE '6 Cols for Position

   For i = 1 To 3 'mCArrReportQ.ItemCount
      strprint = "|||" & "|" & mCArrReportQ(i, CONST_Q_EXP_EQ_SYSTEM_CODE) & _
                         "|" & mCArrReportQ(i, CONST_Q_EXP_EXP_AMOUNT) & VSP_NEW_LINE
                  
      Call .AddTable(strFormat, "", strprint, mCol)
      dblSumAmount = dblSumAmount + val(Format_Number(mCArrReportQ(i, CONST_Q_EXP_EXP_AMOUNT), 2, False))
   Next i
   
   
   strFormat = "<49|<!1| <!19  |  <!19  |^!4|>!8" & VSP_NEW_LINE '6 Cols for Position
   strprint = "|||" & "|" & mCArrReportQ(4, CONST_Q_EXP_EQ_SYSTEM_CODE) & _
                      "|" & mCArrReportQ(4, CONST_Q_EXP_EXP_AMOUNT) & VSP_NEW_LINE
                  
   Call .AddTable(strFormat, "", strprint, mCol)
   dblSumAmount = dblSumAmount + val(Format_Number(mCArrReportQ(4, CONST_Q_EXP_EXP_AMOUNT), 2, False))
   
   strFormat = "<49|<!1| <!19  |  <!19  |^!4|>!8" & VSP_NEW_LINE '6 Cols for Position
   strprint = "|||" & "|" & mCArrReportQ(5, CONST_Q_EXP_EQ_SYSTEM_CODE) & _
                      "|" & mCArrReportQ(5, CONST_Q_EXP_EXP_AMOUNT) & VSP_NEW_LINE
                  
   Call .AddTable(strFormat, "", strprint, mCol)
   dblSumAmount = dblSumAmount + val(Format_Number(mCArrReportQ(5, CONST_Q_EXP_EXP_AMOUNT), 2, False))
      
   strFormat = "<49|<!1| <!19  |  <!19  |^!4|>!8" & VSP_NEW_LINE '6 Cols for Position
   strprint = "|||" & "|" & mCArrReportQ(6, CONST_Q_EXP_EQ_SYSTEM_CODE) & _
                      "|" & mCArrReportQ(6, CONST_Q_EXP_EXP_AMOUNT) & VSP_NEW_LINE
   
   Call .AddTable(strFormat, "", strprint, mCol, , , , , , , True)
   dblSumAmount = dblSumAmount + val(Format_Number(mCArrReportQ(6, CONST_Q_EXP_EXP_AMOUNT), 2, False))
                 
   strFormat = "<49|<!1| <!19  |  <!19  |^!4|>!8" & VSP_NEW_LINE '6 Cols for Position
   strprint = "|||" & "|" & mCArrReportQ(7, CONST_Q_EXP_EQ_SYSTEM_CODE) & _
                      "|" & mCArrReportQ(7, CONST_Q_EXP_EXP_AMOUNT) & VSP_NEW_LINE

   Call .AddTable(strFormat, "", strprint, mCol, , , , , , , True)
   dblSumAmount = dblSumAmount + val(Format_Number(mCArrReportQ(7, CONST_Q_EXP_EXP_AMOUNT), 2, False))
   
   strFormat = "<49|<!1| <!19  |  <!19  |^!4|>!8" & VSP_NEW_LINE '6 Cols for Position
   strprint = "|||" & "|" & mCArrReportQ(8, CONST_Q_EXP_EQ_SYSTEM_CODE) & _
                      "|" & mCArrReportQ(8, CONST_Q_EXP_EXP_AMOUNT) & VSP_NEW_LINE
   
   Call .AddTable(strFormat, "", strprint, mCol)
   dblSumAmount = dblSumAmount + val(Format_Number(mCArrReportQ(8, CONST_Q_EXP_EXP_AMOUNT), 2, False))
   
   strFormat = "<49|<!1| <!19  |  <!19  |^!4|>!8" & VSP_NEW_LINE '6 Cols for Position
   strprint = "|||" & "|" & mCArrReportQ(9, CONST_Q_EXP_EQ_SYSTEM_CODE) & _
                      "|" & mCArrReportQ(9, CONST_Q_EXP_EXP_AMOUNT) & VSP_NEW_LINE

   Call .AddTable(strFormat, "", strprint, mCol, , , , , , , True)
   dblSumAmount = dblSumAmount + val(Format_Number(mCArrReportQ(9, CONST_Q_EXP_EXP_AMOUNT), 2, False))
   
   strFormat = "<49|<!1| <!19  |  <!19  |^!4|>!8" & VSP_NEW_LINE '6 Cols for Position
   strprint = "|||" & "|" & mCArrReportQ(10, CONST_Q_EXP_EQ_SYSTEM_CODE) & _
                      "|" & mCArrReportQ(10, CONST_Q_EXP_EXP_AMOUNT) & VSP_NEW_LINE

   Call .AddTable(strFormat, "", strprint, mCol, , , , , , , True)
   dblSumAmount = dblSumAmount + val(Format_Number(mCArrReportQ(10, CONST_Q_EXP_EXP_AMOUNT), 2, False))

'Draw PositionBox
'StartWith Calculate PositionHeight ---------------------------------------------- >

'Cal 1st Row
   strFormat = "<49|<!1| < 10| >!9| <10| >!9|^!4|>!8" & VSP_NEW_LINE
   strprint = "||ลงชื่อ|ผู้ตรวจสอบ|ลงชื่อ|ผู้ตรวจสอบ|" & "|" & VSP_NEW_LINE
   
   Call CalTable(mVSP, mCol, strFormat, strprint, PositionHeight)
   
'Cal 2nd Row
   strFormat = "<49|<!1|<1|^17|>!1|<1|^17|>!1|^!4|>!8" & VSP_NEW_LINE
   strprint = "||" & IIf(mIN_CHECK_NAME <> "", "|( " & mIN_CHECK_NAME & " )|", "(|" & mIN_CHECK_NAME & "|)") & _
               "|" & IIf(mOUT_CHECK_NAME <> "", "|( " & mOUT_CHECK_NAME & " )|", "(|" & mOUT_CHECK_NAME & "|)") & _
               "|" & "|" & VSP_NEW_LINE
   
   Call CalTable(mVSP, mCol, strFormat, strprint, PositionHeight)

'Cal 3rd Row
   strFormat = " <490|<!10|<!45|   <!145|<!45|    <!145|^!40|>!80" & VSP_NEW_LINE
   strprint = "||" & "ตำแหน่ง" & "|" & mIN_CHECK_POSITION & "|" _
                   & "ตำแหน่ง" & "|" & mOUT_CHECK_POSITION & "||" & VSP_NEW_LINE
                   
   Call CalTable(mVSP, mCol, strFormat, strprint, PositionHeight)

'Cal 4th Row
   strFormat = " <49|<!1|      <!19|       <!19|^!4|>!8" & VSP_NEW_LINE
   strprint = "||ลงชื่อ" & "|ลงชื่อ" & "||" & "|" & VSP_NEW_LINE
                  
   Call CalTable(mVSP, mCol, strFormat, strprint, PositionHeight)

'Cal 5th Row
   strFormat = "<49|<!1|<1|^17|>!1|<1|^17|>!1|^!4|>!8" & VSP_NEW_LINE
   strprint = "||" & IIf(mIN_BOSS_NAME <> "", "|( " & mIN_BOSS_NAME & " )|", "(|" & mIN_BOSS_NAME & "|)") & _
               "|" & IIf(mOUT_BOSS_NAME <> "", "|( " & mOUT_BOSS_NAME & " )|", "(|" & mOUT_BOSS_NAME & "|)") & _
               "|" & "|" & VSP_NEW_LINE
   Call CalTable(mVSP, mCol, strFormat, strprint, PositionHeight)

'Cal 6th Row
   strFormat = " <49|<!1|      <!19|       <!19|^!4|>!8" & VSP_NEW_LINE
   strprint = "||หัวหน้าฝ่าย/งานซ่อม|หัวหน้าฝ่าย/งานอำนวยการและแผน|" & "|" & VSP_NEW_LINE
                  
   Call CalTable(mVSP, mCol, strFormat, strprint, PositionHeight)

'Calculate
   .currentY = .currentY - PositionHeight

'Real AddTable ------------------------------------------------------------------- >
'Add 1st Row
   strFormat = "<49|<1| < 10| >9| <10| >9|^4|>8" & VSP_NEW_LINE
   strprint = "||ลงชื่อ|ผู้ตรวจสอบ|ลงชื่อ|ผู้ตรวจสอบ|" & "|" & VSP_NEW_LINE
   
   Call .AddTable(strFormat, "", strprint, mCol)

'Add 2nd Row
   strFormat = "<49|<1|<1|^17|>1|<1|^17|>1|^4|>8" & VSP_NEW_LINE
   strprint = "||" & IIf(mIN_CHECK_NAME <> "", "|( " & mIN_CHECK_NAME & " )|", "(|" & mIN_CHECK_NAME & "|)") & _
               "|" & IIf(mOUT_CHECK_NAME <> "", "|( " & mOUT_CHECK_NAME & " )|", "(|" & mOUT_CHECK_NAME & "|)") & _
               "|" & "|" & VSP_NEW_LINE
               
   Call .AddTable(strFormat, "", strprint, mCol)

'Add 3rd Row
   strFormat = " <490|<10|<45|   <145|<45|    <145|^40|>80" & VSP_NEW_LINE
   strprint = "||ตำแหน่ง|" & mIN_CHECK_POSITION & "|ตำแหน่ง|" & mOUT_CHECK_POSITION & "|" & "|" & VSP_NEW_LINE
                  
 '  Call .AddTable(strFormat, "", strprint, mCol)
   Call .AddTable_MAdj(strFormat, strprint, mCol, "||0.95|0.95|0.95|0.95||")

'Add 4th Row
   strFormat = " <49|<1|      <19|       <19|^4|>8" & VSP_NEW_LINE
   strprint = "||ลงชื่อ" & "|ลงชื่อ" & "||" & "|" & VSP_NEW_LINE
                  
   Call .AddTable(strFormat, "", strprint, mCol)

'Add 5th Row
   strFormat = "<49|<1|<1|^17|>1|<1|^17|>1|^4|>8" & VSP_NEW_LINE
   strprint = "||" & IIf(mIN_BOSS_NAME <> "", "|( " & mIN_BOSS_NAME & " )|", "(|" & mIN_BOSS_NAME & "|)") & _
               "|" & IIf(mOUT_BOSS_NAME <> "", "|( " & mOUT_BOSS_NAME & " )|", "(|" & mOUT_BOSS_NAME & "|)") & _
               "|" & "|" & VSP_NEW_LINE
   
   Call .AddTable(strFormat, "", strprint, mCol)

'Add 6th Row
   strFormat = " <49|<1|      ^19|       ^19|^4|>8" & VSP_NEW_LINE
   strprint = "||หัวหน้าฝ่าย/งานซ่อม|หัวหน้าฝ่าย/งานอำนวยการและแผน|" & "|" & VSP_NEW_LINE
                  
   Call .AddTable(strFormat, "", strprint, mCol)

'END ADD
 
'********************************************************************************************************
   
   strFormat = "^!4|<!19|^!4|<!14|>8|<1|<50" & VSP_NEW_LINE
   
   Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 1, mStartYofHeader, .currentY)
   Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 2, mStartYofHeader, .currentY)
   Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 3, mStartYofHeader, .currentY)
   Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 4, mStartYofHeader, .currentY)
   Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 5, mStartYofHeader, .currentY)
   Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 6, mStartYofHeader, .currentY)
   
   Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 1, 5)
   
   mStartYofRect = .currentY
   
            '  |<-      50      ->|<-   38   ->|<- 12 ->|
   strFormat = "^12|<1|<10|<26|<!1|    <!30|^!8|^!4|^! 8" & VSP_NEW_LINE
   strprint = "มิเตอร์เมื่อตรวจสอบ||สถานะเครื่องจักรกล|" & mEqStatusName & _
               "||ประเภทการซ่อม" & space$(1) & ":" & space$(1) & mREPAIR_TYPE_NAME & "|" & "รหัส" & space$(1) & ":" & space$(1) & mREPAIR_TYPE_CODE & "||" & VSP_NEW_LINE
   Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 1, 1) 'bottom line of data
   Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 6, 7)
   Call .AddTable(strFormat, "", strprint, mCol)
   Call DrawRectangle(mVSP, mCol, strFormat, mStartYofRect, .currentY, 1)
   Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 6, 7)
   
   mStartYofRect = .currentY
            
            '  |<-          50         ->|<-   38   ->|<- 12 ->|
   strFormat = "^12|<1|<10|<12|>4|>10|<!1|        <!38|^!4|^! 8" & VSP_NEW_LINE
   
   strprint = mMETER_CHECK & "||ซ่อมครั้งสุดท้าย วันที่|" & mLastCloseDate & "|ราคา|" & mLastRepairCost & "|" & _
               "|เลขที่ พ.4-05" & space$(1) & ":" & space$(1) & ConCatDocNo(mCArrReportM, 1, 3) & "||" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   Call DrawRectangle(mVSP, mCol, strFormat, mStartYofRect, .currentY, 1)
   Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 8, 10)
  
   
            '  |<-          50         ->|<-   38   ->|<- 12 ->|
   strFormat = "^12|<1|<11|       <25|<!1|        <!38|^!4|^! 8" & VSP_NEW_LINE
 
   strprint = "||ดัชนีสภาพเครื่องจักรกล|  " & mLastIndicator
   If mCArrReportM.ItemCount > 3 Then
      If mCArrReportM.ItemCount > 6 Then
         strprint = strprint & "|" & _
                  "|" & ConCatDocNo(mCArrReportM, 4, 6) & ", ..." & "|รวม|" & VSP_NEW_LINE
      Else
         strprint = strprint & "|" & _
                  "|" & ConCatDocNo(mCArrReportM, 4, mCArrReportM.ItemCount) & "|รวม|" & VSP_NEW_LINE
      End If
   Else
      strprint = strprint & "|" & _
                 "||รวม|" & IIf(dblSumAmount > 0, Format_Number(dblSumAmount, 2, True), "") & VSP_NEW_LINE
   End If
   Call .AddTable(strFormat, "", strprint, mCol, , , , , False)
   Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 6, 8)
   
  
   
  '            "          <49| <1|<50;"
   strFormat = "<18|>7|<16|>8|<!1|<!50" & VSP_NEW_LINE
   strprint = "ลงชื่อ|ผู้ทำรายงาน|ลงชื่อ|ผู้อนุมัติให้ซ่อม" & _
              "||"
   If mCArrReportP.ItemCount > 4 Then
      strprint = strprint & "เลขที่ พ.1-04 : " & ConCatDocNo(mCArrReportP, 1, 4) & ", ... & VSP_NEW_LINE"
   Else
      strprint = strprint & "เลขที่ พ.1-04" & space$(1) & ":" & space$(1) & ConCatDocNo(mCArrReportP, 1, mCArrReportP.ItemCount) & VSP_NEW_LINE
   End If
   Call .AddTable(strFormat, "", strprint, mCol)
   Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 6, 6)
   
   '           "<25      |<24      |<!1|<!50;"
   strFormat = "<1|^23|>1|<1|^22|>1|<!1|<!50" & VSP_NEW_LINE
   If mREPORT_NAME = "" Then
      strprint = "(|" & mREPORT_NAME & "|)|"
   Else
      strprint = "|( " & mREPORT_NAME & " )||"
   End If
   If mAPPROVE_NAME = "" Then
     strprint = strprint & "(|" & mAPPROVE_NAME & "|)"
   Else
     strprint = strprint & "|( " & mAPPROVE_NAME & " )|"
   End If
   
   If mCArrReportR.ItemCount > 4 Then
      strprint = strprint & "||เลขที่ EA2" & space$(1) & ":" & space$(1) & ConCatDocNo(mCArrReportR, 1, 4) & ", ..." & VSP_NEW_LINE
   Else
      strprint = strprint & "||เลขที่ EA2" & space$(1) & ":" & space$(1) & ConCatDocNo(mCArrReportR, 1, mCArrReportR.ItemCount) & VSP_NEW_LINE
   End If
   Call .AddTable(strFormat, "", strprint, mCol, , , , , , , True)
   Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 8, 8)
   
   
  '            "<49          |<1 |<25 |<25;"
  'strFormat = "<25   |<24   |<!1|<!25|<4|^9|>!12;"
   strFormat = "<5|^17|<5|^22|<!1|<!25|<4|^9|>!12" & VSP_NEW_LINE
   strprint = "ตำแหน่ง" & "|" & mREPORT_POSITION & "|ตำแหน่ง" & "|" & mAPPROVE_POSITION & _
              "||หมายเหตุ|||" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol, , , , , False, , True)
   
   YOfPrintRemark = .currentY
   
   strprint = "วันที่" & "|" & mREPORT_DATE & "|วันที่" & "|" & mAPPROVE_DATE & _
              "||" & "" & "|ลงชื่อ|" & "|ชค.ทล.,วค.ศท.,ชปท." & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
   Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 1, 4) 'bottom line of date
   
   Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 1, mStartYofHeader, .currentY) 'left line of  data
   Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 5, mStartYofHeader, .currentY) 'right line of data
   
   YOfPrintRemark1 = .currentY
   
   LastY = .currentY
   curPage = .CurrentPage
   
  '            "<49    |<1 |<25 |<25;"
   strFormat = "<10|<39|<!1|<!25|<4|^20|>!1" & VSP_NEW_LINE
   strprint = " |||" & "||" & "" & "|" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   Call CheckNewPageAfterAddtable(mVSP, LastY, curPage, mLastYofHeader)
   
   .currentY = LastY 'Set current Y back to print close_name in same line
   If mCLOSE_NAME = "" Then
      strprint = "|" & "||" & "|(|" & mCLOSE_NAME & "|)" & VSP_NEW_LINE
   Else
      strprint = "|" & "||" & "||(" & mCLOSE_NAME & ")|" & VSP_NEW_LINE
   End If
   Call .AddTable(strFormat, "", strprint, mCol, , , , , , , True)
   
   
   '            "<49    |<1|<25 |<25;"
   strFormat = "<10|<39|<!1|<!25|<5|^!20" & VSP_NEW_LINE
   strprint = "|||" & "|วันที่|" & mCLOSE_DATE & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
  '            "<49    |<1 |<25 |<25;"
   strFormat = "<10|<39|<!1|<!25|<4|^20|>!1" & VSP_NEW_LINE
   strprint = "|||" & "|||" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
   Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 4, 7) 'bottom line of remark
   
   .EndDoc
   
   For page = 1 To .PageCount
      .StartOverlay page
      .currentY = mStartYofPageNo '(1.54 * 1440)
      .currentX = (9.84 * 1440) '(10.45 * 1440)
      .FontName = G_FONTNAMEPAGEDATE
      .FontSize = 12 'G_FONTSIZEPAGEDATE
      .FontBold = G_FONTBOLDPAGEDATE
      '.Text = .PageCount
      
      
      .Text = "หน้าที่" & space$(1) & page & space$(1) & "ของ" & space$(1) & .PageCount & space$(1) & "หน้า"
      
'      .currentY = 6.7 * 1440
'      If page = .PageCount Then 'print obstacle
'         strFormat = "<25|<24|<!1|<!25|<4|^9|>!12;"
'         strPrint = "|||" & mOBSTACLE & "|||;"
'         Call .AddTable(strFormat, "", strPrint, mCol)
'      End If
      
      
      If page = .PageCount Then 'print obstacle
         .currentY = YOfPrintRemark
         strFormat = "<25|<24|<!1|<!25|<4|^9|>!12" & VSP_NEW_LINE
         strprint = "|||" & Left$(mOBSTACLE, 35) & "|||" & VSP_NEW_LINE
         Call .AddTable(strFormat, "", strprint, mCol)
         
         strprint = "|||" & mID$(mOBSTACLE, 36, 35) & "|||" & VSP_NEW_LINE
         Call .AddTable(strFormat, "", strprint, mCol)
         
         strprint = "|||" & mID$(mOBSTACLE, 71, 35) & "|||" & VSP_NEW_LINE
         Call .AddTable(strFormat, "", strprint, mCol)
         
         strprint = "|||" & mID$(mOBSTACLE, 105, 35) & "|||" & VSP_NEW_LINE
         Call .AddTable(strFormat, "", strprint, mCol)
      End If
      
      .EndOverlay
   Next page
   
   
End With


   Operate = True


BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Operate")
   err.Raise gErrhandler.LastErrNo, "Operate", gErrhandler.LastErrMsg
End Function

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
    err.Raise gErrhandler.LastErrNo, "ClearParam", gErrhandler.LastErrMsg
End Sub


Private Sub PrintHeader()
On Error GoTo ErrHandle
Dim strFormat As String
Dim strprint As String

   If Not mblnPrintHeader Then GoTo BEFORE_EXIT
   
With mVSP

   
   .currentY = .currentY + 100

    mStartYofHeader = .currentY
   
   strFormat = "^!4|^!19|^!4|^!14|^8|^1|^50" & VSP_NEW_LINE
  'strFormat = "^!4|<!19|^!4|<!14|>8|<1|<50;"
   strprint = "ลำดับ|รายการที่ตรวจสอบ/ซ่อม|รหัส|ส่วนหรือระบบ|ประมาณ||" & VSP_NEW_LINE
   Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 1, 5) 'top line of Head
   Call .AddTable(strFormat, "", strprint, mCol)
   strprint = "ที่||ระบบ||ราคาค่าซ่อม||" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 1, 5) 'bottom line of Head
   
   
  mLastYofHeader = .currentY

End With
    
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub

Private Sub mVSP_EndPage()
On Error GoTo ErrHandle
Dim strFormat As String

   If mblPrintLeftLine = True Then
                        '"49               | 1|50 ;"
      strFormat = "<!4|<!15|^!5|<!15|>10|<1|<50" & VSP_NEW_LINE
      Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 0, mStartYofHeader, mLastYofPage)
      Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 6, mStartYofHeader, mLastYofPage)
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_EndPage")
   err.Raise gErrhandler.LastErrNo, "mVSP_EndPage", gErrhandler.LastErrMsg
End Sub

Private Sub mVSP_NewPage()
On Error GoTo ErrHandle
Dim strprint As String
Dim strFormat As String
Dim LastY As Double


   If Not mblnNewPage Then GoTo BEFORE_EXIT
   
With mVSP


   .FontName = G_FONTNAMETOP
   .FontSize = G_FONTSIZETOP
   .FontBold = G_FONTBOLDTOP
   
   LastY = .currentY
   
   mStartYofRect = .currentY

   strFormat = "<25|^59|<12|^4" & VSP_NEW_LINE
   strprint = "|" & REPORT_NAME & "|แบบ พ.6-01|ED3" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   Call DrawRectangle(mVSP, mCol, strFormat, mStartYofRect, .currentY, 4)
   
   .FontName = G_FONTNAMEPAGEDATE
   .FontSize = 12 'G_FONTSIZEPAGEDATE
   .FontBold = G_FONTBOLDPAGEDATE

   .currentY = LastY
   strFormat = "<12|<28|60" & VSP_NEW_LINE
   strprint = mBudgetEquipTypeDesc & "|หน่วยงาน" & space$(2) & mORG_CODE_SCODE & space$(1) & mOrg_Name & "|" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)

   mStartYofRect = .currentY
   
   strFormat = "~^10|~^10|~^1|~^20|~^30|~<13|~<12|~^4" & VSP_NEW_LINE
   strprint = "ยี่ห้อ|รุ่น||ชื่อพนักงานขับ/ควบคุม|||กรมทางหลวง|" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   Call DrawRectangle(mVSP, mCol, strFormat, mStartYofRect, .currentY, 1)
   Call DrawRectangle(mVSP, mCol, strFormat, mStartYofRect, .currentY, 2)
   Call DrawRectangle(mVSP, mCol, strFormat, mStartYofRect, .currentY, 4)
   
   mStartYofRect = .currentY
   
   strprint = mEQ_MAKE_NAME & "|" & mEQ_MODEL_NAME & "||" & mDRIVER_NAME & "||" & "เลขที่" & space$(3) & mDOC_NO & "|เริ่มใช้|" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol, , , , , False)
   Call DrawRectangle(mVSP, mCol, strFormat, mStartYofRect, .currentY, 1)
   Call DrawRectangle(mVSP, mCol, strFormat, mStartYofRect, .currentY, 2)
   Call DrawRectangle(mVSP, mCol, strFormat, mStartYofRect, .currentY, 4)
   
   .currentY = .currentY + 100
   
   mStartYofRect = .currentY
   mStartYofPageNo = .currentY
   strFormat = "~^20|~<1|~^20|~^8|~<1|~^20|~<1|~^5|~<1|~^9|~<1|~<13" & VSP_NEW_LINE
   strprint = "หมายเลขเครื่องจักร||เครื่องจักรอยู่ที่(สำนักฯ,ศูนย์,ฯลฯ)|รหัส||เสนอ(ผส.ทล.,ผศ.ศท,ผศ.สพ ฯลฯ)||งวด||วันที่ เดือน พ.ศ.||" & VSP_NEW_LINE 'แผ่นที่" & space$(1) & .CurrentPage & space$(1) & "ของ" & space$(7) & "แผ่น" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   Call DrawRectangle(mVSP, mCol, strFormat, mStartYofRect, .currentY, 1)
   Call DrawRectangle(mVSP, mCol, strFormat, mStartYofRect, .currentY, 3)
   Call DrawRectangle(mVSP, mCol, strFormat, mStartYofRect, .currentY, 4)
   Call DrawRectangle(mVSP, mCol, strFormat, mStartYofRect, .currentY, 6)
   Call DrawRectangle(mVSP, mCol, strFormat, mStartYofRect, .currentY, 8)
   Call DrawRectangle(mVSP, mCol, strFormat, mStartYofRect, .currentY, 10)
   
   mStartYofRect = .currentY
   strprint = mDOH_NO & "||" & mORG_NAME_OPERATE & "|" & mORG_CODE_SCODE_OPERATE & "||" & mPRESENT_NAME & "||" & mPeriod & "||" & mDOC_DATE & "||สำเนาฉบับที่" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol, , , , , False)
   Call DrawRectangle(mVSP, mCol, strFormat, mStartYofRect, .currentY, 1)
   Call DrawRectangle(mVSP, mCol, strFormat, mStartYofRect, .currentY, 3)
   Call DrawRectangle(mVSP, mCol, strFormat, mStartYofRect, .currentY, 4)
   Call DrawRectangle(mVSP, mCol, strFormat, mStartYofRect, .currentY, 6)
   Call DrawRectangle(mVSP, mCol, strFormat, mStartYofRect, .currentY, 8)
   Call DrawRectangle(mVSP, mCol, strFormat, mStartYofRect, .currentY, 10)



   PrintHeader

   .FontName = G_FONTNAMEDETAIL
   .FontSize = 12 'G_FONTSIZEDETAIL
   .FontBold = G_FONTBOLDDETAIL


End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_NewPage")
   err.Raise gErrhandler.LastErrNo, "mVSP_NewPage", gErrhandler.LastErrMsg

End Sub




