VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSF302"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Implements clsReport
Private Const MODULE_NAME As String = "clsRptEMSF302"
Private Const REPORT_NAME As String = "ใบเบิก - จ่ายอะไหล่"
Private Const REPORT_NAME2 As String = "บันทึกเบิกอะไหล่"

Private WithEvents mVSP As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mParam As New Collection
Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean
Private mdteNow As Date
Private mCArrReportN As CGrdArray
Private mCArrReportM As CGrdArray
Private mCArrReportP As CGrdArray
Private mFlagOverPage As Boolean

Private mStartYofPageNo As String
Private mStrPrintP As String
Private mLastYofPageN As Double 'Y position after print record each page
Private mLastYofPageM As Double 'Y position after print record each page
Private mStartYofRect As Double 'Y position of draw Recttangle
Private mStartYofHeaderN As Double
Private mStartYofHeaderN2 As Double
Private mStartYofHeaderM As Double
Private mblPrintLeftLineN As Boolean
Private mblPrintLeftLineM As Boolean
Private mIndexP As Integer

Private mLastYofHeader As Double

Private mBudgetEquipTypeDesc  As String

Private mCol() As Long
Private mLineDiff As Double

Private mblPrintHeaderM As Boolean 'flag for print header of array M

Private Const CONST_FLAG_STOCK_TYPE_1 = "1"  '**** Stock เข้าคลัง
Private Const CONST_FLAG_STOCK_TYPE_2 = "2"  '**** Stock เข้าโรงงาน / หน่วยหล่อลื่น
Private Const CONST_FLAG_STOCK_TYPE_1_DESC = "เบิกเพื่อStock เข้าคลังพัสดุ"
Private Const CONST_FLAG_STOCK_TYPE_2_DESC = "เบิกเพื่อStock เข้าโรงงาน / หน่วยหล่อลื่น"

Private Const CONST_FLAG_FOR_REPAIR_R = "R"  '**** เพื่อซ่อม
Private Const CONST_FLAG_FOR_REPAIR_S = "S"  '**** เพื่อ stock

Private Const CONST_FLAG_FOR_JOB_LUBRICATE = "L"  '**** หล่อลื่น
Private Const CONST_FLAG_FOR_JOB_REPAIR = "R"     '**** ซ่อม

'/* variable for service E3_GetPartReq return

Private mPart_Req_ID As String
Private mOrg_ID   As String
Private mORG_CODE_SCODE As String
Private mOrg_Name As String
Private mDOC_NO    As String
Private mDOC_DATE As String
Private mPeriod  As String
Private mBUDGET_YEAR As String
Private mFlag_For_Repair  As String
Private mFLAG_FOR_JOB    As String
Private mFLAG_STOCK_TYPE As String
Private mFlag_Same_Org   As String
Private mBudget_Equip_Type As String
Private mSERVICE_TABLE_ID   As String
Private mP608   As String
Private mREPAIR_ORDER_ID   As String
Private mP601   As String
Private mP405  As String
Private mDOH_ID   As String
Private mDOH_NO    As String
Private mEQ_MAKE_CODE    As String
Private mEQ_MAKE_NAME    As String
Private mEQ_MODEL_CODE As String
Private mEQ_MODEL_NAME   As String
Private mDoc_Remark   As String
Private mFlag_Return_Old As String
Private mRequest_Name As String
Private mRequest_Position  As String
Private mRequest_Date   As String
Private mAPPROVE_NAME   As String
Private mAPPROVE_POSITION  As String
Private mAPPROVE_DATE   As String
Private mRECEIVE_NAME As String
Private mRECEIVE_POSITION As String
Private mRECEIVE_DATE As String
Private mPay_User As String
Private mPay_Date As String
Private mCancel_Remark  As String
Private mDOC_STATUS  As String
Private mDoc_Status_Desc   As String
Private mFlag_Partial_Rec  As String
Private mFlag_Partial_Close As String
Private mCREATE_USER As String
Private mCREATE_DATETIME   As String
Private mUPDATE_USER As String
Private mUPDATE_DATETIME   As String

Private Const CONST_N_COLCOUNT As Integer = 13
Private Const CONST_N_PART_ORDER As Integer = 0
Private Const CONST_N_PART_ID As Integer = 1
Private Const CONST_N_MAKE_CODE As Integer = 2
Private Const CONST_N_MAKE_NAME As Integer = 3
Private Const CONST_N_PART_CODE As Integer = 4
Private Const CONST_N_PART_NAME As Integer = 5
Private Const CONST_N_PART_TYPE_CODE As Integer = 6
Private Const CONST_N_PART_TYPE_NAME As Integer = 7
Private Const CONST_N_UNIT_SHORT_NAME As Integer = 8
Private Const CONST_N_EQ_SYSTEM_ID As Integer = 9
Private Const CONST_N_EQ_SYSTEM_CODE As Integer = 10
Private Const CONST_N_QUANTITY As Integer = 11
Private Const CONST_N_LAST_PAY_DATE As Integer = 12

Private Const CONST_P_COLCOUNT As Integer = 21
Private Const CONST_P_PART_ORDER As Integer = 0
Private Const CONST_P_PART_ID As Integer = 1
Private Const CONST_P_MAKE_CODE As Integer = 2
Private Const CONST_P_PART_CODE As Integer = 3
Private Const CONST_P_PART_NAME As Integer = 4
Private Const CONST_P_PART_TYPE_CODE As Integer = 5
Private Const CONST_P_UNIT_SHORT_NAME As Integer = 6
Private Const CONST_P_QUANTITY As Integer = 7
Private Const CONST_P_EQ_SYSTEM_ID As Integer = 8
Private Const CONST_P_EQ_SYSTEM_CODE As Integer = 9
Private Const CONST_P_INV_D_ID As Integer = 10
Private Const CONST_P_BUDGET_YEAR As Integer = 11
Private Const CONST_P_UNIT_PRICE As Integer = 12
Private Const CONST_P_QUANTITY_STOCK As Integer = 13
Private Const CONST_P_QUANTITY_NEW As Integer = 14
Private Const CONST_P_CREATE_USER As Integer = 15
Private Const CONST_P_CREATE_DATETIME As Integer = 16
Private Const CONST_P_RETURN_QUANTITY As Integer = 17
Private Const CONST_P_RETURN_USER As Integer = 18
Private Const CONST_P_RETURN_DATE As Integer = 19
Private Const CONST_P_FLAG_PRINTED As Integer = 20

Private Const CONST_M_COLCOUNT As Integer = 6
Private Const CONST_M_PART_ORDER As Integer = 0
Private Const CONST_M_DESC_SPECIES As Integer = 1
Private Const CONST_M_DESC_TYPE As Integer = 2
Private Const CONST_M_DESC_MODEL As Integer = 3
Private Const CONST_M_DESC_PART_NO As Integer = 4
Private Const CONST_M_DESC_OTHER As Integer = 5

'/* Report Format */
Private Const CONST_FORMAT_REPORT_HEADER1 As String = "<12|^75   |<9|^4" & VSP_NEW_LINE ' 4 cols
Private Const CONST_FORMAT_REPORT_HEADER5 As String = "<15|<30|42|<9|^4" & VSP_NEW_LINE ' 5 cols
Private Const CONST_FORMAT_REPORT_HEADER2 As String = "<15|<15|<35|<22   |<13" & VSP_NEW_LINE ' 5 cols
Private Const CONST_FORMAT_REPORT_HEADER3 As String = "<30    |<35|<7|<15|<13" & VSP_NEW_LINE ' 5 cols
Private Const CONST_FORMAT_REPORT_HEADER4 As String = "<30    |<35|<22   |<13" & VSP_NEW_LINE ' 4 cols

Private Const CONST_FORMAT_TABLE_HEADER_N As String = " ^!4|^!4|^!4|^!14|^!19|^!5|^!6|^!7|^!8|^!13   |^!7|^!9" & VSP_NEW_LINE ' 12 cols
Private Const CONST_FORMAT_TABLE_HEADER2_N As String = "^!4|^!4|^!4|^!14|^!19|^!5|^!6|^!7|^!8|^!7|^!6|^!7|^!9" & VSP_NEW_LINE ' 13 cols
Private Const CONST_FORMAT_TABLE_HEADER_M As String = " ^!5|^!35              |^!10|^!15|^!16     |^!19" & VSP_NEW_LINE ' 6 cols

Private Const CONST_FORMAT_DETAIL_N As String = "^!4|^!4|^!4|<!14|<!19|^!5|^!6|>!7|^!8|>!7|>!6|>!7|>!9" & VSP_NEW_LINE '13 cols
Private Const CONST_FORMAT_DETAIL2_N As String = "^4|^4 |^4 |^14 |^19 |^5 |^6 |^7|^!8 |^!7|^!6|>!7|>!9" & VSP_NEW_LINE '13 cols
Private Const CONST_FORMAT_TOTAL_N As String = "  ^4|^4 |^4 |^14 |^19 |^5 |^6 |^7|^8|^!7|^!13|>!9" & VSP_NEW_LINE '12 cols
Private Const CONST_FORMAT_DETAIL_M As String = "^!5|<!35|<!10|<!15|<!16|<!19" & VSP_NEW_LINE '6 cols

'Private Const CONST_FORMAT_FOOTER_FIX1 As String = "<5|>!25   |<5|>!20   |<8|>!18    |<!19" & VSP_NEW_LINE ' 7 cols
'Private Const CONST_FORMAT_FOOTER_FIX2 As String = "<1|^~28|<!1|<1|^~23|<!1|<1|^~24|<!1|<!19" & VSP_NEW_LINE '"<1|^28|<!1|<1|^23|<!1|<1|^24|<!1|<!19" & VSP_NEW_LINE ' 10 cols
'Private Const CONST_FORMAT_FOOTER_FIX3 As String = "<5|^~!25   |<5|^~!20|<4|^!22      |<12|!<7" & VSP_NEW_LINE '"<5|^!25   |<5|^!20|<4|^!22      |<12|!<7" & VSP_NEW_LINE ' 8 cols
'Private Const CONST_FORMAT_FOOTER_FIX4 As String = "<4|^!26   |<4|^!21|<7|^!19      |<14|!>5" & VSP_NEW_LINE '8 cols
'Private Const CONST_FORMAT_FOOTER_FIX5 As String = "<!30      |<!25   |<4|^17|>!5   |<!19" & VSP_NEW_LINE ' 6 cols

Private Const CONST_FORMAT_FOOTER_FIX1 As String = "<5|>!23    |<5|>!23    |<8|>!13    |<!23" & VSP_NEW_LINE ' 7 cols
Private Const CONST_FORMAT_FOOTER_FIX2 As String = "<1|^~26|<!1|<1|^~26|<!1|<1|^~19|<!1|<!23" & VSP_NEW_LINE ' 10 cols
Private Const CONST_FORMAT_FOOTER_FIX3 As String = "<5|^~!23   |<5|^~!23   |<4|^!17    |<16|!<7" & VSP_NEW_LINE ' 8 cols
Private Const CONST_FORMAT_FOOTER_FIX4 As String = "<4|^!24    |<4|^!24    |<7|^!14    |<18|!>5" & VSP_NEW_LINE '8 cols
Private Const CONST_FORMAT_FOOTER_FIX5 As String = "<!28       |<!28       |<4|^12|>!5 |<!23" & VSP_NEW_LINE ' 6 cols

Private Const CONST_FORMAT_LEFT_LINE As String = "^1|^99" & VSP_NEW_LINE

'Private Const CONST_FIX_HEIGHT As Integer = 2500
Private Const CONST_FIX_HEIGHT As Integer = 3000

Private Sub Class_Initialize()
   On Error GoTo ErrHandle
   
   mblnPrintHeader = True
   mblnNewPage = True
   mdteNow = Now
   
   mLineDiff = 324
   
   Set mCArrReportN = New CGrdArray
   Set mCArrReportM = New CGrdArray
   Set mCArrReportP = New CGrdArray
   
   mCArrReportN.init (CONST_N_COLCOUNT)
   mCArrReportM.init (CONST_M_COLCOUNT)
   mCArrReportP.init (CONST_P_COLCOUNT)
   
   mBudgetEquipTypeDesc = GetBudgetEquiptTypeDesc(gCurrBudgetEquipType)
   
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Class_Initialize")
   err.Raise gErrhandler.LastErrNo, "Class_Initialize", gErrhandler.LastErrMsg
End Sub

Private Sub Class_Terminate()
   On Error GoTo ErrHandle

   Call ClearParam
   Set mCArrReportN = Nothing
   Set mCArrReportM = Nothing
   Set mCArrReportP = Nothing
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

   GetData = False
   
   Dim i As Long
   Dim lngRow As Long
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim pDataN() As String
   Dim pDataP() As String
   Dim pDataM() As String
   Dim lngRecordCount As Long
   
   Dim aStart() As Long
   Dim aString() As String
   Dim aEof() As Boolean

   GetData = False

   strServiceName = "E3_GetPartReq"

   mCArrReportM.Clear
   mCArrReportP.Clear
   mCArrReportN.Clear

   lngSin = gSASc.SASDAlloc

   If Not SASDClear(gSASc, lngSin) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSASc, lngSin, "SERVICE_OPTION", "1") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", mParam("ORG_ID")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "DOC_NO", mParam("DOC_NO")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_EQUIP_TYPE", mParam("BUDGET_EQUIP_TYPE")) Then GoTo BEFORE_EXIT

   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_RPT) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSASc, lngSout) Then GoTo BEFORE_EXIT

   mPart_Req_ID = SASDGetValue(gSASc, lngSout, "PART_REQ_ID")
   mOrg_ID = SASDGetValue(gSASc, lngSout, "ORG_ID")
   mORG_CODE_SCODE = SASDGetValue(gSASc, lngSout, "ORG_CODE_SCODE_ORDER")
   mOrg_Name = SASDGetValue(gSASc, lngSout, "ORG_NAME")
   mDOC_NO = SASDGetValue(gSASc, lngSout, "DOC_NO")

   mDOC_DATE = UserDateToThai(SASDGetValue(gSASc, lngSout, "DOC_DATE"), True)
   mPeriod = SASDGetValue(gSASc, lngSout, "PERIOD")
   mBUDGET_YEAR = SASDGetValue(gSASc, lngSout, "BUDGET_YEAR")
   mFlag_For_Repair = SASDGetValue(gSASc, lngSout, "FLAG_FOR_REPAIR")
   mFLAG_FOR_JOB = SASDGetValue(gSASc, lngSout, "FLAG_FOR_JOB")
   mFLAG_STOCK_TYPE = SASDGetValue(gSASc, lngSout, "FLAG_STOCK_TYPE")

   mFlag_Same_Org = SASDGetValue(gSASc, lngSout, "FLAG_SAME_ORG")
   mBudget_Equip_Type = SASDGetValue(gSASc, lngSout, "BUDGET_EQUIP_TYPE")
   mSERVICE_TABLE_ID = SASDGetValue(gSASc, lngSout, "SERVICE_TABLE_ID")
   mP608 = SASDGetValue(gSASc, lngSout, "P608")
   mREPAIR_ORDER_ID = SASDGetValue(gSASc, lngSout, "REPAIR_ORDER_ID")

   mP601 = SASDGetValue(gSASc, lngSout, "P601")
   mP405 = SASDGetValue(gSASc, lngSout, "P405")
   mDOH_ID = SASDGetValue(gSASc, lngSout, "DOH_ID")
   mDOH_NO = Format_Machine(SASDGetValue(gSASc, lngSout, "DOH_NO"), True)
   mEQ_MAKE_CODE = SASDGetValue(gSASc, lngSout, "EQ_MAKE_CODE")

   mEQ_MAKE_NAME = SASDGetValue(gSASc, lngSout, "EQ_MAKE_NAME")
   mEQ_MODEL_CODE = SASDGetValue(gSASc, lngSout, "EQ_MODEL_CODE")
   mEQ_MODEL_NAME = SASDGetValue(gSASc, lngSout, "EQ_MODEL_NAME")
   mDoc_Remark = SASDGetValue(gSASc, lngSout, "DOC_REMARK")
   mFlag_Return_Old = SASDGetValue(gSASc, lngSout, "FLAG_RETURN_OLD")

   mRequest_Name = Replace(SASDGetValue(gSASc, lngSout, "REQUEST_NAME"), vbCrLf, "")
   mRequest_Position = Replace(SASDGetValue(gSASc, lngSout, "REQUEST_POSITION"), vbCrLf, "")
   mRequest_Date = UserDateToThai(SASDGetValue(gSASc, lngSout, "REQUEST_DATE"), True)
   
   mAPPROVE_NAME = Replace(SASDGetValue(gSASc, lngSout, "APPROVE_NAME"), vbCrLf, "")
   mAPPROVE_POSITION = Replace(SASDGetValue(gSASc, lngSout, "APPROVE_POSITION"), vbCrLf, "")
   mAPPROVE_DATE = UserDateToThai(SASDGetValue(gSASc, lngSout, "APPROVE_DATE"), True)
   
   mRECEIVE_NAME = Replace(SASDGetValue(gSASc, lngSout, "RECEIVE_NAME"), vbCrLf, "")
   mRECEIVE_POSITION = Replace(SASDGetValue(gSASc, lngSout, "RECEIVE_POSITION"), vbCrLf, "")
   mRECEIVE_DATE = UserDateToThai(SASDGetValue(gSASc, lngSout, "RECEIVE_DATE"), True)
   
   mPay_User = Replace(SASDGetValue(gSASc, lngSout, "PAY_USER"), vbCrLf, "")
   mPay_Date = UserDateToThai(SASDGetValue(gSASc, lngSout, "PAY_DATE"), True)
   mCancel_Remark = SASDGetValue(gSASc, lngSout, "CANCEL_REMARK")
   mDOC_STATUS = SASDGetValue(gSASc, lngSout, "DOC_STATUS")

   mDoc_Status_Desc = SASDGetValue(gSASc, lngSout, "DOC_STATUS_DESC")
   mFlag_Partial_Rec = SASDGetValue(gSASc, lngSout, "FLAG_PARTIAL_REC")
   mFlag_Partial_Close = SASDGetValue(gSASc, lngSout, "FLAG_PARTIAL_CLOSE")
   mCREATE_USER = SASDGetValue(gSASc, lngSout, "CREATE_USER")
   mCREATE_DATETIME = UserDateToThai(SASDGetValue(gSASc, lngSout, "CREATE_DATETIME"))

   mUPDATE_USER = SASDGetValue(gSASc, lngSout, "UPDATE_USER")
   mUPDATE_DATETIME = UserDateToThai(SASDGetValue(gSASc, lngSout, "UPDATE_DATETIME"))

   lngRecordCount = Val(gSASc.SASDGetValue(lngSout, "RECORD_COUNT_N"))
   ReDim pDataN(CONST_N_COLCOUNT - 1) As String

   For i = 1 To lngRecordCount

      lngRow = i - 1
      pDataN(CONST_N_PART_ORDER) = SASDGetValue_Array(gSASc, lngSout, "PART_ORDER_N", lngRow)
      pDataN(CONST_N_PART_ID) = SASDGetValue_Array(gSASc, lngSout, "PART_ID_N", lngRow)
      pDataN(CONST_N_MAKE_CODE) = SASDGetValue_Array(gSASc, lngSout, "MAKE_CODE_N", lngRow)
      pDataN(CONST_N_MAKE_NAME) = SASDGetValue_Array(gSASc, lngSout, "MAKE_NAME_N", lngRow)
      pDataN(CONST_N_PART_CODE) = SASDGetValue_Array(gSASc, lngSout, "PART_CODE_N", lngRow)
      pDataN(CONST_N_PART_NAME) = SASDGetValue_Array(gSASc, lngSout, "PART_NAME_N", lngRow)
      pDataN(CONST_N_PART_TYPE_CODE) = SASDGetValue_Array(gSASc, lngSout, "PART_TYPE_CODE_N", lngRow)
      pDataN(CONST_N_PART_TYPE_NAME) = SASDGetValue_Array(gSASc, lngSout, "PART_TYPE_NAME_N", lngRow)
      pDataN(CONST_N_UNIT_SHORT_NAME) = SASDGetValue_Array(gSASc, lngSout, "UNIT_SHORT_NAME_N", lngRow)
      pDataN(CONST_N_EQ_SYSTEM_ID) = SASDGetValue_Array(gSASc, lngSout, "EQ_SYSTEM_ID_N", lngRow)
      pDataN(CONST_N_EQ_SYSTEM_CODE) = SASDGetValue_Array(gSASc, lngSout, "EQ_SYSTEM_CODE_N", lngRow)
      pDataN(CONST_N_QUANTITY) = Format_Number(SASDGetValue_Array(gSASc, lngSout, "QUANTITY_N", lngRow), 0)
      pDataN(CONST_N_LAST_PAY_DATE) = ThaiDate(SASDGetValue_Array(gSASc, lngSout, "LAST_PAY_DATE_N", lngRow))

      If Not mCArrReportN.Add(pDataN) Then GoTo BEFORE_EXIT

   Next i

   lngRecordCount = Val(gSASc.SASDGetValue(lngSout, "RECORD_COUNT_P"))
   ReDim pDataP(CONST_P_COLCOUNT - 1) As String

   For i = 1 To lngRecordCount

      lngRow = i - 1
      pDataP(CONST_P_PART_ORDER) = SASDGetValue_Array(gSASc, lngSout, "PART_ORDER_P", lngRow)
      pDataP(CONST_P_PART_ID) = SASDGetValue_Array(gSASc, lngSout, "PART_ID_P", lngRow)
      pDataP(CONST_P_MAKE_CODE) = SASDGetValue_Array(gSASc, lngSout, "MAKE_CODE_P", lngRow)
      pDataP(CONST_P_PART_CODE) = SASDGetValue_Array(gSASc, lngSout, "PART_CODE_P", lngRow)
      pDataP(CONST_P_PART_NAME) = SASDGetValue_Array(gSASc, lngSout, "PART_NAME_P", lngRow)

      pDataP(CONST_P_PART_TYPE_CODE) = SASDGetValue_Array(gSASc, lngSout, "PART_TYPE_CODE_P", lngRow)
      pDataP(CONST_P_UNIT_SHORT_NAME) = SASDGetValue_Array(gSASc, lngSout, "UNIT_SHORT_NAME_P", lngRow)
      pDataP(CONST_P_QUANTITY) = SASDGetValue_Array(gSASc, lngSout, "QUANTITY_P", lngRow)
      pDataP(CONST_P_EQ_SYSTEM_ID) = SASDGetValue_Array(gSASc, lngSout, "EQ_SYSTEM_ID_P", lngRow)
      pDataP(CONST_P_EQ_SYSTEM_CODE) = SASDGetValue_Array(gSASc, lngSout, "EQ_SYSTEM_CODE_P", lngRow)

      pDataP(CONST_P_INV_D_ID) = SASDGetValue_Array(gSASc, lngSout, "INV_D_ID_P", lngRow)
      pDataP(CONST_P_BUDGET_YEAR) = SASDGetValue_Array(gSASc, lngSout, "BUDGET_YEAR_P", lngRow)
      pDataP(CONST_P_UNIT_PRICE) = SASDGetValue_Array(gSASc, lngSout, "UNIT_PRICE_P", lngRow)
      pDataP(CONST_P_QUANTITY_STOCK) = SASDGetValue_Array(gSASc, lngSout, "QUANTITY_STOCK_P", lngRow)
      pDataP(CONST_P_QUANTITY_NEW) = SASDGetValue_Array(gSASc, lngSout, "QUANTITY_NEW_P", lngRow)

      pDataP(CONST_P_CREATE_USER) = SASDGetValue_Array(gSASc, lngSout, "CREATE_USER_P", lngRow)
      pDataP(CONST_P_CREATE_DATETIME) = SASDGetValue_Array(gSASc, lngSout, "CREATE_DATETIME_P", lngRow)
      pDataP(CONST_P_RETURN_QUANTITY) = SASDGetValue_Array(gSASc, lngSout, "RETURN_QUANTITY_P", lngRow)
      pDataP(CONST_P_RETURN_USER) = SASDGetValue_Array(gSASc, lngSout, "RETURN_USER_P", lngRow)
      pDataP(CONST_P_RETURN_DATE) = SASDGetValue_Array(gSASc, lngSout, "RETURN_DATE_P", lngRow)

      If Not mCArrReportP.Add(pDataP) Then GoTo BEFORE_EXIT

   Next i

   lngRecordCount = Val(gSASc.SASDGetValue(lngSout, "RECORD_COUNT_M"))
   ReDim pDataM(CONST_M_COLCOUNT - 1) As String

   For i = 1 To lngRecordCount

      lngRow = i - 1
      pDataM(CONST_M_PART_ORDER) = SASDGetValue_Array(gSASc, lngSout, "PART_ORDER_M", lngRow)
      pDataM(CONST_M_DESC_SPECIES) = SASDGetValue_Array(gSASc, lngSout, "DESC_SPECIES_M", lngRow)
      pDataM(CONST_M_DESC_TYPE) = SASDGetValue_Array(gSASc, lngSout, "DESC_TYPE_M", lngRow)
      pDataM(CONST_M_DESC_MODEL) = SASDGetValue_Array(gSASc, lngSout, "DESC_MODEL_M", lngRow)
      pDataM(CONST_M_DESC_PART_NO) = SASDGetValue_Array(gSASc, lngSout, "DESC_PART_NO_M", lngRow)
      pDataM(CONST_M_DESC_OTHER) = SASDGetValue_Array(gSASc, lngSout, "DESC_OTHER_M", lngRow)

      If Not mCArrReportM.Add(pDataM) Then GoTo BEFORE_EXIT

   Next i
      
   GetData = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Function

Private Sub PrintSamePartID(ByVal pPartId As String, ByVal pStrPrintN As String, ByVal pStrFormat As String, pTotal As Double, pCurrentYofDrawLine As Double, Optional ByRef refstrPrint As String, Optional doAddTable As Boolean = True)
   On Error GoTo ErrHandle

   Dim strPrintP As String
   Dim dblTemp As Double
   Dim blPrintN As Boolean
   Dim LastY As Double
   Dim lastYofN As Double
   Dim LastPage As Long
   Dim StartYVertical As Double
   
   If pPartId = "" Then
      GoTo BEFORE_EXIT
   End If
   
   refstrPrint = ""
   LastY = mVSP.currentY
   
   If doAddTable Then
      StartYVertical = mVSP.currentY
      If Not mVSP.AddTable(pStrFormat, "", pStrPrintN & "|||||" & VSP_NEW_LINE, mCol, AddCheckNewPageHeight:=200, IgnoreWhenExceedCheckNewPageHeight:=True) Then
         mVSP.NewPage
         LastY = mVSP.currentY
         Call mVSP.AddTable(pStrFormat, "", pStrPrintN & "|||||" & VSP_NEW_LINE, mCol)
      End If
   End If
   mLastYofPageN = mVSP.currentY

   pCurrentYofDrawLine = mVSP.currentY
   lastYofN = mVSP.currentY
   LastPage = mVSP.CurrentPage
   
   Do While (pPartId = mCArrReportP(mIndexP, CONST_P_PART_ID))
      If mCArrReportP(mIndexP, CONST_P_FLAG_PRINTED) <> FLAG_Y Then
         '/* Print P
         If Val(mCArrReportP(mIndexP, CONST_P_QUANTITY_STOCK)) > 0 Then
            If Val(mCArrReportP(mIndexP, CONST_P_RETURN_QUANTITY)) > 0 Then
               strPrintP = Format(mCArrReportP(mIndexP, CONST_P_QUANTITY_STOCK), "#,##0") & "(คืน " & Format(mCArrReportP(mIndexP, CONST_P_RETURN_QUANTITY), "#,##0") & ")|" & _
                  "|"
            Else
               strPrintP = Format(mCArrReportP(mIndexP, CONST_P_QUANTITY_STOCK), "#,##0") & "|" & _
                  "|"
            End If

            dblTemp = (Val(Format(mCArrReportP(mIndexP, CONST_P_QUANTITY_STOCK), "###0")) - Val(Format(mCArrReportP(mIndexP, CONST_P_RETURN_QUANTITY), "###0"))) * Val(Format(mCArrReportP(mIndexP, CONST_P_UNIT_PRICE), "###0.00"))
         Else
            If Val(mCArrReportP(mIndexP, CONST_P_RETURN_QUANTITY)) > 0 Then
               strPrintP = "|" & _
                  Format(mCArrReportP(mIndexP, CONST_P_QUANTITY_NEW), "#,##0") & "(คืน " & Format(mCArrReportP(mIndexP, CONST_P_RETURN_QUANTITY), "#,##0") & ")|"
            Else
               strPrintP = "|" & _
                  Format(mCArrReportP(mIndexP, CONST_P_QUANTITY_NEW), "#,##0") & "|"
            End If

            dblTemp = (Val(Format(mCArrReportP(mIndexP, CONST_P_QUANTITY_NEW), "###0")) - Val(Format(mCArrReportP(mIndexP, CONST_P_RETURN_QUANTITY), "###0"))) * Val(Format(mCArrReportP(mIndexP, CONST_P_UNIT_PRICE), "###0.00"))
         End If
         strPrintP = strPrintP & Format(mCArrReportP(mIndexP, CONST_P_UNIT_PRICE), "#,##0.00") & "|" & _
            Format(dblTemp, "#,##0.00") & VSP_NEW_LINE
         mStrPrintP = strPrintP

         mVSP.currentY = LastY
         If doAddTable Then
            StartYVertical = mVSP.currentY
            Call mVSP.AddTable(pStrFormat, "", "|||||||||" & strPrintP, mCol)
            mLastYofPageN = mVSP.currentY
            LastY = mVSP.currentY

            mCArrReportP(mIndexP, CONST_P_FLAG_PRINTED) = FLAG_Y

            pTotal = pTotal + dblTemp

            If lastYofN >= mVSP.currentY Then
               If LastPage = mVSP.CurrentPage Then
                  pCurrentYofDrawLine = lastYofN
               Else 'new page after print P
                  pCurrentYofDrawLine = mVSP.currentY
               End If
            Else
               pCurrentYofDrawLine = mVSP.currentY
            End If
         Else
            refstrPrint = refstrPrint & "||||||||" & strPrintP
         End If

      End If
      mIndexP = mIndexP + 1
   Loop
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintSamePartID")
   err.Raise gErrhandler.LastErrNo, "PrintSamePartID", gErrhandler.LastErrMsg
End Sub

Private Function Operate(blnPreview As Boolean, errcode As Long) As Boolean
   On Error GoTo ErrHandle

   Dim strFormat As String
   Dim strprint As String
   Dim i As Long
   Dim strPrintN As String
   Dim strPrintP As String
   Dim dblSumToTal As Double
   Dim dblTotal As Double
   Dim page As Integer
   Dim pPenStyle As PenStyleSettings
   Dim CurrentYofDrawLine As Double
   Dim curPage As Integer
   Dim pLastYofSignature As Long
   Dim lngSumAmount As Long
   Dim startYVerticalLine As Double
   Dim calcTableHeightM As Double
   Dim calcTableHeightN As Double
   Dim calcTableHeightP As Double
   Dim calcTableHeightResult As Double
   Dim mIndexTmp As Integer
   Dim dTableMargin As Double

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
      .fontSize = 12 'G_FONTSIZEDETAIL
      .fontBold = G_FONTBOLDDETAIL
   
      mIndexP = 1
      pPenStyle = .penStyle
      dTableMargin = (.PageHeight / 2) + 500
  
      'CalcTable M
      calcTableHeightM = 0
      If mCArrReportM.ItemCount > 0 Then
         'Table N Footer
         strFormat = CONST_FORMAT_TOTAL_N
         strprint = "||||รายละเอียดอะไหล่หรือวัสดุที่ใช้แทนกันได้|||||รวมเงิน|" & Format(0, "#,##0.00") & VSP_NEW_LINE
         .CalcTable = VSP_CalTable(strFormat, .PageWidth - .MarginLeft - .MarginRight, mCol, VSP_NEW_LINE) & strprint
         calcTableHeightM = calcTableHeightM + .TextHei   'ความสูงของ Table N Footer
      
         'Table M Header
         strFormat = CONST_FORMAT_TABLE_HEADER_M
         strprint = "ลำดับที่|ชนิด|ยี่ห้อ|รุ่น|หมายเลขอะไหล่|อื่นๆ" & VSP_NEW_LINE
         .CalcTable = VSP_CalTable(strFormat, .PageWidth - .MarginLeft - .MarginRight, mCol, VSP_NEW_LINE) & strprint
         calcTableHeightM = calcTableHeightM + .TextHei   'ความสูงของ Table M Header
      
         'Table M Details
         strFormat = CONST_FORMAT_DETAIL_M
         strprint = ""
         For i = 1 To mCArrReportM.ItemCount
            strprint = strprint & _
               mCArrReportM(i, CONST_M_PART_ORDER) & "|" & _
               mCArrReportM(i, CONST_M_DESC_SPECIES) & "|" & _
               mCArrReportM(i, CONST_M_DESC_TYPE) & "|" & _
               mCArrReportM(i, CONST_M_DESC_MODEL) & "|" & _
               mCArrReportM(i, CONST_M_DESC_PART_NO) & "|" & _
               mCArrReportM(i, CONST_M_DESC_OTHER) & VSP_NEW_LINE
         Next i
         .CalcTable = VSP_CalTable(strFormat, .PageWidth - .MarginLeft - .MarginRight, mCol, VSP_NEW_LINE) & strprint
         calcTableHeightM = calcTableHeightM + .TextHei   'ความสูงของ Table M Details ทั้งหมด
      End If
      
      strFormat = CONST_FORMAT_DETAIL_N '12 cols

      mblPrintLeftLineN = True
      For i = 1 To mCArrReportN.ItemCount
      
         strPrintN = mCArrReportN(i, CONST_N_PART_ORDER) & "|" & _
            mCArrReportN(i, CONST_N_EQ_SYSTEM_CODE) & "|" & _
            mCArrReportN(i, CONST_N_MAKE_CODE) & "|" & _
            mCArrReportN(i, CONST_N_PART_CODE) & "|" & _
            mCArrReportN(i, CONST_N_PART_NAME) & "|" & _
            mCArrReportN(i, CONST_N_PART_TYPE_CODE) & "|" & _
            mCArrReportN(i, CONST_N_UNIT_SHORT_NAME) & "|" & _
            mCArrReportN(i, CONST_N_QUANTITY) & "|" & _
            mCArrReportN(i, CONST_N_LAST_PAY_DATE) & "|"

         lngSumAmount = lngSumAmount + Val(Replace$(mCArrReportN(i, CONST_N_QUANTITY), ",", ""))
         startYVerticalLine = .currentY
         curPage = .CurrentPage
         Call PrintSamePartID(mCArrReportN(i, CONST_N_PART_ID), strPrintN, strFormat, dblSumToTal, CurrentYofDrawLine, , True)
   
         .currentY = CurrentYofDrawLine '24/06/2004
         If curPage = .CurrentPage Then
            Call .DrawLine(.MarginLeft, startYVerticalLine, .MarginLeft, .currentY)
         End If
      
         .penStyle = psDot
         Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 1, 13)
         .penStyle = pPenStyle
      
         If i + 2 >= mCArrReportN.ItemCount Then
        
            strPrintN = mCArrReportN(i + 1, CONST_N_PART_ORDER) & "|" & _
               mCArrReportN(i + 1, CONST_N_EQ_SYSTEM_CODE) & "|" & _
               mCArrReportN(i + 1, CONST_N_MAKE_CODE) & "|" & _
               mCArrReportN(i + 1, CONST_N_PART_CODE) & "|" & _
               mCArrReportN(i + 1, CONST_N_PART_NAME) & "|" & _
               mCArrReportN(i + 1, CONST_N_PART_TYPE_CODE) & "|" & _
               mCArrReportN(i + 1, CONST_N_UNIT_SHORT_NAME) & "|" & _
               mCArrReportN(i + 1, CONST_N_QUANTITY) & "|" & _
               mCArrReportN(i + 1, CONST_N_LAST_PAY_DATE) & "|||" & VSP_NEW_LINE
           
            .CalcTable = VSP_CalTable(strFormat, .PageWidth - .MarginLeft - .MarginRight, mCol, VSP_NEW_LINE) & strPrintN
            calcTableHeightN = .TextHei
           
            mIndexTmp = mIndexP
            Call PrintSamePartID(mCArrReportN(i + 1, CONST_N_PART_ID), strPrintN, strFormat, dblSumToTal, CurrentYofDrawLine, strPrintP, False)
            mIndexP = mIndexTmp
            .CalcTable = VSP_CalTable(strFormat, .PageWidth - .MarginLeft - .MarginRight, mCol, VSP_NEW_LINE) & strPrintP
            calcTableHeightP = .TextHei
                    
            If calcTableHeightN <= calcTableHeightP Then
               calcTableHeightResult = calcTableHeightP
            Else
               calcTableHeightResult = calcTableHeightN
            End If
         
            .CalcTable = VSP_CalTable(strFormat, .PageWidth - .MarginLeft - .MarginRight, mCol, VSP_NEW_LINE) & "||||||||||||" & VSP_NEW_LINE & "||||||||||||" & VSP_NEW_LINE
            calcTableHeightResult = calcTableHeightResult + .TextHei
         
            If (.currentY + calcTableHeightResult) > dTableMargin Then
               '            Call .DrawLine(.MarginLeft, startYVerticalLine, .MarginLeft, .currentY)
               mFlagOverPage = True
               .NewPage
            End If
         ElseIf .currentY > .PageHeight - .MarginBottom Then
            .NewPage
         End If
       
      Next i
   
      strprint = "||||||||||||" & VSP_NEW_LINE
      Call mVSP.AddTable(strFormat, "", strprint, mCol)
      strprint = "||||รวม    " & Format_Number(CStr(mCArrReportN.ItemCount), 0, True) & " รายการ||จำนวน" & "|" & Format_Number(CStr(lngSumAmount), 0, True) & "|หน่วย||||"
      Call mVSP.AddTable(strFormat, "", strprint, mCol)
   
      strprint = "||||||||||||" & VSP_NEW_LINE
      .CalcTable = VSP_CalTable(strFormat, .PageWidth - .MarginLeft - .MarginRight, mCol, VSP_NEW_LINE) & strprint
      calcTableHeightResult = .TextHei
      Do While (.currentY + calcTableHeightResult < dTableMargin)
         Call mVSP.AddTable(strFormat, "", strprint, mCol)
      Loop
      startYVerticalLine = .currentY
   
      .currentY = dTableMargin

      Call .DrawLine(.MarginLeft, .currentY, .PageWidth - .MarginRight, .currentY) 'bottom line of data

      strFormat = CONST_FORMAT_DETAIL_N ' 12 cols

      '/* draw line column of N */
      Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 1, mStartYofHeaderN, .currentY)
      Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 2, startYVerticalLine, .currentY)
      Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 3, startYVerticalLine, .currentY)
      Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 4, startYVerticalLine, .currentY)
      Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 5, startYVerticalLine, .currentY)
      Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 6, startYVerticalLine, .currentY)
      Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 7, startYVerticalLine, .currentY)
      Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 8, startYVerticalLine, .currentY)
      Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 9, startYVerticalLine, .currentY)
      Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 10, startYVerticalLine, .currentY)
      Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 11, startYVerticalLine, .currentY)
      Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 12, startYVerticalLine, .currentY)
      Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 13, startYVerticalLine, .currentY)
      Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 14, startYVerticalLine, .currentY)
   
      strFormat = CONST_FORMAT_TOTAL_N
      strprint = "||||รายละเอียดอะไหล่หรือวัสดุที่ใช้แทนกันได้||||||รวมเงิน|" & Format(dblSumToTal, "#,##0.00") & VSP_NEW_LINE
      Call .AddTable(strFormat, "", strprint, mCol)
  
      Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 11, 12)
   
      '/* Print M */
      mblPrintLeftLineM = True
      mblPrintHeaderM = True
      .currentY = .currentY + 100
      Call PrintHeader
      strFormat = CONST_FORMAT_DETAIL_M ' 6 cols
      For i = 1 To mCArrReportM.ItemCount
         strprint = mCArrReportM(i, CONST_M_PART_ORDER) & "|" & _
            mCArrReportM(i, CONST_M_DESC_SPECIES) & "|" & _
            mCArrReportM(i, CONST_M_DESC_TYPE) & "|" & _
            mCArrReportM(i, CONST_M_DESC_MODEL) & "|" & _
            mCArrReportM(i, CONST_M_DESC_PART_NO) & "|" & _
            mCArrReportM(i, CONST_M_DESC_OTHER) & VSP_NEW_LINE
         Call .AddTable(strFormat, "", strprint, mCol, , , , , , , True)
      
         mLastYofPageM = .currentY
      
         If i + 2 = mCArrReportM.ItemCount Then
        
            strprint = mCArrReportM(i, CONST_M_PART_ORDER) & "|" & _
               mCArrReportM(i, CONST_M_DESC_SPECIES) & "|" & _
               mCArrReportM(i, CONST_M_DESC_TYPE) & "|" & _
               mCArrReportM(i, CONST_M_DESC_MODEL) & "|" & _
               mCArrReportM(i, CONST_M_DESC_PART_NO) & "|" & _
               mCArrReportM(i, CONST_M_DESC_OTHER) & VSP_NEW_LINE
           
            .CalcTable = VSP_CalTable(strFormat, .PageWidth - .MarginLeft - .MarginRight, mCol, VSP_NEW_LINE) & strprint
            calcTableHeightResult = .TextHei
                    
            If (.currentY + calcTableHeightResult + CONST_FIX_HEIGHT) > .PageHeight - .MarginBottom Then
               .penStyle = psDot
               Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 1, 6)
               .penStyle = psSolid
               .NewPage
            End If
         End If
      Next i

      mblPrintLeftLineN = False
   
      '/* ============= Start Fix position ============== */
    
      If .currentY + CONST_FIX_HEIGHT > .PageHeight - .MarginBottom Then 'Check have space for print fix position
         Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 1, mStartYofHeaderM, .PageHeight - .MarginBottom)
         Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 2, mStartYofHeaderM, .PageHeight - .MarginBottom)
         Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 3, mStartYofHeaderM, .PageHeight - .MarginBottom)
         Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 4, mStartYofHeaderM, .PageHeight - .MarginBottom)
         Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 5, mStartYofHeaderM, .PageHeight - .MarginBottom)
         Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 6, mStartYofHeaderM, .PageHeight - .MarginBottom)
         Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 7, mStartYofHeaderM, .PageHeight - .MarginBottom)
         Call .NewPage
      End If
      .currentY = .PageHeight - .MarginBottom - CONST_FIX_HEIGHT
   
      '/* draw line column of last page */
      Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 1, mStartYofHeaderM, .currentY)
      Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 2, mStartYofHeaderM, .currentY)
      Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 3, mStartYofHeaderM, .currentY)
      Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 4, mStartYofHeaderM, .currentY)
      Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 5, mStartYofHeaderM, .currentY)
      Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 6, mStartYofHeaderM, .currentY)
      Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 7, mStartYofHeaderM, .currentY)
   
      mblPrintHeaderM = False
      mblPrintLeftLineM = False
   
      Call .DrawLine(.MarginLeft, .currentY, .PageWidth - .MarginRight, .currentY) 'bottom line of data
   
      .currentY = .currentY + 100
   
      Call .DrawLine(.MarginLeft, .currentY, .PageWidth - .MarginRight, .currentY) 'top line of signature
   
      .FontName = G_FONTNAMEBOTTOM
      .fontSize = 12 'G_FONTSIZEBOTTOM
      .fontBold = G_FONTBOLDBOTTOM
   
      pLastYofSignature = .currentY
      curPage = .CurrentPage
      mblnPrintHeader = False
   
      strFormat = CONST_FORMAT_FOOTER_FIX1 ' 4 cols
      strprint = "ลงชื่อ| ผู้เบิก|ลงชื่อ| ผู้อนุมัติให้เบิก|จ่ายได้ลงชื่อ| หัวหน้าพัสดุ|ลงบัญชีพัสดุเมื่อ" & VSP_NEW_LINE
      Call .AddTable(strFormat, "", strprint, mCol)
      Call CheckNewPageAfterAddtable(mVSP, pLastYofSignature, curPage, mLastYofHeader)
      Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 1, CDbl(pLastYofSignature), .currentY) 'left line
   
      pLastYofSignature = .currentY
      curPage = .CurrentPage
   
      strFormat = CONST_FORMAT_FOOTER_FIX2  ' 10 cols
      If mRequest_Name <> "" And mAPPROVE_NAME <> "" Then
         strprint = "|(" & mRequest_Name & ")|||(" & mAPPROVE_NAME & ")||(|" & "" & "|)|บัญชีพัสดุ" & VSP_NEW_LINE
      ElseIf mRequest_Name <> "" And mAPPROVE_NAME = "" Then
         strprint = "|(" & mRequest_Name & ")||(|" & mAPPROVE_NAME & "|)|(|" & "" & "|)|บัญชีพัสดุ" & VSP_NEW_LINE
      ElseIf mRequest_Name = "" And mAPPROVE_NAME <> "" Then
         strprint = "(|" & mRequest_Name & "|)||(" & mAPPROVE_NAME & ")||(|" & "" & "|)|บัญชีพัสดุ" & VSP_NEW_LINE
      Else
         strprint = "(|" & mRequest_Name & "|)|(|" & mAPPROVE_NAME & "|)|(|" & "" & "|)|บัญชีพัสดุ" & VSP_NEW_LINE
      End If
      Call .AddTable(strFormat, "", strprint, mCol, , , , , , , True)
      Call CheckNewPageAfterAddtable(mVSP, pLastYofSignature, curPage, mLastYofHeader)
      Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 1, CDbl(pLastYofSignature), .currentY) 'left line
  
      pLastYofSignature = .currentY
      curPage = .CurrentPage
  
      strFormat = CONST_FORMAT_FOOTER_FIX3 ' 8 cols
      strprint = "ตำแหน่ง" & "|" & mRequest_Position & "|ตำแหน่ง" & "|" & mAPPROVE_POSITION & "|วันที่|" & "" & "|รับของเมื่อ " & mRECEIVE_DATE & "|จำนวน  " & Format_Number(CStr(mCArrReportN.ItemCount), 0, True) & VSP_NEW_LINE
      Call .AddTable(strFormat, "", strprint, mCol, , , , , , , True)
      Call CheckNewPageAfterAddtable(mVSP, pLastYofSignature, curPage, mLastYofHeader)
      Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 1, CDbl(pLastYofSignature), .currentY) 'left line
   
      pLastYofSignature = .currentY
      curPage = .CurrentPage
   
      strFormat = CONST_FORMAT_FOOTER_FIX4 ' 8 cols
      strprint = "วันที่" & "|" & mRequest_Date & " |วันที่" & "|" & mAPPROVE_DATE & "|จ่ายเมื่อวันที่" & "|" & "" & "|ลงชื่อ |ผู้รับของ" & VSP_NEW_LINE
      Call .AddTable(strFormat, "", strprint, mCol)
      Call CheckNewPageAfterAddtable(mVSP, pLastYofSignature, curPage, mLastYofHeader)
      Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 1, CDbl(pLastYofSignature), .currentY) 'left line
   
      pLastYofSignature = .currentY
      curPage = .CurrentPage
      
      If Not mRECEIVE_NAME = "" Then
         strFormat = "<4|^!24|<4|^!24|<7|^!14|^!23" & VSP_NEW_LINE ' 7 cols
         strprint = "||||||" & "(" & mRECEIVE_NAME & ")|" & VSP_NEW_LINE
      Else
         strFormat = "<4|^!24|<4|^!24|<7|^!14|>2|^19|<!2" & VSP_NEW_LINE ' 9 cols
         strprint = "||||||(||)|" & VSP_NEW_LINE
      End If
      
      Call .AddTable(strFormat, "", strprint, mCol)
      Call CheckNewPageAfterAddtable(mVSP, pLastYofSignature, curPage, mLastYofHeader)
      
      Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 1, CDbl(pLastYofSignature), .currentY) 'left line
      'Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 1, 6)
   
      pLastYofSignature = .currentY
      curPage = .CurrentPage
   
      strFormat = CONST_FORMAT_FOOTER_FIX5 ' 6 cols
      strprint = "||ลงชื่อ|" & "" & "|คลังพัสดุ|ตำแหน่ง " & mRECEIVE_POSITION & VSP_NEW_LINE
      
      Call .AddTable(strFormat, "", strprint, mCol)
      Call CheckNewPageAfterAddtable(mVSP, pLastYofSignature, curPage, mLastYofHeader)
      
      Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 1, CDbl(pLastYofSignature), .currentY) 'left line
      Call .DrawLine(.MarginLeft, .currentY, .PageWidth - .MarginRight, .currentY) 'bottom line of data
   
      .EndDoc
   
      For page = 1 To .PageCount
         .StartOverlay page
         .currentY = mStartYofPageNo
         .currentX = (10.54 * 1440) '(10.45 * 1440)
         .FontName = G_FONTNAMEPAGEDATE
         .fontSize = 12 'G_FONTSIZEPAGEDATE
         .fontBold = G_FONTBOLDPAGEDATE
         .Text = .PageCount
           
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

   If Not mblnPrintHeader Then 'In case of newpage after Print signature
      Call mVSP.DrawLine(mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY) 'top line of signature
      mLastYofHeader = mVSP.currentY
      GoTo BEFORE_EXIT
   End If

   With mVSP
      
      .FontName = G_FONTNAMEHEADER
      .fontSize = 12 'G_FONTSIZEHEADER
      .fontBold = G_FONTBOLDHEADER
      
      Call .DrawLine(.MarginLeft, .currentY, .PageWidth - .MarginRight, .currentY) 'top line of header
   
      If mblPrintHeaderM = False Then
         mStartYofHeaderN = .currentY
   
         strFormat = CONST_FORMAT_TABLE_HEADER_N ' 11 cols
         strprint = "ลำดับ|รหัส|รหัส|หมายเลขอะไหล่|ชื่อ|รหัส|หน่วยนับ|จำนวน|วันที่เบิก-จ่าย|จำนวนที่จ่าย|ราคาหน่วยละ|ราคารวม" & VSP_NEW_LINE
         Call .AddTable(strFormat, "", strprint, mCol)
      
         Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 10, 10) 'line between head
   
         mStartYofHeaderN2 = .currentY
      
         strFormat = CONST_FORMAT_TABLE_HEADER2_N ' 12 cols
         strprint = "ที่|ระบบ|ยี่ห้อ|||ประเภท||ที่ขอเบิก|ครั้งสุดท้าย|จากคลัง|โดยซื้อใหม่|( บาท )|( บาท )|" & VSP_NEW_LINE
         Call .AddTable(strFormat, "", strprint, mCol)
      
         mLastYofPageN = .currentY 'if no data of N
      
      Else
         mStartYofHeaderM = .currentY
   
         strFormat = CONST_FORMAT_TABLE_HEADER_M ' 6 cols
         strprint = "ลำดับที่|ชนิด|ยี่ห้อ|รุ่น|หมายเลขอะไหล่|อื่นๆ" & VSP_NEW_LINE
         Call .AddTable(strFormat, "", strprint, mCol)
      
         mLastYofPageM = .currentY 'if no data of m
      End If
   
      Call .DrawLine(.MarginLeft, .currentY, .PageWidth - .MarginRight, .currentY) 'bottom line of header
   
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

   '   If mblPrintLeftLineM = False Then
   If mblPrintLeftLineN = True Then
      strFormat = CONST_FORMAT_LEFT_LINE
      Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 1, mStartYofHeaderN, mLastYofPageN)
   End If
   '   Else
   If mblPrintLeftLineM = True Then
      strFormat = CONST_FORMAT_LEFT_LINE
      Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 1, mStartYofHeaderM, mLastYofPageM)
   End If
   '   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_EndPage")
   err.Raise gErrhandler.LastErrNo, "mVSP_EndPage", gErrhandler.LastErrMsg
End Sub

Private Sub mVSP_NewPage()
   On Error GoTo ErrHandle

   Dim strFormat As String
   Dim strprint As String
   Dim LastY As Double
   Dim strTemp As String
   Dim strTempPeriod As String

   If Not mblnNewPage Then GoTo BEFORE_EXIT
   
   With mVSP

      .FontName = G_FONTNAMETOP
      .fontSize = G_FONTSIZETOP
      .fontBold = G_FONTBOLDTOP

      mStartYofRect = .currentY
   
      Debug.Print "mFLAG_STOCK_TYPE " & mFLAG_STOCK_TYPE
      Debug.Print "mFlag_For_Repair " & mFlag_For_Repair
      Debug.Print "mFLAG_FOR_JOB " & mFLAG_FOR_JOB
   
      strFormat = CONST_FORMAT_REPORT_HEADER1 ' 4 cols
   
      If mFLAG_STOCK_TYPE <> CONST_FLAG_STOCK_TYPE_1 Then
         strprint = "||แบบ พ.1-04|EB1" & VSP_NEW_LINE
         Call .AddTable(strFormat, "", strprint, mCol)
   
         Call DrawRectangle(mVSP, mCol, strFormat, mStartYofRect, .currentY, 4)
      End If
   
      LastY = .currentY
   
      If mFLAG_STOCK_TYPE = CONST_FLAG_STOCK_TYPE_1 Then
         strprint = "|" & REPORT_NAME2 & "||" & VSP_NEW_LINE
      Else 'case mFLAG_STOCK_TYPE= 2 or ""
         strprint = "|" & REPORT_NAME & "||" & VSP_NEW_LINE
      End If
      Call .AddTable(strFormat, "", strprint, mCol)
   
      strFormat = CONST_FORMAT_REPORT_HEADER5
      .FontName = G_FONTNAMEPAGEDATE
      .fontSize = 12 'G_FONTSIZEPAGEDATE
      .fontBold = G_FONTBOLDPAGEDATE
      .currentY = LastY
      If mFLAG_STOCK_TYPE = CONST_FLAG_STOCK_TYPE_1 Then
         strprint = mBudgetEquipTypeDesc & "|ศูนย์เครื่องจักรกล" & space$(2) & Format_OrgAddress(mORG_CODE_SCODE) & space$(1) & mOrg_Name & "|||" & VSP_NEW_LINE
      Else 'case mFLAG_STOCK_TYPE= 2 or ""
         strprint = mBudgetEquipTypeDesc & "|ศูนย์เครื่องจักรกล" & space$(2) & Format_OrgAddress(mORG_CODE_SCODE) & space$(1) & mOrg_Name & "||กรมทางหลวง|" & VSP_NEW_LINE
      End If
      Call .AddTable(strFormat, "", strprint, mCol)
   
      strFormat = CONST_FORMAT_REPORT_HEADER2
      If mFlag_For_Repair = CONST_FLAG_FOR_REPAIR_S Then
         If mFLAG_STOCK_TYPE = CONST_FLAG_STOCK_TYPE_1 Then
            strprint = "ยี่ห้อ" & space$(1) & mEQ_MAKE_NAME & "|รุ่น" & space$(1) & mEQ_MODEL_NAME & "||เลขที่" & space$(2) & mDOC_NO & "|" & VSP_NEW_LINE
         Else 'case mFLAG_STOCK_TYPE= 2 or ""
            strprint = "ยี่ห้อ" & space$(1) & mEQ_MAKE_NAME & "|รุ่น" & space$(1) & mEQ_MODEL_NAME & "||เลขที่" & space$(2) & mDOC_NO & "|เริ่มใช้ 1 มิ.ย. 2525" & VSP_NEW_LINE
         End If
      Else
         If mFLAG_FOR_JOB = CONST_FLAG_FOR_JOB_REPAIR Then
            If mFLAG_STOCK_TYPE = CONST_FLAG_STOCK_TYPE_1 Then
               strprint = "ยี่ห้อ" & space$(1) & mEQ_MAKE_NAME & "|รุ่น" & space$(1) & mEQ_MODEL_NAME & "|เลขที่ พ.6-01" & space$(2) & mP601 & "|เลขที่" & space$(2) & mDOC_NO & "|" & VSP_NEW_LINE
            Else 'case mFLAG_STOCK_TYPE = 2 Or ""
               strprint = "ยี่ห้อ" & space$(1) & mEQ_MAKE_NAME & "|รุ่น" & space$(1) & mEQ_MODEL_NAME & "|เลขที่ พ.6-01" & space$(2) & mP601 & "|เลขที่" & space$(2) & mDOC_NO & "|เริ่มใช้ 1 มิ.ย. 2525" & VSP_NEW_LINE
            End If
         ElseIf mFLAG_FOR_JOB = CONST_FLAG_FOR_JOB_LUBRICATE Then
            If mFLAG_STOCK_TYPE = CONST_FLAG_STOCK_TYPE_1 Then
               strprint = "ยี่ห้อ" & space$(1) & mEQ_MAKE_NAME & "|รุ่น" & space$(1) & mEQ_MODEL_NAME & "|เลขที่ พ.6-08" & space$(2) & mP608 & "|เลขที่" & space$(2) & mDOC_NO & "|" & VSP_NEW_LINE
            Else 'case mFLAG_STOCK_TYPE= 2 or ""
               strprint = "ยี่ห้อ" & space$(1) & mEQ_MAKE_NAME & "|รุ่น" & space$(1) & mEQ_MODEL_NAME & "|เลขที่ พ.6-08" & space$(2) & mP608 & "|เลขที่" & space$(2) & mDOC_NO & "|เริ่มใช้ 1 มิ.ย. 2525" & VSP_NEW_LINE
            End If
         End If
      End If
      Call .AddTable(strFormat, "", strprint, mCol)
   
      mStartYofPageNo = .currentY
   
      strFormat = CONST_FORMAT_REPORT_HEADER3 ' 5 cols
      If mFLAG_FOR_JOB = CONST_FLAG_FOR_JOB_REPAIR Then
         strprint = "หมายเลขเครื่องจักร" & space$(2) & mDOH_NO & "|เลขที่ พ.4-05" & space$(2) & mP405 & "|งวด" & space$(3) & mPeriod & "|วันที่" & space$(2) & mDOC_DATE & "|หน้าที่" & space$(2) & .CurrentPage & space$(1) & "ของ" & space$(7) & "หน้า" & VSP_NEW_LINE
      Else 'case mFLAG_FOR_JOB = L
         If mFLAG_STOCK_TYPE = CONST_FLAG_STOCK_TYPE_1 Then
            strprint = "หมายเลขเครื่องจักร" & space$(2) & mDOH_NO & "|" & CONST_FLAG_STOCK_TYPE_1_DESC & "|งวด" & space$(3) & mPeriod & "|วันที่" & space$(2) & mDOC_DATE & "|หน้าที่" & space$(2) & .CurrentPage & space$(1) & "ของ" & space$(7) & "หน้า" & VSP_NEW_LINE
         ElseIf mFLAG_STOCK_TYPE = CONST_FLAG_STOCK_TYPE_2 Then
            strprint = "หมายเลขเครื่องจักร" & space$(2) & mDOH_NO & "|" & CONST_FLAG_STOCK_TYPE_2_DESC & "|งวด" & space$(3) & mPeriod & "|วันที่" & space$(2) & mDOC_DATE & "|หน้าที่" & space$(2) & .CurrentPage & space$(1) & "ของ" & space$(7) & "หน้า" & VSP_NEW_LINE
         Else
            strprint = "หมายเลขเครื่องจักร" & space$(2) & mDOH_NO & "||งวด" & space$(3) & mPeriod & "|วันที่" & space$(2) & mDOC_DATE & "|หน้าที่" & space$(2) & .CurrentPage & space$(1) & "ของ" & space$(7) & "หน้า" & VSP_NEW_LINE
         End If
      End If
      Call .AddTable(strFormat, "", strprint, mCol)
   
      strFormat = CONST_FORMAT_REPORT_HEADER4
      If mFlag_Same_Org = FLAG_Y Then
         strTemp = "เบิกภายในหน่วยงาน"
      Else
         strTemp = "เบิกข้ามหน่วยงาน"
      End If
   
      If Val(mPeriod) > 1 And Val(mPeriod) < 12 Then
         strTempPeriod = "12"
      ElseIf Val(mPeriod) > 13 And Val(mPeriod) < 24 Then
         strTempPeriod = "24"
      End If
   
      strprint = strTemp & space$(1) & "||ปีงบประมาณ" & space$(2) & mBUDGET_YEAR & space$(2) & "งานพัสดุ" & space$(2) & strTempPeriod & "|สำเนาฉบับที่" & VSP_NEW_LINE
      Call .AddTable(strFormat, "", strprint, mCol)
   
      .currentY = .currentY + 200

      PrintHeader
   
      .FontName = G_FONTNAMEDETAIL
      .fontSize = 12 'G_FONTSIZEDETAIL
      .fontBold = G_FONTBOLDDETAIL
   
   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_NewPage")
   err.Raise gErrhandler.LastErrNo, "mVSP_NewPage", gErrhandler.LastErrMsg

End Sub

