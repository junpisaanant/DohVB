VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSF403"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Implements clsReport
Private Const MODULE_NAME As String = "clsRptEMSF403"
Private Const REPORT_NAME As String = "ค่าเครื่องจักรกลของกรมทางหลวง"
Private Const REPORT_NAME2 As String = "บันทึกงานซ่อม หรือ บริการส่วนเอกชน"

Private Enum ENUM_PRINT_TYPE
   TYPE2 = 0
   TYPE3
   END_DETAIL
End Enum
Private mLastIndexType2 As Long
Private mLastIndexType3 As Long

Private WithEvents mVSP As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mParam As New Collection
Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean
Private mdteNow As Date
Private mCArrReportN As CGrdArray
Private mCArrReportP As CGrdArray
Private mCArrReportQ As CGrdArray

Private mCol() As Long

Private mBudgetEquipTypeDesc  As String


Private mLastYofPage As Double 'Y position after print record each page
Private mStartYofRect As Double 'Y position of draw Recttangle
Private mStartYofHeader As Double
Private mStartYofHeader2 As Double
Private mblPrintLeftLine As Boolean
Private mStartYofPageNo As Double

Private Const CONST_SERVICE_OPTION_ENTER = "E"
Private Const CONST_SERVICE_OPTION_SEARCH = "S"

Private Const CONST_PRIVATE_FLAG_JOB_LUBRICATE = "L"
Private Const CONST_PRIVATE_FLAG_JOB_REPAIR = "R"

Private Const CONST_PRIVATE_FLAG_PART = "P"
Private Const CONST_PRIVATE_FLAG_REPAIR = "R"

'/* variable for service E4_GetServicePrivate return */
Private mSERVICE_PRIVATE_ID As String
Private mSERVICE_PRIVATE_DOC_NO As String
Private mFLAG_FOR_JOB As String
Private mSERVICE_TABLE_ID As String
Private mSERVICE_TABLE_DOC_NO As String
Private mREPAIR_REQ_ID As String
Private mREPAIR_REQ_DOC_NO As String
Private mREPAIR_ORDER_ID As String
Private mREPAIR_ORDER_DOC_NO As String
Private mDOH_ID As String
Private mDOH_NO As String
Private mEQ_MAKE_CODE As String
Private mEQ_MAKE_NAME As String
Private mEQ_MODEL_CODE As String
Private mEQ_MODEL_NAME As String
Private mOrg_ID As String
Private mORG_CODE_SCODE As String
Private mOrg_Name As String
Private mSTART_DATE As String
Private mPeriod As String
Private mP126_NO_IN As String
Private mP126_NO_OUT As String
Private mDOC_STATUS As String
Private mCREATE_USER As String
Private mCREATE_DATETIME As String
Private mUPDATE_USER As String
Private mUPDATE_DATETIME As String

Private mCOMPANY_NAME As String
Private mCOMPANY_ADDR As String
Private mCOMPANY_TEL As String
Private mCOMPANY_MGR As String
Private mREPAIR_BOSS_NAME As String
Private mREPAIR_BOSS_DATE As String
Private mCLOSE_NAME As String
Private mCLOSE_DATE As String
Private mFLAG_OBSTACLE As String
Private mOBSTACLE As String
Private mSP_ID As String
Private mSP_DESC As String
Private mOTHER_PRICE As String

Private mREPORT_NAME As String
Private mREPORT_POS As String
Private mAPPROVE_NAME As String
Private mAPPROVE_POS As String


Private Const CONST_N_COLCOUNT = 5
Private Const CONST_N_REPAIR_DESC = 0
Private Const CONST_N_EQ_SYSTEM_ID = 1
Private Const CONST_N_EQ_SYSTEM_CODE = 2
Private Const CONST_N_EQ_SYSTEM_NAME = 3
Private Const CONST_N_SERVICE_CODE = 4
'Private Const CONST_N_SP_ID = 5
'Private Const CONST_N_SP_DESC = 6

Private Const CONST_P_COLCOUNT = 13
Private Const CONST_P_PART_PAY_ID = 0
Private Const CONST_P_PART_REQ_ID = 1
Private Const CONST_P_PART_REQ_DOC_NO = 2
Private Const CONST_P_PART_ID = 3
Private Const CONST_P_MAKE_CODE = 4
Private Const CONST_P_MAKE_NAME = 5
Private Const CONST_P_PART_CODE = 6
Private Const CONST_P_PART_NAME = 7
Private Const CONST_P_PART_TYPE_ID = 8
Private Const CONST_P_PART_TYPE_CODE = 9
Private Const CONST_P_PART_TYPE_NAME = 10
Private Const CONST_P_SEND_QUANTITY = 11
Private Const CONST_P_UNIT_PRICE = 12

Private Const CONST_Q_COLCOUNT = 7
Private Const CONST_Q_FLAG_PART = 0
Private Const CONST_Q_SERVICE_PRIVATE_DESC = 1
Private Const CONST_Q_PART_NO = 2
Private Const CONST_Q_PART_QUANTITY = 3
Private Const CONST_Q_PART_CODE = 4
Private Const CONST_Q_PRICE = 5
Private Const CONST_Q_FINISH_DATE = 6




Private Sub Class_Initialize()
On Error GoTo ErrHandle
   
   mblnPrintHeader = True
   mblnNewPage = True
   mdteNow = Now
   
   Set mCArrReportN = New CGrdArray
   Set mCArrReportP = New CGrdArray
   Set mCArrReportQ = New CGrdArray
   
   mCArrReportN.init (CONST_N_COLCOUNT)
   mCArrReportP.init (CONST_P_COLCOUNT)
   mCArrReportQ.init (CONST_Q_COLCOUNT)
   
   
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

Private Function clsReport_ExcelPrint(errCode As Long) As Boolean
End Function

Private Function clsReport_Previews(errCode As Long) As Boolean
On Error GoTo ErrHandle
   If mVSP Is Nothing Then Exit Function
   clsReport_Previews = Previews(errCode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Previews")
   err.Raise gErrhandler.LastErrNo, "clsReport_Previews", gErrhandler.LastErrMsg

End Function

Private Function clsReport_Prints(errCode As Long) As Boolean
On Error GoTo ErrHandle
   If mVSP Is Nothing Then Exit Function
   clsReport_Prints = Prints(errCode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Prints")
   err.Raise gErrhandler.LastErrNo, "clsReport_Prints", gErrhandler.LastErrMsg

End Function






Private Function Previews(errCode As Long) As Boolean
On Error GoTo ErrHandle
   Previews = Operate(True, errCode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Previews")
   err.Raise gErrhandler.LastErrNo, "Previews", gErrhandler.LastErrMsg
End Function

Private Function Prints(errCode As Long) As Boolean
On Error GoTo ErrHandle
   Prints = Operate(False, errCode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Prints")
   err.Raise gErrhandler.LastErrNo, "Prints", gErrhandler.LastErrMsg

End Function

Private Function GetData(errCode As Long) As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim lngSout As Long
   Dim Rowcount As Long
   
   Dim i As Long
   Dim pDataN() As String
   Dim pDataP() As String
   Dim pDataQ() As String


   GetData = False

   mCArrReportN.Clear
   mCArrReportP.Clear
   mCArrReportQ.Clear
   mLastIndexType2 = 0
   mLastIndexType3 = 0
   pSASD = gSASc.SASDAlloc

   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   
   'input Data
   If Not SASDAddVar(gSASc, pSASD, "SERVICE_OPTION", mParam("SERVICE_OPTION")) Then GoTo BEFORE_EXIT
   
   Select Case mParam("SERVICE_OPTION")
   Case CONST_SERVICE_OPTION_ENTER
      If Not SASDAddVar(gSASc, pSASD, "DOC_NO", mParam("DOC_NO")) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", mParam("BUDGET_EQUIP_TYPE")) Then GoTo BEFORE_EXIT
   Case CONST_SERVICE_OPTION_SEARCH
      If Not SASDAddVar(gSASc, pSASD, "SERVICE_PRIVATE_ID", mParam("SERVICE_PRIVATE_ID")) Then GoTo BEFORE_EXIT
   End Select
   
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", mParam("ORG_ID")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_CENTER", mParam("ORG_CENTER")) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSASc, "E4_GetServicePrivate", pSASD, lngSout) Then GoTo BEFORE_EXIT
   
   If Not SASDShow_Return_List(gSASc, pSASD) Then
      GoTo BEFORE_EXIT
   End If

   mSERVICE_PRIVATE_ID = gSASc.SASDGetValue(lngSout, "SERVICE_PRIVATE_ID")
   mSERVICE_PRIVATE_DOC_NO = gSASc.SASDGetValue(lngSout, "SERVICE_PRIVATE_DOC_NO")
   
   mFLAG_FOR_JOB = gSASc.SASDGetValue(lngSout, "FLAG_FOR_JOB")
   Select Case mFLAG_FOR_JOB
   Case CONST_PRIVATE_FLAG_JOB_LUBRICATE
      mSERVICE_TABLE_ID = gSASc.SASDGetValue(lngSout, "SERVICE_TABLE_ID")
      mSERVICE_TABLE_DOC_NO = gSASc.SASDGetValue(lngSout, "SERVICE_TABLE_DOC_NO") '608
   Case CONST_PRIVATE_FLAG_JOB_REPAIR
      mREPAIR_REQ_ID = gSASc.SASDGetValue(lngSout, "REPAIR_REQ_ID")
      mREPAIR_REQ_DOC_NO = gSASc.SASDGetValue(lngSout, "REPAIR_REQ_DOC_NO") '601
      mREPAIR_ORDER_ID = gSASc.SASDGetValue(lngSout, "REPAIR_ORDER_ID")
      mREPAIR_ORDER_DOC_NO = gSASc.SASDGetValue(lngSout, "REPAIR_ORDER_DOC_NO") '405
   End Select
   
   
   mDOH_ID = gSASc.SASDGetValue(lngSout, "DOH_ID")
   mDOH_NO = Format_Machine(gSASc.SASDGetValue(lngSout, "DOH_NO"), True)
   mEQ_MAKE_CODE = gSASc.SASDGetValue(lngSout, "EQ_MAKE_CODE")
   mEQ_MAKE_NAME = gSASc.SASDGetValue(lngSout, "EQ_MAKE_NAME")
   mEQ_MODEL_CODE = gSASc.SASDGetValue(lngSout, "EQ_MODEL_CODE")
   mEQ_MODEL_NAME = gSASc.SASDGetValue(lngSout, "EQ_MODEL_NAME")
   mSP_ID = gSASc.SASDGetValue(lngSout, "SP_ID")
   mSP_DESC = gSASc.SASDGetValue(lngSout, "SP_DESC")
   mOrg_ID = gSASc.SASDGetValue(lngSout, "ORG_ID")
   mORG_CODE_SCODE = Format_OrgAddress(gSASc.SASDGetValue(lngSout, "ORG_CODE_SCODE"), True)
   mOrg_Name = gSASc.SASDGetValue(lngSout, "ORG_NAME")
   mSTART_DATE = ThaiShortDate(gSASc.SASDGetValue(lngSout, "START_DATE"))
   mPeriod = gSASc.SASDGetValue(lngSout, "PERIOD")
   mP126_NO_IN = gSASc.SASDGetValue(lngSout, "P126_NO_IN")
   mP126_NO_OUT = gSASc.SASDGetValue(lngSout, "P126_NO_OUT")
   mCREATE_USER = gSASc.SASDGetValue(lngSout, "CREATE_USER")
   mCREATE_DATETIME = UserDateToThai(gSASc.SASDGetValue(lngSout, "CREATE_DATETIME"))
   mUPDATE_USER = gSASc.SASDGetValue(lngSout, "UPDATE_USER")
   mUPDATE_DATETIME = UserDateToThai(gSASc.SASDGetValue(lngSout, "UPDATE_DATETIME"))
   mCOMPANY_NAME = gSASc.SASDGetValue(lngSout, "COMPANY_NAME")
   mCOMPANY_ADDR = gSASc.SASDGetValue(lngSout, "COMPANY_ADDR")
   mCOMPANY_TEL = gSASc.SASDGetValue(lngSout, "COMPANY_TEL")
   mCOMPANY_MGR = gSASc.SASDGetValue(lngSout, "COMPANY_MGR")
   mREPAIR_BOSS_NAME = gSASc.SASDGetValue(lngSout, "REPAIR_BOSS_NAME")
   mREPAIR_BOSS_DATE = UserDateToThai(gSASc.SASDGetValue(lngSout, "REPAIR_BOSS_DATE"))
   mOTHER_PRICE = gSASc.SASDGetValue(lngSout, "OTHER_PRICE")
   
   mREPORT_NAME = SASDGetValue(gSASc, lngSout, "REPORT_NAME")
   mREPORT_POS = SASDGetValue(gSASc, lngSout, "REPORT_POSITION")
   mAPPROVE_NAME = SASDGetValue(gSASc, lngSout, "APPROVE_NAME")
   mAPPROVE_POS = SASDGetValue(gSASc, lngSout, "APPROVE_POSITION")
   
   mDOC_STATUS = gSASc.SASDGetValue(lngSout, "DOC_STATUS")
   
   If mDOC_STATUS = gReqStatus.Close Then
      mFLAG_OBSTACLE = gSASc.SASDGetValue(lngSout, "FLAG_OBSTACLE")
      If mFLAG_OBSTACLE = FLAG_Y Then
         mCLOSE_DATE = ThaiShortDate(gSASc.SASDGetValue(lngSout, "CLOSE_DATE"))
      Else
         mOBSTACLE = gSASc.SASDGetValue(lngSout, "OBSTACLE")
         mCLOSE_DATE = ThaiShortDate(gSASc.SASDGetValue(lngSout, "CLOSE_DATE"))
      End If
   End If
   
   mCLOSE_NAME = gSASc.SASDGetValue(lngSout, "CLOSE_NAME")

   Rowcount = val(gSASc.SASDGetValue(lngSout, "ROW_COUNT_N"))
   ReDim pDataN(CONST_N_COLCOUNT - 1) As String

   For i = 0 To Rowcount - 1
      pDataN(CONST_N_REPAIR_DESC) = SASDGetValue_Array(gSASc, lngSout, "N_REPAIR_DESC", i)
      pDataN(CONST_N_EQ_SYSTEM_CODE) = SASDGetValue_Array(gSASc, lngSout, "N_EQ_SYSTEM_CODE", i)
      pDataN(CONST_N_SERVICE_CODE) = SASDGetValue_Array(gSASc, lngSout, "N_SERVICE_CODE", i)
      pDataN(CONST_N_EQ_SYSTEM_ID) = SASDGetValue_Array(gSASc, lngSout, "N_EQ_SYSTEM_ID", i)
      pDataN(CONST_N_EQ_SYSTEM_NAME) = SASDGetValue_Array(gSASc, lngSout, "N_EQ_SYSTEM_NAME", i)
      mCArrReportN.Add pDataN
   Next i

   
   Rowcount = val(gSASc.SASDGetValue(lngSout, "ROW_COUNT_P"))
   ReDim pDataP(CONST_P_COLCOUNT - 1) As String

   For i = 0 To Rowcount - 1
      pDataP(CONST_P_PART_REQ_DOC_NO) = SASDGetValue_Array(gSASc, lngSout, "P_PART_REQ_DOC_NO", i)
      pDataP(CONST_P_MAKE_CODE) = SASDGetValue_Array(gSASc, lngSout, "P_MAKE_CODE", i)
      pDataP(CONST_P_PART_CODE) = SASDGetValue_Array(gSASc, lngSout, "P_PART_CODE", i)
      pDataP(CONST_P_PART_NAME) = SASDGetValue_Array(gSASc, lngSout, "P_PART_NAME", i)
      pDataP(CONST_P_PART_TYPE_CODE) = SASDGetValue_Array(gSASc, lngSout, "P_PART_TYPE_CODE", i)
      pDataP(CONST_P_SEND_QUANTITY) = SASDGetValue_Array(gSASc, lngSout, "P_SEND_QUANTITY", i)
      pDataP(CONST_P_UNIT_PRICE) = SASDGetValue_Array(gSASc, lngSout, "P_UNIT_PRICE", i)
      pDataP(CONST_P_PART_REQ_ID) = SASDGetValue_Array(gSASc, lngSout, "P_PART_REQ_ID", i)
      pDataP(CONST_P_PART_ID) = SASDGetValue_Array(gSASc, lngSout, "P_PART_ID", i)
      pDataP(CONST_P_MAKE_NAME) = SASDGetValue_Array(gSASc, lngSout, "P_MAKE_NAME", i)
      pDataP(CONST_P_PART_TYPE_ID) = SASDGetValue_Array(gSASc, lngSout, "P_PART_TYPE_ID", i)
      pDataP(CONST_P_PART_TYPE_NAME) = SASDGetValue_Array(gSASc, lngSout, "P_PART_TYPE_NAME", i)
      pDataP(CONST_P_PART_PAY_ID) = SASDGetValue_Array(gSASc, lngSout, "P_PART_PAY_ID", i)
      mCArrReportP.Add pDataP
   Next i

 
   Rowcount = val(gSASc.SASDGetValue(lngSout, "ROW_COUNT_Q"))
   ReDim pDataQ(CONST_Q_COLCOUNT - 1) As String

   For i = 0 To Rowcount - 1
      pDataQ(CONST_Q_FLAG_PART) = SASDGetValue_Array(gSASc, lngSout, "Q_FLAG_PART", i)
      pDataQ(CONST_Q_PART_QUANTITY) = SASDGetValue_Array(gSASc, lngSout, "Q_PART_QUANTITY", i)
      pDataQ(CONST_Q_FINISH_DATE) = UserDateToThai(SASDGetValue_Array(gSASc, lngSout, "Q_FINISH_DATE", i))
      pDataQ(CONST_Q_PART_NO) = SASDGetValue_Array(gSASc, lngSout, "Q_PART_NO", i)
      pDataQ(CONST_Q_PART_CODE) = SASDGetValue_Array(gSASc, lngSout, "Q_PART_CODE", i)
      pDataQ(CONST_Q_SERVICE_PRIVATE_DESC) = SASDGetValue_Array(gSASc, lngSout, "Q_SERVICE_PRIVATE_DESC", i)
      pDataQ(CONST_Q_PRICE) = SASDGetValue_Array(gSASc, lngSout, "Q_PRICE", i)
      
      If pDataQ(CONST_Q_FLAG_PART) = CONST_PRIVATE_FLAG_PART Then
         mLastIndexType2 = i + 1
      Else
         mLastIndexType3 = i + 1
      End If
      
      mCArrReportQ.Add pDataQ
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

Private Function Operate(blnPreview As Boolean, errCode As Long) As Boolean
On Error GoTo ErrHandle
Dim strFormat  As String
Dim strprint As String
Dim i As Long
Dim lngMaxRecord As Long

Dim blPrintType1 As Boolean
Dim blPrintType2 As Boolean
Dim blPrintType3 As Boolean
Dim rowN As Long
Dim rowP As Long
Dim rowQ As Long
Dim LastY As Double
Dim LastYTmp As Double
Dim startYRemark As Double
Dim sumPart As Double
Dim sumRepair As Double
Dim page As Integer
Dim strPrintN As String
Dim strPrintP As String
Dim strPrintQ As String
Dim lastYofN As Double
Dim LastYofP As Double
Dim lastYofQ As Double
Dim startYOfN As Double
Dim dFirstRow As Double
Dim dBFAddN As Double
Dim penStyle As PenStyleSettings
Dim dblTextHeight As Double
Dim qIndex As Long
Dim lastQIndex As Long
Dim ePrintType As ENUM_PRINT_TYPE

Dim strPartDesc1 As String
Dim strPartDesc2 As String
Dim strPartDesc3 As String
Dim blnLeftColNewPage As Boolean
Dim blnRightColNewPage As Boolean
Dim blnNewPage As Boolean


   Operate = False
      
   If Not GetData(errCode) Then GoTo BEFORE_EXIT
      
With mVSP
   ePrintType = TYPE2
   .PaperSize = pprA4
   .Orientation = orLandscape
   .MarginLeft = G_MARGINLEFT
   .MarginRight = G_MARGINRIGHT
   .MarginTop = G_MARGINTOP
   .MarginBottom = G_MARGINBOTTOM
   
   .newlineSymbol = VSP_NEW_LINE
   .TableSep = VSP_TABLE_SEP
   
   .StartDoc (True)

   penStyle = .penStyle

   .FontName = G_FONTNAMEDETAIL
   .FontSize = 12 'G_FONTSIZEDETAIL
   .FontBold = G_FONTBOLDDETAIL
   
'   lngMaxRecord = MaxRecord(mCArrReportN, mCArrReportP, mCArrReportQ)
   If mCArrReportN.ItemCount >= (mCArrReportP.ItemCount + mCArrReportQ.ItemCount) Then
      lngMaxRecord = mCArrReportN.ItemCount
   Else
      lngMaxRecord = mCArrReportP.ItemCount + mCArrReportQ.ItemCount
   End If
   
   strFormat = "^!4|<!17|^!4|^!4|<!1|<!8|<!14|<!10|>!6|^!4|>!7|>!7|^!7|^!7" & VSP_NEW_LINE '14 cols
   
   
   mblPrintLeftLine = True
   
   dFirstRow = .currentY
   startYOfN = .currentY
   lastYofN = .currentY
   LastYofP = .currentY
   lastYofQ = .currentY
   
   blnNewPage = False
   strPartDesc1 = ""
   strPartDesc2 = ""
   strPartDesc3 = ""
   rowN = 1
   rowP = 1
   rowQ = 1
   lastQIndex = rowQ
   While ((rowN <= mCArrReportN.ItemCount) Or (rowP <= mCArrReportP.ItemCount) Or (rowQ <= mCArrReportQ.ItemCount))
      '/* Prin N
      If Not blnLeftColNewPage Then
         strPrintN = IIf(Len(mCArrReportN(rowN, CONST_N_REPAIR_DESC)) > 0, rowN, "") & "|" & _
                  mCArrReportN(rowN, CONST_N_REPAIR_DESC) & "|" & _
                  mCArrReportN(rowN, CONST_N_EQ_SYSTEM_CODE) & "|" & _
                  mCArrReportN(rowN, CONST_N_SERVICE_CODE) & "|||" & _
                  "|||||||" & VSP_NEW_LINE
      
         .currentY = lastYofN
         dBFAddN = .currentY
         blnLeftColNewPage = CalAndAddTable(strFormat, strPrintN, dblTextHeight, "0|0.9|0|0|0|0|0|0|0|0|0|0|0|0")
         If Not blnLeftColNewPage Then
            lastYofN = .currentY
            strPrintN = ""
         End If

         rowN = rowN + 1
      End If
      '/* Print P */
      If Not blPrintType1 Then
         .currentY = startYOfN
         strPrintP = "||||||" & _
              "1.อะไหล่ที่ส่งไปกับเครื่องจักร" & "||||||||" & VSP_NEW_LINE

         blnRightColNewPage = CalAndAddTable(strFormat, strPrintP, dblTextHeight)
         If blnRightColNewPage Then
            strPartDesc1 = strPrintP
         Else
            LastYofP = .currentY
         End If
         strPrintP = ""
         
         blPrintType1 = True
      End If
      
      If rowP <= mCArrReportP.ItemCount Then
            .currentY = LastYofP
            strPrintP = "|||||" & _
                mCArrReportP(rowP, CONST_P_PART_REQ_DOC_NO) & "|" & _
                mCArrReportP(rowP, CONST_P_PART_NAME) & "|" & _
                mCArrReportP(rowP, CONST_P_PART_CODE) & "|" & _
                Format(mCArrReportP(rowP, CONST_P_SEND_QUANTITY), "#,##0") & "|" & _
                mCArrReportP(rowP, CONST_P_PART_TYPE_CODE) & "|" & _
                Format(val(Format(mCArrReportP(rowP, CONST_P_UNIT_PRICE), "###0.00")) * val(Format(mCArrReportP(rowP, CONST_P_SEND_QUANTITY), "###0.00")), "#,##0.00") & "|" & _
                "||" & VSP_NEW_LINE
                
         If Not blnRightColNewPage Then
            blnRightColNewPage = CalAndAddTable(strFormat, strPrintP, dblTextHeight, "0|0|0|0|0|0|0.90|0|0|0|0|0|0|0")
            If Not blnRightColNewPage Then
               LastYofP = .currentY
               strPrintP = ""
            End If

            rowP = rowP + 1
         End If
      ElseIf ePrintType <> END_DETAIL Then '/* Print Q */
         If blPrintType2 = False Then
            .currentY = LastYofP
            strPrintQ = "||||||" & _
                 "2.อะไหล่จากการจ้าง" & "||||||||" & VSP_NEW_LINE

            If Not blnRightColNewPage Then
               blnRightColNewPage = CalAndAddTable(strFormat, strPrintQ, dblTextHeight)
               If blnRightColNewPage Then
                  strPartDesc2 = strPrintQ
               Else
                  lastYofQ = .currentY
               End If
            Else
               strPartDesc2 = strPrintQ
               lastYofQ = .currentY
            End If
            strPrintQ = ""
            
            blPrintType2 = True
            
            If mLastIndexType2 <= 0 Then
               ePrintType = TYPE3
            End If
         End If

         If Not blnRightColNewPage Then
            For qIndex = lastQIndex To mCArrReportQ.ItemCount
               If mCArrReportQ(qIndex, CONST_Q_FLAG_PART) = CONST_PRIVATE_FLAG_PART And ePrintType = TYPE2 Then
                  Exit For
               ElseIf mCArrReportQ(qIndex, CONST_Q_FLAG_PART) = CONST_PRIVATE_FLAG_REPAIR And ePrintType = TYPE3 Then  'difference flag part then print flag R
                  Exit For
               End If
            Next qIndex
            
            lastQIndex = qIndex + 1

            .currentY = lastYofQ
            
            If mCArrReportQ(qIndex, CONST_Q_FLAG_PART) = CONST_PRIVATE_FLAG_PART And ePrintType = TYPE2 Then 'cause data order by flag part then print flag P first
               strPrintQ = "||||||" & _
                       mCArrReportQ(qIndex, CONST_Q_SERVICE_PRIVATE_DESC) & "|" & _
                       mCArrReportQ(qIndex, CONST_Q_PART_NO) & "|" & _
                       Format(mCArrReportQ(qIndex, CONST_Q_PART_QUANTITY), "#,##0") & "|" & _
                       mCArrReportQ(qIndex, CONST_Q_PART_CODE) & "|" & _
                       Format(mCArrReportQ(qIndex, CONST_Q_PRICE), "#,##0.00") & "|" & _
                        "|" & _
                       mCArrReportQ(qIndex, CONST_Q_FINISH_DATE) & "|" & VSP_NEW_LINE
               
               blnRightColNewPage = CalAndAddTable(strFormat, strPrintQ, dblTextHeight, "0|0|0|0|0|0|0.90|0|0|0|0|0|0|0")
               
               If Not blnRightColNewPage Then
                  lastYofQ = .currentY
                  strPrintQ = ""
               End If
               
               sumPart = sumPart + val(Format(mCArrReportQ(qIndex, CONST_Q_PRICE), "###0.00"))
               
               If qIndex = mLastIndexType2 Then
                  qIndex = 0
                  lastQIndex = 1
                  ePrintType = TYPE3
               End If
               
               rowQ = rowQ + 1
            ElseIf mCArrReportQ(qIndex, CONST_Q_FLAG_PART) = CONST_PRIVATE_FLAG_REPAIR And ePrintType = TYPE3 Then  'difference flag part then print flag R
               If blPrintType3 = False Then
                  strPrintQ = "||||||" & _
                       "3.รายการปรับซ่อม" & "||||||||" & VSP_NEW_LINE
                  
                  If Not blnRightColNewPage Then
                     blnRightColNewPage = CalAndAddTable(strFormat, strPrintQ, dblTextHeight)
                     If blnRightColNewPage Then
                        strPartDesc3 = strPrintQ
                     Else
                        lastYofQ = .currentY
                     End If
                  Else
                     strPartDesc3 = strPrintQ
                     lastYofQ = .currentY
                  End If
                  strPrintQ = ""
                  
                  blPrintType3 = True
               End If
               
               strPrintQ = "||||||" & _
                       mCArrReportQ(qIndex, CONST_Q_SERVICE_PRIVATE_DESC) & "|" & _
                       mCArrReportQ(qIndex, CONST_Q_PART_NO) & "|" & _
                       Format(mCArrReportQ(qIndex, CONST_Q_PART_QUANTITY), "#,##0") & "|" & _
                       mCArrReportQ(qIndex, CONST_Q_PART_CODE) & "|" & _
                        "|" & _
                       Format(mCArrReportQ(qIndex, CONST_Q_PRICE), "#,##0.00") & "|" & _
                       mCArrReportQ(qIndex, CONST_Q_FINISH_DATE) & "|" & VSP_NEW_LINE
                       
               blnRightColNewPage = CalAndAddTable(strFormat, strPrintQ, dblTextHeight, "0|0|0|0|0|0|0.90|0|0|0|0|0|0|0")
               
               If Not blnRightColNewPage Then
                  lastYofQ = .currentY
                  strPrintQ = ""
               End If
                       
               sumRepair = sumRepair + val(Format(mCArrReportQ(qIndex, CONST_Q_PRICE), "###0.00"))
               
               If qIndex = mLastIndexType3 Then
                  qIndex = 0
                  lastQIndex = 1
                  ePrintType = END_DETAIL
               End If
            
               rowQ = rowQ + 1
            End If
         
            If (ePrintType = TYPE3 Or mLastIndexType2 = 0) And mLastIndexType3 = 0 And blPrintType3 = False Then
               strPrintQ = "||||||" & "3.รายการปรับซ่อม" & "||||||||" & VSP_NEW_LINE
               
               If Not blnRightColNewPage Then
                  blnRightColNewPage = CalAndAddTable(strFormat, strPrintQ, dblTextHeight)
                  If blnRightColNewPage Then
                     strPartDesc3 = strPrintQ
                  Else
                     lastYofQ = .currentY
                  End If
               Else
                  strPartDesc3 = strPrintQ
                  lastYofQ = .currentY
               End If
               strPrintQ = ""
               
               blPrintType3 = True
               ePrintType = END_DETAIL
            End If
         End If
      End If
      
      If blnLeftColNewPage And blnRightColNewPage Then
         .NewPage
         blnNewPage = True
      ElseIf blnLeftColNewPage And ((mCArrReportP.ItemCount > 0 And rowP > mCArrReportP.ItemCount) Or (mCArrReportQ.ItemCount > 0 And rowQ > mCArrReportQ.ItemCount) Or (mCArrReportP.ItemCount = 0 And mCArrReportQ.ItemCount = 0)) Then
         .NewPage
         blnNewPage = True
      ElseIf blnRightColNewPage And ((mCArrReportN.ItemCount > 0 And rowN > mCArrReportN.ItemCount) Or (mCArrReportN.ItemCount = 0)) Then
         .NewPage
         blnNewPage = True
      Else
         blnNewPage = False
      End If
      
      If blnNewPage Then
         dFirstRow = .currentY
         startYOfN = .currentY
         lastYofN = .currentY
         LastYofP = .currentY
         lastYofQ = .currentY
         
         If blnLeftColNewPage Then
            If strPrintN <> "" Then
               Call .AddTable_MAdj(strFormat, strPrintN, mCol, "0|0.90|0|0|0|0|0|0|0|0|0|0|0|0")
               lastYofN = .currentY
            End If
         End If
         
         If blnRightColNewPage Then
            If strPartDesc1 <> "" Then
               Call .AddTable(strFormat, "", strPartDesc1, mCol)
               LastYofP = .currentY
            End If
            
            If strPrintP <> "" Then
               .currentY = LastYofP
               Call .AddTable_MAdj(strFormat, strPrintP, mCol, "0|0|0|0|0|0|0.90|0|0|0|0|0|0|0")
               LastYofP = .currentY
            End If
            
            If LastYofP > lastYofQ Then
               .currentY = LastYofP
            Else
               .currentY = lastYofQ
            End If
            
            If strPartDesc2 <> "" Then
               Call .AddTable(strFormat, "", strPartDesc2, mCol)
               lastYofQ = .currentY
            End If
            
            If strPartDesc3 <> "" Then
               Call .AddTable(strFormat, "", strPartDesc3, mCol)
               lastYofQ = .currentY
            End If
            
            If strPrintQ <> "" Then
               Call .AddTable_MAdj(strFormat, strPrintQ, mCol, "0|0|0|0|0|0|0.90|0|0|0|0|0|0|0")
               lastYofQ = .currentY
            End If
            
         End If
         
         blnLeftColNewPage = False
         blnRightColNewPage = False
         blnNewPage = False
      End If
   Wend
   
   If blPrintType2 = False Then
'     .penStyle = psDot
'      Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 7, 12) 'line bottom of Type1
'      .penStyle = penStyle
   
      strPrintQ = "||||||" & _
           "2.อะไหล่จากการจ้าง" & "||||||||" & VSP_NEW_LINE
      blPrintType2 = True
      Call .AddTable(strFormat, "", strPrintQ, mCol)
      lastYofQ = .currentY
   End If
   
   If blPrintType3 = False Then 'if data of Q have only flag P

      strPrintQ = "||||||" & _
           "3.รายการปรับซ่อม" & "||||||||" & VSP_NEW_LINE
      blPrintType3 = True
      Call .AddTable(strFormat, "", strPrintQ, mCol)
       lastYofQ = .currentY
   End If
   
   If lastYofN >= lastYofQ Then
      .currentY = lastYofN
   Else
      .currentY = lastYofQ
   End If
   
   '/* ================ start Fix position ================= */
   Call CheckExceedPage(mVSP, sumPart, sumRepair, dblTextHeight)
   
   If .currentY + dblTextHeight > .PageHeight - .MarginBottom Then
      Call .NewPage
   End If
   .currentY = .PageHeight - .MarginBottom - dblTextHeight
   
   Call .DrawLine(.MarginLeft, .currentY, .PageWidth - .MarginRight, .currentY) 'bottom line of data
   
   mblPrintLeftLine = False
   
   'Draw line column of last page
   
   Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 2, mStartYofHeader, .currentY)
   Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 3, mStartYofHeader2, .currentY)
   Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 4, mStartYofHeader2, .currentY)
   Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 5, mStartYofHeader, .currentY)
   Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 6, mStartYofHeader, .currentY)
   Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 7, mStartYofHeader2, .currentY)
   Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 8, mStartYofHeader2, .currentY)
   Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 9, mStartYofHeader2, .currentY)
   Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 10, mStartYofHeader2, .currentY)
   Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 11, mStartYofHeader, .currentY)
   Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 12, mStartYofHeader2, .currentY)
   Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 13, mStartYofHeader, .currentY)
   Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 14, mStartYofHeader2, .currentY)
   Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 15, mStartYofHeader, .currentY)
   
   .FontName = G_FONTNAMEBOTTOM
   .FontSize = 12 'G_FONTSIZEBOTTOM
   .FontBold = G_FONTBOLDBOTTOM
     
    strFormat = "^!19|^!19|<14 |>!10|>!10|>!7|>!7|^7 |^7" & VSP_NEW_LINE '9 cols
   
   strprint = "||ลงชื่อ|หัวหน้างานสายA" & "|รวมเงิน|" & Format(sumPart, "#,##0.00") & "|" & Format(sumRepair, "#,##0.00") & "||" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 6, 7)
   
   
   startYRemark = .currentY
   
   strFormat = "^15         |^!23       |<14 |>!10|>!10   |>!14    |^7 |^7" & VSP_NEW_LINE '8 cols
   strprint = "|||หรือหัวหน้าผู้ควบคุม" & "|ค่าวัสดุ/ค่าแรง|" & Format(sumPart + sumRepair, "#,##0.00") & "||" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 6, 6)
   
   If GetLenght(mREPAIR_BOSS_NAME) <> 0 Then
      strFormat = "^15|<!23|^24|>!10|>!14  |^7|^7" & VSP_NEW_LINE '9 cols
      strprint = "||( " & mREPAIR_BOSS_NAME & " )|ค่าอื่นๆ|" & Format_Number(mOTHER_PRICE, 2, True) & "|||" & VSP_NEW_LINE
      Call .AddTable(strFormat, "", strprint, mCol)
      Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 3, 3)
      Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 5, 5)
   Else
      strFormat = "^15|<!23|>2|^20|<2|>!10|>!14  |^7|^7" & VSP_NEW_LINE '9 cols
      strprint = "||(||)|ค่าอื่นๆ|" & Format_Number(mOTHER_PRICE, 2, True) & "|||" & VSP_NEW_LINE
      Call .AddTable(strFormat, "", strprint, mCol)
      Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 3, 5)
      Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 7, 7)
   End If
   
   strFormat = "^15         |^!23       |<14 |>!10|>!10   |>!14   |^7 |^7" & VSP_NEW_LINE '8 cols
   strprint = "||ลงชื่อ|หัวหน้าซ่อม" & "|||||" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
   If GetLenght(mCLOSE_NAME) <> 0 Then
      strFormat = "^15|<!23|^24|>!10|>!14  |^7|^7" & VSP_NEW_LINE '9 cols
      strprint = "||( " & mCLOSE_NAME & " )|ยอดรวม|" & Format(sumPart + sumRepair + val(Format(mOTHER_PRICE, "###0.00")), "#,##0.00") & "|||" & VSP_NEW_LINE
      Call .AddTable(strFormat, "", strprint, mCol)
   Else
      strFormat = "^15|<!23|>2|^20|<2|>!10|>!14  |^7|^7" & VSP_NEW_LINE '9 cols
      strprint = "||(||)|ยอดรวม|" & Format(sumPart + sumRepair + val(Format(mOTHER_PRICE, "###0.00")), "#,##0.00") & "|||" & VSP_NEW_LINE
      Call .AddTable(strFormat, "", strprint, mCol)
   End If
   
   .currentY = startYRemark
   
   strFormat = "<10|>!9|<10|>!9|<14|>!10|>!10|>7|>!7|^7|^7" & VSP_NEW_LINE
   strprint = "ลงชื่อ|ผู้ทำรายงาน|ลงชื่อ|ผู้อนุมัติ|||||||" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
   LastY = .currentY
   
   If GetLenght(mREPORT_NAME) <> 0 Then
      strFormat = "<0|^19|>!0|<2|^15|>!2|<14|>!10|>!10|>7|>!7|^7|^7" & VSP_NEW_LINE
      strprint = "|( " & mREPORT_NAME & " )|||||||||||" & VSP_NEW_LINE
      Call .AddTable(strFormat, "", strprint, mCol)
   Else
      strFormat = "<2|^15|>!2|<2|^15|>!2|<14|>!10|>!10|>7|>!7|^7|^7" & VSP_NEW_LINE
      strprint = "(||)||||||||||" & VSP_NEW_LINE
      Call .AddTable(strFormat, "", strprint, mCol)
   End If
   
   .currentY = LastY
   
   If GetLenght(mAPPROVE_NAME) <> 0 Then
      strFormat = "<2|^15|>!2|<0|^19|>!0|<14|>!10|>!10|>7|>!7|^7|^7" & VSP_NEW_LINE
      strprint = "||||( " & mAPPROVE_NAME & " )||||||||" & VSP_NEW_LINE
      Call .AddTable(strFormat, "", strprint, mCol)
   Else
      strFormat = "<2|^15|>!2|<2|^15|>!2|<14|>!10|>!10|>7|>!7|^7|^7" & VSP_NEW_LINE
      strprint = "|||(||)|||||||" & VSP_NEW_LINE
      Call .AddTable(strFormat, "", strprint, mCol)
   End If
   
   LastY = .currentY
   strFormat = "<5|^!14|<5|^!14|<14|>!10|>!10|>7|>!7|^7|^7" & VSP_NEW_LINE
   strprint = "ตำแหน่ง|" & mREPORT_POS & "|||||||||" & VSP_NEW_LINE
   Call .AddTable_MAdj(strFormat, strprint, mCol, "0|0.9|0|0.9|0|0|0|0|0|0|0")
   LastYTmp = .currentY
   .currentY = LastY
   strprint = "||ตำแหน่ง|" & mAPPROVE_POS & "|||||||" & VSP_NEW_LINE
   Call .AddTable_MAdj(strFormat, strprint, mCol, "0|0.9|0|0.9|0|0|0|0|0|0|0")
   If LastYTmp > .currentY Then
      .currentY = LastYTmp
   End If
   
   strFormat = "<!19|<!19|<14|>!10|>!10|>7|>!7|^7|^7" & VSP_NEW_LINE
   strprint = "||||||||||" & VSP_NEW_LINE
   Call .AddTable_MAdj(strFormat, strprint, mCol, "")
   
   Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 1, 4)
   Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 6, 7)
   
   Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 1, mStartYofHeader, .currentY) 'LEFT LINE
   
   .EndDoc
   
   For page = 1 To .PageCount
      .StartOverlay page
      .currentY = mStartYofPageNo
      '.currentX = (10.54 * 1400) '(10.45 * 1440) -> 11363
      .FontName = G_FONTNAMEPAGEDATE
      .FontSize = 12 'G_FONTSIZEPAGEDATE
      .FontBold = G_FONTBOLDPAGEDATE
      '.Text = .PageCount
      
      strFormat = "<12|<16|<21|<27|<11|<13" & VSP_NEW_LINE
      strprint = "|||||หน้าที่" & space$(1) & page & space$(1) & "ของ" & space$(1) & .PageCount & space$(1) & "หน้า"
      Call .AddTable(strFormat, "", strprint, mCol)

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
Dim strFormat  As String
Dim strprint As String

   If Not mblnPrintHeader Then GoTo BEFORE_EXIT
   
With mVSP
   .FontName = G_FONTNAMEHEADER
   .FontSize = 12 'G_FONTSIZEHEADER
   .FontBold = G_FONTBOLDHEADER

   mStartYofHeader = .currentY

   strFormat = "^!4|^!25|<!1|^!42|^!14|^!14" & VSP_NEW_LINE
   Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 1, 2) 'top line of Head
   Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 4, 6) 'top line of Head
   strprint = "ลำดับ|งานซ่อม||อะไหล่หรือพัสดุที่ใช้ในการซ่อม|รวมราคา|ความก้าวหน้าของงาน" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
   mStartYofHeader2 = .currentY
   
   '           "^4 |^25         |<1 |^42                  |^14    |^14" & VSP_NEW_LINE
   strFormat = "^!4|^!17|^!4|^!4|<!1|^!8|^!14|^!10|^!6|^!4|^!7|^!7|^!7|^!7" & VSP_NEW_LINE '14 cols
   Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 2, 4) 'line between   Head
   Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 6, 14) 'line between  Head
   strprint = "ที่|รายละเอียด|รหัส|รหัส||เลขที่ พ.1-04|รายละเอียด|หมายเลขอะไหล่|จำนวน|รหัส|วัสดุ|ค่าแรง|วันที่แล้วเสร็จ|ลงชื่อผู้ควบ" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
   strprint = "||ระบบ|บริการ||||||พัสดุ|||แต่ละรายการ|คุมการซ่อม" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 1, 4) 'bottom line of  Head
   Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 6, 14) 'bottom line of Head
   
   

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

   mLastYofPage = mVSP.currentY

   If mblPrintLeftLine = True Then
      strFormat = "^!5|<!20|^!5|^!5|<!1|<!10|<!14|<!10|>!5|^!5|>!5|>!5|^!5|^!5" & VSP_NEW_LINE '14 cols
      Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 0, mStartYofHeader, mLastYofPage)
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_EndPage")
   err.Raise gErrhandler.LastErrNo, "mVSP_EndPage", gErrhandler.LastErrMsg
End Sub

Private Sub mVSP_NewPage()
On Error GoTo ErrHandle
Dim strFormat  As String
Dim strprint As String
Dim LastY As Double

   If Not mblnNewPage Then GoTo BEFORE_EXIT

With mVSP
   .FontName = G_FONTNAMETOP
   .FontSize = G_FONTSIZETOP
   .FontBold = G_FONTBOLDTOP
   LastY = .currentY
   mStartYofRect = .currentY
   strFormat = "<35|^40|<10|<10|^5" & VSP_NEW_LINE
   strprint = "|" & mBudgetEquipTypeDesc & REPORT_NAME & "||แบบ พ.4-09|EA2" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   Call DrawRectangle(mVSP, mCol, strFormat, mStartYofRect, .currentY - 80, 5)
   
   .FontName = G_FONTNAMEPAGEDATE
   .FontSize = 12 'G_FONTSIZEPAGEDATE
   .FontBold = G_FONTBOLDPAGEDATE
   .currentY = LastY
   strFormat = "<10|<27|63" & VSP_NEW_LINE
   strprint = mBudgetEquipTypeDesc & "|ศูนย์เครื่องจักรกล" & space$(2) & mORG_CODE_SCODE & space$(1) & mOrg_Name & "|" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
   
   .FontName = G_FONTNAMETOP
   .FontSize = G_FONTSIZETOP
   .FontBold = G_FONTBOLDTOP
   LastY = .currentY
   '           "<35|^35|<25|<5" & VSP_NEW_LINE
   strFormat = "<37|^38|<11|<1|<13" & VSP_NEW_LINE
   strprint = "|" & REPORT_NAME2 & "|||" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)

   
   strFormat = "<37|^34|<15|<1|<13" & VSP_NEW_LINE
   .FontName = G_FONTNAMEPAGEDATE
   .FontSize = 12 'G_FONTSIZEPAGEDATE
   .FontBold = G_FONTBOLDPAGEDATE
   .currentY = LastY
   mStartYofPageNo = .currentY
  'strPrint = "||เลขที่" & space$(1) & mSERVICE_PRIVATE_DOC_NO & "||แผ่นที่" & space$(4) & .CurrentPage & space$(1) & "ของ" & space$(7) & "แผ่น" & VSP_NEW_LINE
   strprint = "||เลขที่" & space$(1) & mSERVICE_PRIVATE_DOC_NO & "||" & VSP_NEW_LINE
   
   Call .AddTable(strFormat, "", strprint, mCol)

   '           "<37        |^35|<13|<2|<13" & VSP_NEW_LINE
   strFormat = "<12|<16|<21|<27|<11|<1|<13" & VSP_NEW_LINE
   If mFLAG_FOR_JOB = CONST_PRIVATE_FLAG_JOB_LUBRICATE Then
      strprint = "ยี่ห้อ:" & space$(1) & mEQ_MAKE_NAME & " |รุ่น:" & space$(1) & mEQ_MODEL_NAME & "|เลขที่ พ.6-08:" & space$(1) & mSERVICE_TABLE_DOC_NO & " |บริษัท,ห้างฯ,ร้าน,อู่ หรือโรงงาน|||สำเนาฉบับที่" & VSP_NEW_LINE
      Call .AddTable(strFormat, "", strprint, mCol)
      
      
      '           "<12|<16|<17|<27|<13|<2|<13" & VSP_NEW_LINE
      strFormat = "<28    |<20|<27|<11|<1|<13" & VSP_NEW_LINE
      
      
      strprint = "หมายเลขเครื่องจักร:" & space$(1) & mDOH_NO & "|เลขที่ พ.1-26 เข้า:" & space$(1) & mP126_NO_IN & "|ชื่อ" & space$(1) & mCOMPANY_NAME & "|||เริ่มงาน:" & space$(1) & mSTART_DATE & "" & VSP_NEW_LINE
      Call .AddTable(strFormat, "", strprint, mCol, , , , , , , True)
      
      
      strFormat = "<28    |<20|<23|<15|<1|<13" & VSP_NEW_LINE
      strprint = "|เลขที่ พ.1-26 ออก:" & space$(1) & mP126_NO_OUT & "|ที่อยู่" & space$(1) & mCOMPANY_ADDR & "|งวด" & space$(1) & mPeriod & "||แล้วเสร็จ:" & space$(1) & mCLOSE_DATE & "" & VSP_NEW_LINE
'      Call .AddTable(strFormat, "", strprint, mCol, , , , , , , True)
      Call .AddTable_MAdj(strFormat, strprint, mCol, "0|0|0.90|0|0|0")
      
      '           "<28    |<15|<29    |<13|<2|<13" & VSP_NEW_LINE
      'strFormat = "<28    |<20|<17|<35" & VSP_NEW_LINE
      strFormat = "<28    |<20|<23|<29" & VSP_NEW_LINE
      strprint = "||ผู้จัดการ/เจ้าของกิจการ" & space$(1) & mCOMPANY_MGR & "|โทรศัพท์" & space$(1) & mCOMPANY_TEL & "" & VSP_NEW_LINE
      Call .AddTable(strFormat, "", strprint, mCol)
      
   Else
      strprint = "ยี่ห้อ:" & space$(1) & mEQ_MAKE_NAME & " |รุ่น:" & space$(1) & mEQ_MODEL_NAME & "|เลขที่ พ.6-01:" & space$(1) & mREPAIR_REQ_DOC_NO & " |บริษัท,ห้างฯ,ร้าน,อู่ หรือโรงงาน|||สำเนาฉบับที่" & VSP_NEW_LINE
      Call .AddTable(strFormat, "", strprint, mCol)

      '           "<12|<16|<17|<27|<13|<2|<13" & VSP_NEW_LINE
      strFormat = "<28    |<20|<27|<11|<1|<13" & VSP_NEW_LINE
      strprint = "หมายเลขเครื่องจักร:" & space$(1) & mDOH_NO & "|เลขที่ พ.4-05:" & space$(1) & mREPAIR_ORDER_DOC_NO & "|ชื่อ" & space$(1) & mCOMPANY_NAME & "|||เริ่มงาน:" & space$(1) & mSTART_DATE & "" & VSP_NEW_LINE
      Call .AddTable(strFormat, "", strprint, mCol, , , , , , , True)
      
      strFormat = "<28    |<20|<23|<15|<1|<13" & VSP_NEW_LINE
      strprint = "|เลขที่ พ.1-26 เข้า:" & space$(1) & mP126_NO_IN & "|ที่อยู่" & space$(1) & mCOMPANY_ADDR & "|งวด" & space$(1) & mPeriod & "||แล้วเสร็จ:" & space$(1) & mCLOSE_DATE & "" & VSP_NEW_LINE
      Call .AddTable(strFormat, "", strprint, mCol, , , , , , , True)
      
      '           "<28    |<15|<29    |<13|<2|<13" & VSP_NEW_LINE
      'strFormat = "<28    |<20|<17|<35" & VSP_NEW_LINE
      strFormat = "<28    |<20|<23|<29" & VSP_NEW_LINE
      strprint = "|เลขที่ พ.1-26 ออก:" & space$(1) & mP126_NO_OUT & "|ผู้จัดการ/เจ้าของกิจการ" & space$(1) & mCOMPANY_MGR & "|โทรศัพท์" & space$(1) & mCOMPANY_TEL & "" & VSP_NEW_LINE
      Call .AddTable(strFormat, "", strprint, mCol)
      
   End If
   
   
   .currentY = .currentY + 100
   

   PrintHeader
   
   
   .FontName = G_FONTNAMEDETAIL
   .FontSize = G_FONTSIZEDETAIL
   .FontBold = G_FONTBOLDDETAIL
   
End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_NewPage")
   err.Raise gErrhandler.LastErrNo, "mVSP_NewPage", gErrhandler.LastErrMsg

End Sub

Private Function MaxRecord(ByVal pCArr1 As CGrdArray, ByVal pCArr2 As CGrdArray, ByVal pCArr3 As CGrdArray) As Long
On Error GoTo ErrHandle
Dim count1 As Long
Dim count2 As Long
Dim count3 As Long

Dim lngMax As Long

   If pCArr1 Is Nothing Then
      count1 = 0
   Else
      count1 = pCArr1.ItemCount
   End If

   If pCArr2 Is Nothing Then
      count2 = 0
   Else
      count2 = pCArr2.ItemCount
   End If

   If pCArr3 Is Nothing Then
      count3 = 0
   Else
      count3 = pCArr3.ItemCount
   End If
   
   
   
   If count1 >= count2 Then
      If count1 >= count3 Then
         lngMax = count1
      ElseIf count1 < count3 Then
         lngMax = count3
      End If
   ElseIf count1 < count2 Then
      If count2 >= count3 Then
         lngMax = count2
      ElseIf count2 < count3 Then
         lngMax = count3
      End If
   End If
   
   

   
   MaxRecord = lngMax
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MaxRecord")
   err.Raise gErrhandler.LastErrNo, "MaxRecord", gErrhandler.LastErrMsg
End Function

Private Sub CheckExceedPage(mVSP As SVSP, ByVal dblSumPart As Double, ByVal dblSumRepair As Double, dblTextHeight As Double)
On Error GoTo ErrHandle
   
   Dim strFormat  As String
   Dim strprint As String
   Dim dblBeginY As Double
   Dim dblTmpY As Double
   Dim dblLastY As Double
   Dim dblTextHeight_A As Double
   Dim dblTextHeight_B As Double
   Dim dblTextHeight_C As Double
   Dim dblTextHeight_D As Double
   
   With mVSP
      
      dblTextHeight = 0
      dblTextHeight_A = 0
      dblTextHeight_B = 0
      dblTextHeight_C = 0
      dblTextHeight_D = 0
   
      dblBeginY = .currentY
      
      .FontName = G_FONTNAMEBOTTOM
      .FontSize = 12 'G_FONTSIZEBOTTOM
      .FontBold = G_FONTBOLDBOTTOM
        
       strFormat = "^!19|^!19|<14 |>!10|>!10|>!7|>!7|^7|^7" & VSP_NEW_LINE
      strprint = "||ลงชื่อ|หัวหน้างานสายA" & "|รวมเงิน|" & Format_Number(CStr(dblSumPart)) & "|" & Format_Number(CStr(dblSumRepair)) & "||" & VSP_NEW_LINE
      Call CalTable(mVSP, mCol, strFormat, strprint, dblTextHeight)
   
      dblTmpY = .currentY
   
      strFormat = "^15|^!23|<14|>!10|>!10 |>!14 |^7|^7" & VSP_NEW_LINE
      strprint = "|||หรือหัวหน้าผู้ควบคุม" & "|ค่าวัสดุ/ค่าแรง|" & Format_Number(CStr(dblSumPart + dblSumRepair)) & "||" & VSP_NEW_LINE
      Call CalTable(mVSP, mCol, strFormat, strprint, dblTextHeight_A)
      
      If GetLenght(mREPAIR_BOSS_NAME) <> 0 Then
         strFormat = "^15|<!23|^24|>!10|>!14  |^7|^7" & VSP_NEW_LINE
         strprint = "||( " & mREPAIR_BOSS_NAME & " )|ค่าอื่นๆ|" & Format_Number(mOTHER_PRICE, 2, True) & "|||" & VSP_NEW_LINE
         Call CalTable(mVSP, mCol, strFormat, strprint, dblTextHeight_A)
      Else
         strFormat = "^15|<!23|>2|^20|<2|>!10|>!14  |^7|^7" & VSP_NEW_LINE
         strprint = "||(||)|ค่าอื่นๆ|" & Format_Number(mOTHER_PRICE, 2, True) & "|||" & VSP_NEW_LINE
         Call CalTable(mVSP, mCol, strFormat, strprint, dblTextHeight_A)
      End If
      
      strFormat = "^15|^!23|<14|>!10|>!10|>!14|^7|^7" & VSP_NEW_LINE
      strprint = "||ลงชื่อ|หัวหน้าซ่อม" & "|||||" & VSP_NEW_LINE
      Call CalTable(mVSP, mCol, strFormat, strprint, dblTextHeight_A)
      
      If GetLenght(mCLOSE_NAME) <> 0 Then
         strFormat = "^15|<!23|^24|>!10|>!14  |^7|^7" & VSP_NEW_LINE
         strprint = "||( " & mCLOSE_NAME & " )|ยอดรวม|" & Format_Number(CStr(dblSumPart + dblSumRepair + val(Format_Number(mOTHER_PRICE)))) & "|||" & VSP_NEW_LINE
         Call CalTable(mVSP, mCol, strFormat, strprint, dblTextHeight_A)
      Else
         strFormat = "^15|<!23|>2|^20|<2|>!10|>!14  |^7|^7" & VSP_NEW_LINE
         strprint = "||(||)|ยอดรวม|" & Format_Number(CStr(dblSumPart + dblSumRepair + val(Format_Number(mOTHER_PRICE)))) & "|||" & VSP_NEW_LINE
         Call CalTable(mVSP, mCol, strFormat, strprint, dblTextHeight_A)
      End If
      
      
      .currentY = dblTmpY
      
      strFormat = "<10|>!9|<10|>!9|<14|>!10|>!10|>7|>!7|^7|^7" & VSP_NEW_LINE
      strprint = "ลงชื่อ|ผู้ทำรายงาน|ลงชื่อ|ผู้อนุมัติ|||||||" & VSP_NEW_LINE
      Call CalTable(mVSP, mCol, strFormat, strprint, dblTextHeight_B)
      
      dblLastY = .currentY
      
      If GetLenght(mREPORT_NAME) <> 0 Then
         strFormat = "<0|^19|>!0|<2|^15|>!2|<14|>!10|>!10|>7|>!7|^7|^7" & VSP_NEW_LINE
         strprint = "|( " & mREPORT_NAME & " )|||||||||||" & VSP_NEW_LINE
         Call CalTable(mVSP, mCol, strFormat, strprint, dblTextHeight_C)
      Else
         strFormat = "<2|^15|>!2|<2|^15|>!2|<14|>!10|>!10|>7|>!7|^7|^7" & VSP_NEW_LINE
         strprint = "(||)||||||||||" & VSP_NEW_LINE
         Call CalTable(mVSP, mCol, strFormat, strprint, dblTextHeight_C)
      End If
      
      .currentY = dblLastY
      
      If GetLenght(mAPPROVE_NAME) <> 0 Then
         strFormat = "<2|^15|>!2|<0|^19|>!0|<14|>!10|>!10|>7|>!7|^7|^7" & VSP_NEW_LINE
         strprint = "||||( " & mAPPROVE_NAME & " )||||||||" & VSP_NEW_LINE
         Call CalTable(mVSP, mCol, strFormat, strprint, dblTextHeight_D)
      Else
         strFormat = "<2|^15|>!2|<2|^15|>!2|<14|>!10|>!10|>7|>!7|^7|^7" & VSP_NEW_LINE
         strprint = "|||(||)|||||||" & VSP_NEW_LINE
         Call CalTable(mVSP, mCol, strFormat, strprint, dblTextHeight_D)
      End If
      
      
      If dblTextHeight_C >= dblTextHeight_D Then
         dblTextHeight_B = dblTextHeight_B + dblTextHeight_C
      Else
         dblTextHeight_B = dblTextHeight_B + dblTextHeight_D
      End If
      
      strFormat = "<5|^!14|<5|^!14|<14|>!10|>!10|>7|>!7|^7|^7" & VSP_NEW_LINE
      strprint = "ตำแหน่ง|" & mREPORT_POS & "|ตำแหน่ง|" & mAPPROVE_POS & "|||||||" & VSP_NEW_LINE
      Call CalTable(mVSP, mCol, strFormat, strprint, dblTextHeight_B)
      
      If dblTextHeight_A >= dblTextHeight_B Then
         dblTextHeight = dblTextHeight + dblTextHeight_A
      Else
         dblTextHeight = dblTextHeight + dblTextHeight_B
      End If
          
      strFormat = "<!19|<!19|<14|>!10|>!10|>7|>!7|^7|^7" & VSP_NEW_LINE
      strprint = "||||||||||" & VSP_NEW_LINE
      Call CalTable(mVSP, mCol, strFormat, strprint, dblTextHeight)
      
      dblTextHeight = dblTextHeight + 300
      
      
      .currentY = dblBeginY
      
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckExceedPage")
   err.Raise gErrhandler.LastErrNo, "CheckExceedPage", gErrhandler.LastErrMsg
End Sub

Private Function CalAndAddTable(ByVal pStrFormat As String, ByVal pStrPrint As String, ByRef pDblTxtHeight As Double, Optional ByVal pAdjFormat As String = "") As Boolean
On Error GoTo ErrHandle
   Dim blnChkNewPage As Boolean

   pDblTxtHeight = 0
   Call CalTable(mVSP, mCol, pStrFormat, pStrPrint, pDblTxtHeight)
   With mVSP
      If .currentY + pDblTxtHeight > .PageHeight - .MarginBottom Then
         blnChkNewPage = True
      Else
         blnChkNewPage = False
      End If
      
      If Not blnChkNewPage Then
         If pAdjFormat <> "" Then
            Call .AddTable_MAdj(pStrFormat, pStrPrint, mCol, pAdjFormat)
         Else
            Call .AddTable(pStrFormat, "", pStrPrint, mCol)
         End If
      End If
   End With
   
   CalAndAddTable = blnChkNewPage
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CalAndAddTable")
   err.Raise gErrhandler.LastErrNo, "CalAndAddTable", gErrhandler.LastErrMsg
End Function
