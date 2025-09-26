VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSF402"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Implements clsReport
Private Const MODULE_NAME As String = "clsRptEMSF402"
Private Const REPORT_NAME As String = "ใบสั่งงานและบันทึกการซ่อม"

Private WithEvents mVSP As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mParam As New Collection
Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean
Private mdteNow As Date
Private mCArrReportN As CGrdArray
Private mCArrReportQ As CGrdArray
'Private mCArrReportR As CgrdArray
Private mCArrReportP As CGrdArray

Private mCol() As Long

Private mLastYofPage As Double 'Y position after print record each page
Private mStartYofRect As Double 'Y position of draw Recttangle
Private mStartYofHeader As Double
Private mStartYofHeader2 As Double
Private mblPrintLeftLine As Boolean
Private mStartYofPageNo As Double

Private Const CONST_SERVICE_OPTION_ENTER = "E"
Private Const CONST_SERVICE_OPTION_SEARCH = "S"

Private mBudgetEquipTypeDesc  As String

'/* variable for service  E4_GetRepairOrder return
Private mREPAIR_ORDER_ID As String
Private mREPAIR_REQ_ID As String
Private mREPAIR_REQ_DOC_NO As String
Private mDOH_ID As String
Private mDOH_NO As String
Private mEQ_MAKE_CODE As String
Private mEQ_MAKE_NAME As String
Private mEQ_MODEL_CODE As String
Private mEQ_MODEL_NAME As String
Private mSP_ID As String
Private mSP_DESC As String
Private mOrg_ID As String
Private mORG_CODE_SCODE As String
Private mOrg_Name As String
Private mREPAIR_ORDER_DOC_NO As String
Private mSTART_DATE As String
Private mSTART_METER As String
Private mESTIMATE_PART_PRICE As String
Private mESTIMATE_EFFORT_PRICE As String
Private mDOC_STATUS As String
Private mCREATE_USER As String
Private mCREATE_DATETIME As String
Private mUPDATE_USER As String
Private mUPDATE_DATETIME As String
Private mRemark As String
Private mEND_DATE As String
Private mREPAIR_BOSS_NAME As String
Private mREPAIR_BOSS_POSITION As String
Private mREPAIR_BOSS_DATE As String
Private mFLAG_OBSTACLE As String
Private mOBSTACLE As String
Private mCLOSE_NAME As String
Private mCLOSE_POSITION As String
Private mCLOSE_DATE As String
Private mActual_part_price As String
Private mActual_effort_price As String
Private mActual_service_price As String

Private Const CONST_N_COLCOUNT = 6
Private Const CONST_N_REPAIR_ORDER_D_ID = 0
Private Const CONST_N_REPAIR_DESC = 1
Private Const CONST_N_EQ_SYSTEM_ID = 2
Private Const CONST_N_EQ_SYSTEM_CODE = 3
Private Const CONST_N_EQ_SYSTEM_NAME = 4
Private Const CONST_N_SERVICE_CODE = 5

Private Const CONST_Q_COLCOUNT = 2
Private Const CONST_Q_PART_REQ_ID = 0
Private Const CONST_Q_PART_DOC_NO = 1

Private Const CONST_R_COLCOUNT = 3
Private Const CONST_R_SERVICE_PRIVATE_ID = 0
Private Const CONST_R_SERVICE_PRIVATE_DOC_NO = 1
Private Const CONST_R_SERVICE_PRIVATE_DOC_STATUS = 2

Private Const CONST_P_COLCOUNT = 6
Private Const CONST_P_CARD_ID = 0
Private Const CONST_P_ENGINEER_ID = 1
Private Const CONST_P_FIRSTNAME = 2
Private Const CONST_P_LASTNAME = 3
Private Const CONST_P_MAN_HOUR = 4
Private Const CONST_P_UNIT_COST = 5


Private Sub Class_Initialize()
On Error GoTo ErrHandle
   
   mblnPrintHeader = True
   mblnNewPage = True
   mdteNow = Now
   
   Set mCArrReportN = New CGrdArray
   Set mCArrReportP = New CGrdArray
   Set mCArrReportQ = New CGrdArray
'   Set mCArrReportR = New CgrdArray
   
   mCArrReportN.init (CONST_N_COLCOUNT)
   mCArrReportP.init (CONST_P_COLCOUNT)
   mCArrReportQ.init (CONST_Q_COLCOUNT)
   'mCArrReportR.Init (CONST_R_COLCOUNT)
   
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
'   Set mCArrReportR = Nothing
   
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

   Dim pSASD As Long
   Dim lngSout As Long
   Dim rowCount As Long
   Dim i As Long
   Dim pDataN() As String
   Dim pDataQ() As String
   Dim pDataR() As String
   Dim pDataP() As String



   mCArrReportN.Clear
   mCArrReportP.Clear
   mCArrReportQ.Clear
'   mCArrReportR.Clear

   pSASD = gSASc.SASDAlloc

   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT


   If Not SASDAddVar(gSASc, pSASD, "SERVICE_OPTION", mParam("SERVICE_OPTION")) Then GoTo BEFORE_EXIT

   Select Case mParam("SERVICE_OPTION")
   Case CONST_SERVICE_OPTION_ENTER
      If Not SASDAddVar(gSASc, pSASD, "DOC_NO", mParam("DOC_NO")) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", mParam("BUDGET_EQUIP_TYPE")) Then GoTo BEFORE_EXIT
   Case CONST_SERVICE_OPTION_SEARCH
      If Not SASDAddVar(gSASc, pSASD, "REPAIR_ORDER_ID", mParam("REPAIR_ORDER_ID")) Then GoTo BEFORE_EXIT
   End Select

   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", mParam("ORG_ID")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_CENTER", mParam("ORG_CENTER")) Then GoTo BEFORE_EXIT

   If Not CallService(gSASc, "E4_GetRepairOrder", pSASD, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_Get(gSASc, lngSout) Then GoTo BEFORE_EXIT

      'Output Data
   mREPAIR_ORDER_ID = gSASc.SASDGetValue(lngSout, "REPAIR_ORDER_ID")
   mREPAIR_REQ_ID = gSASc.SASDGetValue(lngSout, "REPAIR_REQ_ID")
   mREPAIR_REQ_DOC_NO = gSASc.SASDGetValue(lngSout, "REPAIR_REQ_DOC_NO")
   mDOH_ID = gSASc.SASDGetValue(lngSout, "DOH_ID")
   mDOH_NO = Format_Machine(gSASc.SASDGetValue(lngSout, "DOH_NO"), True)

   mEQ_MAKE_CODE = gSASc.SASDGetValue(lngSout, "EQ_MAKE_CODE")
   mEQ_MAKE_NAME = gSASc.SASDGetValue(lngSout, "EQ_MAKE_NAME")
   mEQ_MODEL_CODE = gSASc.SASDGetValue(lngSout, "EQ_MODEL_CODE")
   mEQ_MODEL_NAME = gSASc.SASDGetValue(lngSout, "EQ_MODEL_NAME")
   mSP_ID = gSASc.SASDGetValue(lngSout, "SP_ID")
   mSP_DESC = gSASc.SASDGetValue(lngSout, "SP_DESC")
   mOrg_ID = gSASc.SASDGetValue(lngSout, "ORG_ID")
   mORG_CODE_SCODE = Format_OrgAddress(gSASc.SASDGetValue(lngSout, "ORG_CODE_SCODE"))
   mOrg_Name = gSASc.SASDGetValue(lngSout, "ORG_NAME")
   mREPAIR_ORDER_DOC_NO = gSASc.SASDGetValue(lngSout, "REPAIR_ORDER_DOC_NO")
   mSTART_DATE = UserDateToThai(gSASc.SASDGetValue(lngSout, "START_DATE"))
   mSTART_METER = gSASc.SASDGetValue(lngSout, "START_METER")
   mESTIMATE_PART_PRICE = gSASc.SASDGetValue(lngSout, "ESTIMATE_PART_PRICE")
   mESTIMATE_EFFORT_PRICE = gSASc.SASDGetValue(lngSout, "ESTIMATE_EFFORT_PRICE")
   mCREATE_USER = gSASc.SASDGetValue(lngSout, "CREATE_USER")
   mCREATE_DATETIME = UserDateToThai(gSASc.SASDGetValue(lngSout, "CREATE_DATETIME"))
   mUPDATE_USER = gSASc.SASDGetValue(lngSout, "UPDATE_USER")
   mUPDATE_DATETIME = UserDateToThai(gSASc.SASDGetValue(lngSout, "UPDATE_DATETIME"))
   mRemark = gSASc.SASDGetValue(lngSout, "REMARK")
   mEND_DATE = UserDateToThai(gSASc.SASDGetValue(lngSout, "END_DATE"))
   mREPAIR_BOSS_NAME = gSASc.SASDGetValue(lngSout, "REPAIR_BOSS_NAME")
   mREPAIR_BOSS_POSITION = gSASc.SASDGetValue(lngSout, "REPAIR_BOSS_POSITION")
   mREPAIR_BOSS_DATE = UserDateToThai(gSASc.SASDGetValue(lngSout, "REPAIR_BOSS_DATE"))
   mDOC_STATUS = gSASc.SASDGetValue(lngSout, "DOC_STATUS")
   If mDOC_STATUS = gReqStatus.Close Then
      mFLAG_OBSTACLE = gSASc.SASDGetValue(lngSout, "FLAG_OBSTACLE")
      If mFLAG_OBSTACLE = FLAG_Y Then
         mCLOSE_DATE = UserDateToThai(gSASc.SASDGetValue(lngSout, "CLOSE_DATE"))
      Else
         mOBSTACLE = gSASc.SASDGetValue(lngSout, "OBSTACLE")
         mCLOSE_DATE = UserDateToThai(gSASc.SASDGetValue(lngSout, "CLOSE_DATE"))
      End If
   End If
   
   mCLOSE_POSITION = gSASc.SASDGetValue(lngSout, "CLOSE_POSITION")
   mCLOSE_NAME = gSASc.SASDGetValue(lngSout, "CLOSE_NAME")
   
   mActual_part_price = gSASc.SASDGetValue(lngSout, "ACTUAL_PART_PRICE")
   mActual_effort_price = gSASc.SASDGetValue(lngSout, "ACTUAL_EFFORT_PRICE")
   mActual_service_price = gSASc.SASDGetValue(lngSout, "ACTUAL_SERVICE_PRICE")


   rowCount = gSASc.SASDGetValue(lngSout, "ROW_COUNT_N")

   ReDim pDataN(CONST_N_COLCOUNT - 1) As String


   For i = 0 To rowCount - 1
      pDataN(CONST_N_REPAIR_ORDER_D_ID) = SASDGetValue_Array(gSASc, lngSout, "REPAIR_ORDER_D_ID", i)
      pDataN(CONST_N_REPAIR_DESC) = SASDGetValue_Array(gSASc, lngSout, "REPAIR_DESC", i)
      pDataN(CONST_N_EQ_SYSTEM_ID) = SASDGetValue_Array(gSASc, lngSout, "EQ_SYSTEM_ID", i)
      pDataN(CONST_N_EQ_SYSTEM_CODE) = SASDGetValue_Array(gSASc, lngSout, "EQ_SYSTEM_CODE", i)
      pDataN(CONST_N_EQ_SYSTEM_NAME) = SASDGetValue_Array(gSASc, lngSout, "EQ_SYSTEM_NAME", i)
      pDataN(CONST_N_SERVICE_CODE) = SASDGetValue_Array(gSASc, lngSout, "SERVICE_CODE", i)

      mCArrReportN.Add pDataN
   Next i



   rowCount = gSASc.SASDGetValue(lngSout, "ROW_COUNT_Q")
   ReDim pDataQ(CONST_Q_COLCOUNT - 1) As String

   For i = 0 To rowCount - 1
      pDataQ(CONST_Q_PART_DOC_NO) = SASDGetValue_Array(gSASc, lngSout, "PART_DOC_NO", i)
      pDataQ(CONST_Q_PART_REQ_ID) = SASDGetValue_Array(gSASc, lngSout, "PART_REQ_ID", i)
      mCArrReportQ.Add pDataQ
   Next i

      
'   Rowcount = gSASc.SASDGetValue(lngSout, "ROW_COUNT_R")
'   ReDim pDataR(CONST_R_COLCOUNT - 1) As String
'
'   For i = 0 To Rowcount - 1
'      pDataR(CONST_R_SERVICE_PRIVATE_DOC_NO) = SASDGetValue_Array(gSASc, lngSout, "SERVICE_PRIVATE_DOC_NO", i)
'      pDataR(CONST_R_SERVICE_PRIVATE_DOC_STATUS) = SASDGetValue_Array(gSASc, lngSout, "SERVICE_PRIVATE_DOC_STATUS", i)
'      pDataR(CONST_R_SERVICE_PRIVATE_ID) = SASDGetValue_Array(gSASc, lngSout, "SERVICE_PRIVATE_ID", i)
'      mCArrReportR.Add pDataR
'   Next i

   rowCount = gSASc.SASDGetValue(lngSout, "ROW_COUNT_P")
   ReDim pDataP(CONST_P_COLCOUNT - 1) As String

   For i = 0 To rowCount - 1
      pDataP(CONST_P_CARD_ID) = SASDGetValue_Array(gSASc, lngSout, "CARD_ID", i)
      pDataP(CONST_P_ENGINEER_ID) = SASDGetValue_Array(gSASc, lngSout, "MAN_HOUR", i)
      pDataP(CONST_P_FIRSTNAME) = SASDGetValue_Array(gSASc, lngSout, "FIRSTNAME", i)
      pDataP(CONST_P_LASTNAME) = SASDGetValue_Array(gSASc, lngSout, "LASTNAME", i)
      pDataP(CONST_P_MAN_HOUR) = SASDGetValue_Array(gSASc, lngSout, "MAN_HOUR", i)
      pDataP(CONST_P_UNIT_COST) = SASDGetValue_Array(gSASc, lngSout, "UNIT_COST", i)
      
      mCArrReportP.Add pDataP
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

Private Function ConvertFlagObstacleToText(pFlagObstacle As String) As String
On Error GoTo ErrHandle

   If pFlagObstacle = FLAG_N Then
      ConvertFlagObstacleToText = "ซ่อมเสร็จแล้ว"
   ElseIf pFlagObstacle = FLAG_Y Then
      ConvertFlagObstacleToText = "ยกเลิกการซ่อม"
   End If
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ConvertFlagObstacleToText")
   err.Raise gErrhandler.LastErrNo, "ConvertFlagObstacleToText", gErrhandler.LastErrMsg
End Function

Private Function Operate(blnPreview As Boolean, errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim strFormat As String
Dim strprint As String
Dim i As Long
Dim lngMax As Long
Dim YOfPrintRemark As Double
Dim YOfPrintRemark1 As Double
Dim page As Integer
Dim strPrintN As String
Dim strPrintQ As String
Dim strPrintP As String
Dim LastY As Double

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
         
   '           "^5|^48|^5|^5|<1|^10|<1|^30;"
   'strFormat = "^!5|<!48|^!5|^!5|<!1|<!10|<!1|<!15|^!11|>!4" & VSP_NEW_LINE
   strFormat = "^!5|<!44|^!5|^!5|<!1|<!11|<!1|<!14|^!10|>!4" & VSP_NEW_LINE
   
   lngMax = MaxRecord(mCArrReportN, mCArrReportQ, mCArrReportP)
   
   mblPrintLeftLine = True
   
   
   For i = 1 To lngMax
   
      LastY = .currentY
      If Len(mCArrReportN(i, CONST_N_REPAIR_ORDER_D_ID)) > 0 Then
         strPrintN = i & "|"
      Else
         strPrintN = "|"
      End If
      strPrintN = strPrintN & mCArrReportN(i, CONST_N_REPAIR_DESC) & "|" & _
                               mCArrReportN(i, CONST_N_EQ_SYSTEM_CODE) & "|" & _
                               mCArrReportN(i, CONST_N_SERVICE_CODE) & "||"
      strPrintQ = "||"
      strPrintP = "||" & VSP_NEW_LINE
      Call .AddTable(strFormat, "", strPrintN & strPrintQ & strPrintP, mCol)


      If Len(mCArrReportQ(i, CONST_Q_PART_DOC_NO)) > 0 Then
         .currentY = LastY
         
         strPrintN = "|||||"
         strPrintQ = mCArrReportQ(i, CONST_Q_PART_DOC_NO) & "||"
         strPrintP = "||" & VSP_NEW_LINE
         Call .AddTable(strFormat, "", strPrintN & strPrintQ & strPrintP, mCol)
      
      End If
      
      
      If Len(mCArrReportP(i, CONST_P_FIRSTNAME)) > 0 Or Len(mCArrReportP(i, CONST_P_LASTNAME)) > 0 Or Len(mCArrReportP(i, CONST_P_CARD_ID)) > 0 Or Len(mCArrReportP(i, CONST_P_MAN_HOUR)) > 0 Then
         .currentY = LastY
         
         strPrintN = "|||||"
         strPrintQ = "||"
         strPrintP = mCArrReportP(i, CONST_P_FIRSTNAME) & space$(1) & mCArrReportP(i, CONST_P_LASTNAME) & "|" & _
                                  FormatMask(mCArrReportP(i, CONST_P_CARD_ID), gConstCardIDMask) & "|" & _
                                  mCArrReportP(i, CONST_P_MAN_HOUR) & VSP_NEW_LINE
         Call .AddTable(strFormat, "", strPrintN & strPrintQ & strPrintP, mCol)
      End If
      
      mLastYofPage = .currentY
   Next i
   
   
   
   '/* ============= Start  Fix position ========================     */
   '3189.6
   
   If .currentY + 3200 > .PageHeight - .MarginBottom Then
      Call .NewPage
   End If

   mblPrintLeftLine = False
   
   .currentY = .PageHeight - .MarginBottom - 3200
   
   Call .DrawLine(.MarginLeft, .currentY, .PageWidth - .MarginRight, .currentY) ' bottom line of data
      
   Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 1, mStartYofHeader, .currentY)
   Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 2, mStartYofHeader, .currentY)
   Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 3, mStartYofHeader, .currentY)
   Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 4, mStartYofHeader, .currentY)
   Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 5, mStartYofHeader, .currentY)
   Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 6, mStartYofHeader, .currentY)
   Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 7, mStartYofHeader, .currentY)
   Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 8, mStartYofHeader, .currentY)
   Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 9, mStartYofHeader2, .currentY)
   Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 10, mStartYofHeader2, .currentY)
   Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 11, mStartYofHeader, .currentY)
   
   'height from */ to */ = 3189.6
   '/*
   
   
   strFormat = "<!39|^!20|<!1|<!40" & VSP_NEW_LINE
   strprint = "|ค่าใช้จ่ายจริง (บาท)||หมายเหตุ " & ConvertFlagObstacleToText(mFLAG_OBSTACLE) & space(2) & mOBSTACLE & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
   YOfPrintRemark = .currentY
   
   '           "<!38|^!21     |<!1|<!40;"
   
   strFormat = "<!39|<!10|>!10|<!1|<!40" & VSP_NEW_LINE
   Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 2, 3)
   strprint = "|ค่าอะไหล่และวัสดุ|" & Format_Number(mActual_part_price, 2, True) & "||" & VSP_NEW_LINE
   .StartTable
      Call .AddTable(strFormat, "", strprint, mCol)
      Call .TableCell(G_FONTNAMEBOTTOM, tcFontName, 1, 1)
      Call .TableCell(G_FONTSIZEBOTTOM, tcFontSize, 1, 1)
      Call .TableCell(G_FONTBOLDBOTTOM, tcFontBold, 1, 1)
   .EndTable
   
   YOfPrintRemark1 = .currentY
   
   strprint = "|แรงงาน|" & Format_Number(mActual_effort_price, 2, True) & "||" & VSP_NEW_LINE
   Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 2, 3)
   .StartTable
      Call .AddTable(strFormat, "", strprint, mCol)
      Call .TableCell(G_FONTNAMEBOTTOM, tcFontName, 1, 1)
      Call .TableCell(G_FONTSIZEBOTTOM, tcFontSize, 1, 1)
      Call .TableCell(G_FONTBOLDBOTTOM, tcFontBold, 1, 1)
   .EndTable

   YOfPrintRemark1 = .currentY
   
   strprint = "|ค่าจ้างซ่อม|" & Format_Number(mActual_service_price, 2, True) & "||" & VSP_NEW_LINE
   'strprint = "|ค่าจ้างซ่อม|" & Format_Number(mActual_effort_price, 2, True) & "||" & VSP_NEW_LINE
   Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 2, 3)
   .StartTable
      Call .AddTable(strFormat, "", strprint, mCol)
      Call .TableCell(G_FONTNAMEBOTTOM, tcFontName, 1, 1)
      Call .TableCell(G_FONTSIZEBOTTOM, tcFontSize, 1, 1)
      Call .TableCell(G_FONTBOLDBOTTOM, tcFontBold, 1, 1)
   .EndTable
   Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 2, 3)
   Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 5, 5)
              
              
   .FontName = G_FONTNAMEBOTTOM
   .fontSize = G_FONTSIZEBOTTOM
   .fontBold = G_FONTBOLDBOTTOM
               
    .FreeLine

   'strFormat = "<41|<15|>10|<21|<13" & VSP_NEW_LINE
   'strFormat = "<41|<4|<14|<11|<1|<4|<14|<11" & VSP_NEW_LINE
   strFormat = "<39|<4|^14|<11|<4|<4|^14|<11" & VSP_NEW_LINE
   strprint = "|ลงชื่อ||หัวหน้าหน่วยซ่อม||ลงชื่อ||ผู้ควบคุมการซ่อม" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
  
   'strFormat = "<41|>5|^19|<1|<1|^19|<1|<13" & VSP_NEW_LINE
   'If mREPAIR_BOSS_NAME = "" And mCLOSE_NAME = "" Then
   '   strprint = "|(|" & mREPAIR_BOSS_NAME & "|)|(|" & mCLOSE_NAME & "|)|หรือ หน.ฝ่ายเครื่องกล" & VSP_NEW_LINE
   'ElseIf mREPAIR_BOSS_NAME <> "" And mCLOSE_NAME <> "" Then
   '   strprint = "||( " & mREPAIR_BOSS_NAME & " )|||( " & mCLOSE_NAME & " )||หรือ หน.ฝ่ายเครื่องกล" & VSP_NEW_LINE
   'ElseIf mREPAIR_BOSS_NAME <> "" And mCLOSE_NAME = "" Then
   '   strprint = "||( " & mREPAIR_BOSS_NAME & " )||(|" & mCLOSE_NAME & "|)|หรือ หน.ฝ่ายเครื่องกล" & VSP_NEW_LINE
   'ElseIf mREPAIR_BOSS_NAME = "" And mCLOSE_NAME <> "" Then
   '   strprint = "|(|" & mREPAIR_BOSS_NAME & "|)||( " & mCLOSE_NAME & " )||หรือ หน.ฝ่ายเครื่องกล" & VSP_NEW_LINE
   'End If
   
    'strFormat = "<41|^15|<13|<1|^15|<13" & VSP_NEW_LINE
    'strFormat = "<41|>4|^14|<11|<1|>4|^14|<11" & VSP_NEW_LINE
    strFormat = "<39|<4|>1|^12|<1|<11|<4|<4|>1|^12|<1|<11" & VSP_NEW_LINE
    strprint = "||"
    If mREPAIR_BOSS_NAME <> "" Then
        strprint = strprint & "|(" & mREPAIR_BOSS_NAME & ")|"
    Else
        strprint = strprint & "(||)"
    End If
    strprint = strprint & "||||"
    If mCLOSE_NAME <> "" Then
        strprint = strprint & "|(" & mCLOSE_NAME & ")|"
    Else
        strprint = strprint & "(||)"
    End If
    strprint = strprint & "|หรือ หน.ฝ่ายเครื่องกล" & VSP_NEW_LINE
   
   Call .AddTable(strFormat, "", strprint, mCol)
   
   
   'strFormat = "<41|<5|^19|<1|<5|^29" & VSP_NEW_LINE
   strFormat = "<38|<5|<23|<4|<5|<23" & VSP_NEW_LINE
   'strprint = "|ตำแหน่ง|" & space$(1) & mREPAIR_BOSS_POSITION & "||ตำแหน่ง|" & space$(1) & mCLOSE_POSITION & VSP_NEW_LINE
   strprint = "|ตำแหน่ง|" & space$(1) & mREPAIR_BOSS_POSITION & "||ตำแหน่ง|" & space$(1) & mCLOSE_POSITION & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
   strFormat = "<38|<5|<23|<4|<5|<23" & VSP_NEW_LINE
   strprint = "|วันที่|" & space$(1) & mREPAIR_BOSS_DATE & "||วันที่|" & space$(1) & mCLOSE_DATE & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
   '*/

   .EndDoc
   
   For page = 1 To .PageCount
      .StartOverlay page
      .currentY = mStartYofPageNo  '(1.35 * 1440)
      .currentX = (10.35 * 1440)   '(10.45 * 1440)
      .FontName = G_FONTNAMEPAGEDATE
      .fontSize = 12 'G_FONTSIZEPAGEDATE
      .fontBold = G_FONTBOLDPAGEDATE
      .Text = .PageCount
      
      
      
      .FontName = G_FONTNAMEDETAIL
      .fontSize = 12 'G_FONTSIZEDETAIL
      .fontBold = G_FONTBOLDDETAIL
      
      
      If page = .PageCount Then 'print obstacle
         .currentY = YOfPrintRemark
                  
         strFormat = "<39|<10|>10|<1|<40" & VSP_NEW_LINE
         strprint = "||||" & mRemark & VSP_NEW_LINE
         Call .AddTable(strFormat, "", strprint, mCol, , , , , , , True)
         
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
   .FontName = G_FONTNAMEHEADER
   .fontSize = 12 'G_FONTSIZEHEADER
   .fontBold = G_FONTBOLDHEADER
   
   .currentY = .currentY + 100
   
   mStartYofHeader = .currentY
   
   'strFormat = "^!5|^!48|!^5|^!5|<!1|^!10|<!1|^!30" & VSP_NEW_LINE
   strFormat = "^!5|^!44|!^5|^!5|<!1|^!11|<!1|^!28" & VSP_NEW_LINE
   
   Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 1, 4) 'top line of Head
   Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 6, 6) 'top line of Head
   Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 8, 8) 'top line of Head
   
   strprint = "ลำดับที่|รายละเอียดของงานที่ทำ|ระบบ|รหัส||พ.1-04||ผู้ซ่อม"
   Call .AddTable(strFormat, "", strprint, mCol)
   
   Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 8, 8)
   
   mStartYofHeader2 = .currentY
   
   'strFormat = "^!5|^!48|^!5|^!5|<!1|^!10|<!1|^!15|^!11|^!4" & VSP_NEW_LINE
   strFormat = "^!5|<!44|^!5|^!5|<!1|<!11|<!1|<!14|^!10|>!4" & VSP_NEW_LINE
   strprint = "|||บริการ||||ชื่อ-นามสกุล|รหัสประจำตัว|ชั่วโมง"
   Call .AddTable(strFormat, "", strprint, mCol)
   
   Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 1, 4) 'bottom line of Head
   Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 6, 6) 'bottom line of Head
   Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 8, 8) 'bottom line of Head
   Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 8, 9) 'bottom line of Head
   Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 8, 10) 'bottom line of Head
   
   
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
       '           "^5|^48 |^5 |^5 |<1|  ^10|<1 |^30;"
      strFormat = "^!5|<!48|^!5|^!5|<!1|<!10|<!1|<!15|^!10|>!5" & VSP_NEW_LINE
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
Dim strFormat As String
Dim strprint As String
Dim LastY As Double

   If Not mblnNewPage Then GoTo BEFORE_EXIT
   
With mVSP
   .FontName = G_FONTNAMETOP
   .fontSize = G_FONTSIZETOP
   .fontBold = G_FONTBOLDTOP
   mStartYofRect = .currentY
   LastY = .currentY
   strFormat = "<85|<10|^5" & VSP_NEW_LINE
   strprint = "|พ.4-05|EA1" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
   Call DrawRectangle(mVSP, mCol, strFormat, mStartYofRect, .currentY, 3)
   
   .currentY = LastY
   .FontName = G_FONTNAMEPAGEDATE
   .fontSize = 12 'G_FONTSIZEPAGEDATE
   .fontBold = G_FONTBOLDPAGEDATE
   strFormat = "<12|<88" & VSP_NEW_LINE
   strprint = mBudgetEquipTypeDesc & "|หน่วยงาน" & space$(2) & mORG_CODE_SCODE & space$(1) & mOrg_Name & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
   
   mStartYofRect = .currentY
   LastY = .currentY
   .FontName = G_FONTNAMETOP
   .fontSize = G_FONTSIZETOP
   .fontBold = G_FONTBOLDTOP
   strFormat = "<35|^24|<1|<5|^9|<10|<1|<10|^5" & VSP_NEW_LINE
   strprint = "|" & REPORT_NAME & "|||||||" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
   
   .FontName = G_FONTNAMEPAGEDATE
   .fontSize = 12 'G_FONTSIZEPAGEDATE
   .fontBold = G_FONTBOLDPAGEDATE
   .currentY = LastY
   strprint = "||||หน่วยงาน|||กรมทางหลวง|" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
   Call DrawRectangle(mVSP, mCol, strFormat, mStartYofRect, .currentY, 5)
     
   mStartYofRect = .currentY
   
   '           "<35|^24|<1|<5|<9|<10|<1|<10|^5;"
   strFormat = "<35|^24|<1|^5|<19   |<1|<10|^5" & VSP_NEW_LINE
   strprint = "|||เลขที่|" & mParam("DOC_NO") & "||เริ่มใช้|" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
   Call DrawRectangle(mVSP, mCol, strFormat, mStartYofRect, .currentY, 4)
   Call DrawRectangle(mVSP, mCol, strFormat, mStartYofRect, .currentY, 5)
   
   mStartYofPageNo = .currentY
   
   strFormat = "<35|^24|<1|<5|<19   |<1|<15" & VSP_NEW_LINE
   strprint = "||||||หน้าที่" & space$(1) & .CurrentPage & space$(1) & "ของ" & space$(10) & "หน้า|" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
   mStartYofRect = .currentY
  '           "<54                   |<1|<5|<9 |<10|<1|<10|^5;"
   
   strFormat = "^10|^14|<1|^13|<1|^20|<1|^14   |>10|<1|<15" & VSP_NEW_LINE
   strprint = "ยี่ห้อ|รุ่น||เลขที่พ.6-01(ED3)||ประมาณการซ่อม (บาท)||มิเตอร์เมื่อเข้าซ่อม|" & mSTART_METER & "||สำเนาฉบับที่" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   Call DrawRectangle(mVSP, mCol, strFormat, mStartYofRect, .currentY, 1)
   Call DrawRectangle(mVSP, mCol, strFormat, mStartYofRect, .currentY, 2)
   Call DrawRectangle(mVSP, mCol, strFormat, mStartYofRect, .currentY, 4)
   Call DrawRectangle(mVSP, mCol, strFormat, mStartYofRect, .currentY, 6)
   Call DrawRectangle(mVSP, mCol, strFormat, mStartYofRect, .currentY, 8)
   Call DrawRectangle(mVSP, mCol, strFormat, mStartYofRect, .currentY, 9)
   
   
   mStartYofRect = .currentY
   
   '           "^10|^13|<1|^13|<1|^21    |<1|<14   |<10|<1|<15;"
   
   strFormat = "^10|^14|<1|^13|<1|<9|>11|<1|<14   |<10|<1|^15" & VSP_NEW_LINE
   strprint = mEQ_MAKE_NAME & "|" & mEQ_MODEL_NAME & "||" & mREPAIR_REQ_DOC_NO & "||ค่าอะไหล่และวัสดุ|" & Format_Number(mESTIMATE_PART_PRICE, 2, True) & "|||||วันที่ เดือน ปี" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   Call DrawRectangle(mVSP, mCol, strFormat, mStartYofRect, .currentY, 1)
   Call DrawRectangle(mVSP, mCol, strFormat, mStartYofRect, .currentY, 2)
   Call DrawRectangle(mVSP, mCol, strFormat, mStartYofRect, .currentY, 4)
   Call DrawRectangle(mVSP, mCol, strFormat, mStartYofRect, .currentY, 6)
   Call DrawRectangle(mVSP, mCol, strFormat, mStartYofRect, .currentY, 7)
   Call DrawRectangle(mVSP, mCol, strFormat, mStartYofRect, .currentY, 12)
   

   mStartYofRect = .currentY
   
   
   '           "^10|^13|<1|^13|<1|^11|>10|<1|<14   |<10|<1|^15;"
   
   strFormat = "^24    |<1|^13|<1|<9|>11|<1|<14   |^11   |^15" & VSP_NEW_LINE
   strprint = "หมายเลขเครื่องจักร||||แรงงาน|" & Format_Number(mESTIMATE_EFFORT_PRICE, 2, True) & "|||เริ่มงาน|" & mSTART_DATE & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)

   Call DrawRectangle(mVSP, mCol, strFormat, mStartYofRect, .currentY, 1)
   Call DrawRectangle(mVSP, mCol, strFormat, mStartYofRect, .currentY, 5)
   Call DrawRectangle(mVSP, mCol, strFormat, mStartYofRect, .currentY, 6)
   Call DrawRectangle(mVSP, mCol, strFormat, mStartYofRect, .currentY, 9)
   Call DrawRectangle(mVSP, mCol, strFormat, mStartYofRect, .currentY, 10)
   

   mStartYofRect = .currentY
   
   strprint = mDOH_NO & "||||||||แล้วเสร็จ|" & mEND_DATE & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)


   Call DrawRectangle(mVSP, mCol, strFormat, mStartYofRect, .currentY, 1)
   Call DrawRectangle(mVSP, mCol, strFormat, mStartYofRect, .currentY, 9)
   Call DrawRectangle(mVSP, mCol, strFormat, mStartYofRect, .currentY, 10)
   

   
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










