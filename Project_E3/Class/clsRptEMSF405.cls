VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSF405"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Implements clsReport
Private Const MODULE_NAME As String = "clsRptEMSF405"
Private Const REPORT_NAME As String = "รายงานการตรวจสภาพเครื่องจักรกล และยานพาหนะทั่วไป"
Private Const REPORT_NAME2 As String = "ค่าเครื่องจักรกล ของกรมทางหลวง"

Private WithEvents mVSP As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mParam As New Collection
Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean
Private mdteNow As Date
Private mCArrReportN As CGrdArray
Private mCArrReportL1 As CGrdArray 'array for level 1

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
                                   

'/* variable for service E4_GetEquipEvaluate return

Private mSD7_ID As String
Private mOrg_ID As String
Private mORG_CODE_SCODE As String
Private mOrg_Name As String
Private mBudget_Equip_Type As String
Private mSD7_TYPE As String
Private mDOC_NO As String
Private mDOC_DATE As String
Private mBUDGET_YEAR As String
Private mDOH_ID As String
Private mDOH_NO As String
Private mDOH_NAME As String
Private mEQ_MAKE_CODE As String
Private mEQ_MAKE_NAME As String
Private mEQ_MODEL_CODE As String
Private mEQ_MODEL_NAME As String
Private mENGINE_NUM As String
Private mCHASSIS_NUM As String
Private mORG_ID_OPERATE As String
Private mORG_CODE_SCODE_OPERATE As String
Private mORG_NAME_OPERATE As String
Private mDRIVER_NAME As String
Private mMETER As String
Private mFLAG_METER_DAMAGE As String
Private mFLAG_CAN_OPERATE As String
Private mOPERATE_STOP_DATE As String
Private mFLAG_CAN_REPAIR As String
Private mREPAIR_DATE As String
Private mORG_ID_REPAIR As String
Private mORG_CODE_SCODE_REPAIR As String
Private mORG_NAME_REPAIR As String
Private mSUM_AMOUNT As String
Private mEQ_IND_ID As String
Private mEQ_IND_ABBR As String
Private mEQ_IND_DESC As String
Private mEQ_IND_DATE As String
Private mEVALUATE_NAME As String
Private mRemark As String
Private mFLAG_CONFIRM As String
Private mCREATE_USER As String
Private mCREATE_DATETIME As String
Private mUPDATE_USER As String
Private mUPDATE_DATETIME As String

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

Private mBlnPrintPreform As Boolean

Private Sub Class_Initialize()
On Error GoTo ErrHandle
   
   mblnPrintHeader = True
   mblnNewPage = True
   mdteNow = Now
   
   Set mCArrReportN = New CGrdArray
   Set mCArrReportL1 = New CGrdArray
   mCArrReportN.init (CONST_N_COLCOUNT)
   mCArrReportL1.init (CONST_L1_COLCOUNT)
   
   mBudgetEquipTypeDesc = GetBudgetEquiptTypeDesc(gCurrBudgetEquipType)
   
   mStartYofIndex = 10992 '11052 '10989.6 '11088 '10800
   
   
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Class_Initialize")
   err.Raise gErrhandler.LastErrNo, "Class_Initialize", gErrhandler.LastErrMsg
End Sub

Private Sub Class_Terminate()
On Error GoTo ErrHandle

   Call ClearParam
   Set mCArrReportN = Nothing
   Set mCArrReportL1 = Nothing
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
Dim rcode As Long
Dim RowCount As Long
Dim i As Long
Dim pDataN() As String
Dim pDataL1() As String
Dim pTemp() As String

   GetData = False
   
   pSASD = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSASc, pSASD, "SERVICE_OPTION", CStr(IIf(Trim$(mParam("DOC_NO")) <> "", "1", "2"))) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "DOC_NO", mParam("DOC_NO")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSASc, "E4_GetEquipEvaluate", pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT
   
   If Not SASDShow_Return_List(gSASc, pSASD) Then
      GoTo BEFORE_EXIT
   End If
   
   mDOC_NO = SASDGetValue(gSASc, rcode, "DOC_NO")
   mSD7_ID = SASDGetValue(gSASc, rcode, "SD7_ID")
   
   If Trim$(mSD7_ID) <> "" Then
      mBlnPrintPreform = False
   Else
      mBlnPrintPreform = True
   End If
   
   mSD7_TYPE = SASDGetValue(gSASc, rcode, "SD7_TYPE")
   mFLAG_CONFIRM = SASDGetValue(gSASc, rcode, "FLAG_CONFIRM")
   mBUDGET_YEAR = SASDGetValue(gSASc, rcode, "BUDGET_YEAR")
   mDOC_DATE = UserDateToThai(SASDGetValue(gSASc, rcode, "DOC_DATE"), True)
   mDOH_NO = Format_Machine(SASDGetValue(gSASc, rcode, "DOH_NO"), True)
'   mDOH_NAME = SASDGetValue(gSASc, rcode, "DOH_NAME")
   pTemp() = Split(SASDGetValue(gSASc, rcode, "DOH_NAME"), " ")
   If UBound(pTemp()) > 0 Then
      mDOH_NAME = pTemp(0)
   End If
   
   mEQ_MAKE_NAME = SASDGetValue(gSASc, rcode, "EQ_MAKE_NAME")
   mEQ_MODEL_NAME = SASDGetValue(gSASc, rcode, "EQ_MODEL_NAME")
   mMETER = Format_Number(SASDGetValue(gSASc, rcode, "METER"), 0, True, True)
   mFLAG_METER_DAMAGE = SASDGetValue(gSASc, rcode, "FLAG_METER_DAMAGE")
   mENGINE_NUM = SASDGetValue(gSASc, rcode, "ENGINE_NUM")
   mCHASSIS_NUM = SASDGetValue(gSASc, rcode, "CHASSIS_NUM")
   mORG_CODE_SCODE_OPERATE = Format_OrgAddress(SASDGetValue(gSASc, rcode, "ORG_CODE_SCODE_OPERATE"))
   mORG_ID_OPERATE = SASDGetValue(gSASc, rcode, "ORG_ID_OPERATE")
   mDRIVER_NAME = SASDGetValue(gSASc, rcode, "DRIVER_NAME")
   mEQ_IND_ID = SASDGetValue(gSASc, rcode, "EQ_IND_ID")
   mSUM_AMOUNT = Format_Number(SASDGetValue(gSASc, rcode, "SUM_AMOUNT"), 2, True)
   mFLAG_CAN_OPERATE = SASDGetValue(gSASc, rcode, "FLAG_CAN_OPERATE")
   mOPERATE_STOP_DATE = UserDateToThai(SASDGetValue(gSASc, rcode, "OPERATE_STOP_DATE"), True)
   mFLAG_CAN_REPAIR = SASDGetValue(gSASc, rcode, "FLAG_CAN_REPAIR")
   mREPAIR_DATE = UserDateToThai(SASDGetValue(gSASc, rcode, "REPAIR_DATE"), True)
   mORG_CODE_SCODE_REPAIR = Format_OrgAddress(SASDGetValue(gSASc, rcode, "ORG_CODE_SCODE_REPAIR"))
   mORG_ID_REPAIR = SASDGetValue(gSASc, rcode, "ORG_ID_REPAIR")
   mEQ_IND_DATE = UserDateToThai(SASDGetValue(gSASc, rcode, "EQ_IND_DATE"), True)
   mRemark = SASDGetValue(gSASc, rcode, "REMARK")
   mEVALUATE_NAME = SASDGetValue(gSASc, rcode, "EVALUATE_NAME")
   mCREATE_USER = SASDGetValue(gSASc, rcode, "CREATE_USER")
   mCREATE_DATETIME = UserDateToThai(SASDGetValue(gSASc, rcode, "CREATE_DATETIME"))
   mUPDATE_USER = SASDGetValue(gSASc, rcode, "UPDATE_USER")
   mUPDATE_DATETIME = UserDateToThai(SASDGetValue(gSASc, rcode, "UPDATE_DATETIME"))
   
   
   RowCount = val(gSASc.SASDGetValue(rcode, "ROW_COUNT"))

   ReDim pDataN(CONST_N_COLCOUNT - 1) As String
   ReDim pDataL1(CONST_L1_COLCOUNT - 1) As String

   For i = 0 To RowCount - 1
      pDataN(CONST_N_EQ_SYSTEM_LEVEL) = SASDGetValue_Array(gSASc, rcode, "EQ_SYSTEM_LEVEL", i)
      pDataN(CONST_N_REF_EQ_SYSTEM_ID) = SASDGetValue_Array(gSASc, rcode, "REF_EQ_SYSTEM_ID", i)
      pDataN(CONST_N_EQ_SYSTEM_ID) = SASDGetValue_Array(gSASc, rcode, "EQ_SYSTEM_ID", i)
      pDataN(CONST_N_EQ_SYSTEM_CODE) = SASDGetValue_Array(gSASc, rcode, "EQ_SYSTEM_CODE", i)
      pDataN(CONST_N_EQ_SYSTEM_NAME) = SASDGetValue_Array(gSASc, rcode, "EQ_SYSTEM_NAME", i)
      pDataN(CONST_N_REPAIR_TYPE_ID) = SASDGetValue_Array(gSASc, rcode, "REPAIR_TYPE_ID", i)
      pDataN(CONST_N_REPAIR_TYPE_CODE) = SASDGetValue_Array(gSASc, rcode, "REPAIR_TYPE_CODE", i)
      pDataN(CONST_N_REPAIR_TYPE_NAME) = SASDGetValue_Array(gSASc, rcode, "REPAIR_TYPE_NAME", i)
      pDataN(CONST_N_EQ_IND_ID) = SASDGetValue_Array(gSASc, rcode, "EQ_IND_D_ID", i)
      pDataN(CONST_N_AMOUNT) = SASDGetValue_Array(gSASc, rcode, "AMOUNT", i)
      
      If pDataN(CONST_N_EQ_IND_ID) = "-1" Then
         pDataN(CONST_N_EQ_IND_ID) = ""
      End If
      
      mCArrReportN.Add pDataN
      
      If pDataN(CONST_N_EQ_SYSTEM_LEVEL) = "1" Then
         pDataL1(CONST_L1_EQ_SYSTEM_CODE) = SASDGetValue_Array(gSASc, rcode, "EQ_SYSTEM_CODE", i)
         pDataL1(CONST_L1_EQ_SYSTEM_NAME) = SASDGetValue_Array(gSASc, rcode, "EQ_SYSTEM_NAME", i)
         pDataL1(CONST_L1_AMOUNT) = SASDGetValue_Array(gSASc, rcode, "AMOUNT", i)
         mCArrReportL1.Add pDataL1
      End If
   Next
   
   
   
   
   GetData = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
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

      

      If mPrintColumn = 1 Then
         strFormat = CONST_FORMAT_COL1  '"^!3|<!11|^!3|^!3|^3 |<11 |^3 |^3 |^3 |<10 |^3 |^3 |^3 |<10 |^3 |^3 |^3 |<13 |^3 |^3;" '20 cols
         strprint = strprint & String$(16, "|") & VSP_NEW_LINE
         
      ElseIf mPrintColumn = 2 Then
         strFormat = CONST_FORMAT_COL2 '"^3 |<11 |^3 |^3 |^!3|<!11|^!3|^!3|^3 |<10 |^3 |^3 |^3 |<10 |^3 |^3 |^3 |<13 |^3 |^3;" '20 cols
         strprint = String$(4, "|") & strprint & String$(12, "|") & VSP_NEW_LINE
         
      ElseIf mPrintColumn = 3 Then
         strFormat = CONST_FORMAT_COL3 ' "^3 |<11 |^3 |^3 |^3 |<11 |^3 |^3 |^!3|<!10|^!3|^!3|^3 |<10 |^3 |^3 |^3 |<13 |^3 |^3;" '20 cols
         strprint = String$(8, "|") & strprint & String$(8, "|") & VSP_NEW_LINE
         
      ElseIf mPrintColumn = 4 Then
         strFormat = CONST_FORMAT_COL4 '"^3 |<11 |^3 |^3 |^3 |<11 |^3 |^3 |^3 |<10 |^3 |^3 |^!3|<!10|^!3|^!3|^3 |<13 |^3 |^3;" '20 cols
         strprint = String$(12, "|") & strprint & String$(4, "|") & VSP_NEW_LINE
         
      ElseIf mPrintColumn = 5 Then
         strFormat = CONST_FORMAT_COL5 '"^3 |<11 |^3 |^3 |^3 |<11 |^3 |^3 |^3 |<10 |^3 |^3 |^3 |<10 |^3 |^3 |^!3|<!13|^!3|^!3;" '20 cols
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
   err.Raise gErrhandler.LastErrNo, "CheckNewColumn", gErrhandler.LastErrMsg
End Sub


Private Sub PrintDataByColumn(i As Long, pFlagPrintAmountHeader As Boolean)
On Error GoTo ErrHandle
Dim strFormat As String
Dim strprint As String
Dim blnFBold As Boolean
Dim lngFSize As Long
Dim tblBorder As TableBorderSettings
Dim AdjCol As String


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
         
         AdjCol = ""
         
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
     
      
      Call .AddTable_MAdj(strFormat, strprint, mCol(), "|0.95||||0.95||||0.95||||0.95||||0.95||")
      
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
   Call gErrhandler.LogError(MODULE_NAME, "PrintDataByColumn")
   err.Raise gErrhandler.LastErrNo, "PrintDataByColumn", gErrhandler.LastErrMsg
End Sub




'Private Sub PrintDataByColumn(i As Long, pFlagPrintAmountHeader As Boolean)
'On Error GoTo ErrHandle
'Dim strFormat As String
'Dim strPrint As String
'
'With mVSP
'
'      If .currentY >= mStartYofIndex Then  'check more than position of index
'         mPrintColumn = mPrintColumn + 1
'         .currentY = mStartYofPrintDetail
'         If mPrintColumn > 5 Then
'            .NewPage
'            mPrintColumn = 1
'         End If
'      End If
'
'      If mPrintColumn = 1 Then
'
'         '           "20              |20          |19          |19          |22"
'         strFormat = "^!3|<!11|^!3|^!3|^3|<11|^3|^3|^3|<10|^3|^3|^3|<10|^3|^3|^3|<13|^3|^3;" '20 cols
'
'         strPrint = mCArrReportN(i, CONST_N_EQ_SYSTEM_CODE) & "|" & _
'               mCArrReportN(i, CONST_N_EQ_SYSTEM_NAME) & "|" & _
'               mCArrReportN(i, CONST_N_EQ_IND_ID) & "|" & _
'               mCArrReportN(i, CONST_N_REPAIR_TYPE_CODE) & "|" & _
'                 "|" & _
'                 "|" & _
'                 "|" & _
'                 "|" & _
'                 "|" & _
'                 "|" & _
'                 "|" & _
'                 "|" & _
'                 "|" & _
'                 "|" & _
'                 "|" & _
'                 "|" & _
'                 "|" & _
'                 "|" & _
'                 "|" & _
'                 ";"
'      ElseIf mPrintColumn = 2 Then
'
'         '           "20          |20              |19          |19          |22"
'         strFormat = "^3|<11|^3|^3|^!3|<!11|^!3|^!3|^3|<10|^3|^3|^3|<10|^3|^3|^3|<13|^3|^3;" '20 cols
'
'         strPrint = "|" & _
'                 "|" & _
'                 "|" & _
'                 "|" & _
'               mCArrReportN(i, CONST_N_EQ_SYSTEM_CODE) & "|" & _
'               mCArrReportN(i, CONST_N_EQ_SYSTEM_NAME) & "|" & _
'               mCArrReportN(i, CONST_N_EQ_IND_ID) & "|" & _
'               mCArrReportN(i, CONST_N_REPAIR_TYPE_CODE) & "|" & _
'                 "|" & _
'                 "|" & _
'                 "|" & _
'                 "|" & _
'                 "|" & _
'                 "|" & _
'                 "|" & _
'                 "|" & _
'                 "|" & _
'                 "|" & _
'                 "|" & _
'                 ";"
'      ElseIf mPrintColumn = 3 Then
'
'         '           "20          |20          |19              |19          |22"
'         strFormat = "^3|<11|^3|^3|^3|<11|^3|^3|^!3|<!10|^!3|^!3|^3|<10|^3|^3|^3|<13|^3|^3;" '20 cols
'         strPrint = "|" & _
'                 "|" & _
'                 "|" & _
'                 "|" & _
'                 "|" & _
'                 "|" & _
'                 "|" & _
'                 "|" & _
'               mCArrReportN(i, CONST_N_EQ_SYSTEM_CODE) & "|" & _
'               mCArrReportN(i, CONST_N_EQ_SYSTEM_NAME) & "|" & _
'               mCArrReportN(i, CONST_N_EQ_IND_ID) & "|" & _
'               mCArrReportN(i, CONST_N_REPAIR_TYPE_CODE) & "|" & _
'                 "|" & _
'                 "|" & _
'                 "|" & _
'                 "|" & _
'                 "|" & _
'                 "|" & _
'                 "|" & _
'                 ";"
'      ElseIf mPrintColumn = 4 Then
'
'         '           "20          |20          |19          |19              |22"
'         strFormat = "^3|<11|^3|^3|^3|<11|^3|^3|^3|<10|^3|^3|^!3|<!10|^!3|^!3|^3|<13|^3|^3;" '20 cols
'         strPrint = "|" & _
'                 "|" & _
'                 "|" & _
'                 "|" & _
'                 "|" & _
'                 "|" & _
'                 "|" & _
'                 "|" & _
'                 "|" & _
'                 "|" & _
'                 "|" & _
'                 "|" & _
'               mCArrReportN(i, CONST_N_EQ_SYSTEM_CODE) & "|" & _
'               mCArrReportN(i, CONST_N_EQ_SYSTEM_NAME) & "|" & _
'               mCArrReportN(i, CONST_N_EQ_IND_ID) & "|" & _
'               mCArrReportN(i, CONST_N_REPAIR_TYPE_CODE) & "|" & _
'                "|" & _
'                "|" & _
'                "|" & _
'                ";"
'      ElseIf mPrintColumn = 5 Then
'         If pFlagPrintAmountHeader = False Then
'            .currentY = mStartYofHeader
'            strFormat = "^78|^!3|^!13|^!3|^!3;" '5 cols
'            strPrint = "||รายละเอียด|ดัชนีสภาพ|ประเภทการซ่อม;"
'            .StartTable
'               Call .AddTable(strFormat, "", strPrint, mCol, , , , , False)
'               Call .TableCell(1, tcVertical, 1, 4)
'               Call .TableCell(1, tcVertical, 1, 5)
'            .EndTable
'            pFlagPrintAmountHeader = True
'         End If
'
'         '           "20          |20          |19          |19          |22"
'         strFormat = "^3|<11|^3|^3|^3|<11|^3|^3|^3|<10|^3|^3|^3|<10|^3|^3|^!3|<!13|^!3|^!3;" '20 cols
'
'         strPrint = "|" & _
'                 "|" & _
'                 "|" & _
'                 "|" & _
'                 "|" & _
'                 "|" & _
'                 "|" & _
'                 "|" & _
'                 "|" & _
'                 "|" & _
'                 "|" & _
'                 "|" & _
'                 "|" & _
'                 "|" & _
'                 "|" & _
'                 "|" & _
'               mCArrReportN(i, CONST_N_EQ_SYSTEM_CODE) & "|" & _
'               mCArrReportN(i, CONST_N_EQ_SYSTEM_NAME) & "|" & _
'               mCArrReportN(i, CONST_N_EQ_IND_ID) & "|" & _
'               mCArrReportN(i, CONST_N_REPAIR_TYPE_CODE) & ";"
'      End If
'
'
'      Call .AddTable(strFormat, "", strPrint, mCol)
'
'      mLastYofPage = .currentY
'
'      If mPrintColumn = 1 Then
'         Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 1, 4) 'bottom line of each record
'      ElseIf mPrintColumn = 2 Then
'         Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 5, 8) 'bottom line of each record
'      ElseIf mPrintColumn = 3 Then
'         Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 9, 12) 'bottom line of each record
'      ElseIf mPrintColumn = 4 Then
'         Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 13, 16) 'bottom line of each record
'      ElseIf mPrintColumn = 5 Then
'         Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 17, 20) 'bottom line of each record
'      End If
'
'End With
'
'BEFORE_EXIT:
'   Exit Sub
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "PrintDataByColumn")
'   err.Raise gErrhandler.LastErrNo, "PrintDataByColumn", gErrhandler.LastErrMsg
'End Sub

Private Function Operate(blnPreview As Boolean, errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim strFormat As String
Dim strprint As String
Dim i As Long
Dim page As Integer
Dim dblSumAmount As Double
Dim blPrintAmountHeader As Boolean 'flag for check print amount header
Dim startYofRemark As Double
Dim pStartYofTotal  As Double 'Y position of รวมค่าซ่อมทั้งสิ้น
Dim cntAmount As Integer

   Operate = False
   
   If Not GetData(errcode) Then GoTo BEFORE_EXIT
   
   
With mVSP
   .PaperSize = pprA4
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
  
  '            "78 |22"
   strFormat = "^78|^!3|^!19" & VSP_NEW_LINE '3 cols
   strprint = "||ราคาประเมินการปรับซ่อม" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 3, 3)
   
   mStartYofHeader2 = .currentY
   
   '           "78 |22"
   strFormat = "^78|^!3|^!12|^!7" & VSP_NEW_LINE '4 cols
   strprint = "||ระบบ|จำนวนเงิน" & vbCrLf & "(บาท)" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
   
   .currentY = mStartYofPrintDetail
   
   Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 4, mStartYofHeader2, .currentY) 'this line protect space from head and data of Amount
   
   '           "78  |22"
   strFormat = "^!78|^!3|<!12|>!7" & VSP_NEW_LINE '4 cols
   cntAmount = 0
   For i = 1 To MAX_LEVEL1 'mCArrReportL1.ItemCount 'Fix 12 record
      strprint = "|" & _
           mCArrReportL1(i, CONST_L1_EQ_SYSTEM_CODE) & "|" & _
           mCArrReportL1(i, CONST_L1_EQ_SYSTEM_NAME) & "|" & _
           Format(mCArrReportL1(i, CONST_L1_AMOUNT), "#,##0.00") & VSP_NEW_LINE
'      CheckNewPage
      Call .AddTable(strFormat, "", strprint, mCol)
      dblSumAmount = dblSumAmount + val(Format(mCArrReportL1(i, CONST_L1_AMOUNT), "###0.00"))
      If Trim$(Format(mCArrReportL1(i, CONST_L1_AMOUNT), "#,##0.00")) <> "" Then
         cntAmount = cntAmount + 1
      End If
      Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 2, 4) ' line split each L1
   Next i
   
   
   pStartYofTotal = mStartYofIndex - 2335.2
   
   '/* print empty 2 line
   If Format(.currentY + 333.6, "###0.00") <= Format(pStartYofTotal, "###0.00") Then
      strprint = "|||" & VSP_NEW_LINE
      Call .AddTable(strFormat, "", strprint, mCol)
      Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 2, 4)
   End If
   If Format(.currentY + 333.6, "###0.00") <= Format(pStartYofTotal, "###0.00") Then
      strprint = "|||" & VSP_NEW_LINE
      Call .AddTable(strFormat, "", strprint, mCol)
      Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 2, 4)
   End If
   '*/
   
   ' text Height of /* to  */   =2335.2
   '/*
    '           "^78|^!3|<!12|>!7;" '4 cols
   strFormat = "^!78|^!15    |>!7" & VSP_NEW_LINE '3 cols
   If cntAmount > 0 Then
      strprint = "|รวมค่าซ่อมทั้งสิ้น|" & mSUM_AMOUNT & VSP_NEW_LINE
   Else
      strprint = "|รวมค่าซ่อมทั้งสิ้น|" & "" & VSP_NEW_LINE
   End If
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
   
   If mBlnPrintPreform Then
      mORG_CODE_SCODE_REPAIR = ""
   End If
   strprint = "|ควรซ่อมที่" & "|" & mORG_CODE_SCODE_REPAIR & VSP_NEW_LINE
   CheckNewPage
   Call .AddTable(strFormat, "", strprint, mCol)
   Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 2, 3)

   strprint = "|ควรเตรียมการซ่อม" & "|" & mREPAIR_DATE & VSP_NEW_LINE
   CheckNewPage
   Call .AddTable(strFormat, "", strprint, mCol)
   Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 2, 3)
   '*/
   
  
   '/* Print Remark
  
   mblnPrintHeader = False
   Call .NewPage
   
   mblPrintLeftRightLine = False
   mblPrintBottomLine = False
   
   startYofRemark = 1440 * 4
   
   
   .currentY = startYofRemark
   
   strFormat = "^50|<35|<15" & VSP_NEW_LINE
   strprint = "|ข้อเสนอแนะ|" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
   
   .currentY = startYofRemark + 400
   
   Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 2, 2)
   
   strFormat = "^50|<35|<15" & VSP_NEW_LINE
   strprint = "|" & mRemark & "|" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
   
   
   .currentY = 1440 * 6
   
   Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 2, startYofRemark + 400, .currentY)
   Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 3, startYofRemark + 400, .currentY)
   Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 2, 2)
   
   .currentY = .currentY + 200
   
   '           "^!50|<!35         |<15;"
   strFormat = "^50|<50" & VSP_NEW_LINE
   strprint = "|วันที่ตรวจสภาพ:" & space$(5) & mEQ_IND_DATE & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
   .currentY = .currentY + 200
   
   '           "^!50|<!35    |<15;"
   strFormat = "^65|<5|^19|<1|<15" & VSP_NEW_LINE
   If mEVALUATE_NAME <> "" Then
      strprint = "|" & "ลงชื่อ |( " & mEVALUATE_NAME & " )||" & VSP_NEW_LINE
   Else
      strprint = "|" & "ลงชื่อ (|" & mEVALUATE_NAME & "|)|" & VSP_NEW_LINE
   End If
   Call .AddTable(strFormat, "", strprint, mCol)
   
   .EndDoc
   
   For page = 1 To .PageCount
      .StartOverlay page
      
      .TextAlign = taCenterMiddle
      .currentY = mStartYofIndex
      .FontName = G_FONTNAMEPAGEDATE
      .FontSize = 12 'G_FONTSIZEPAGEDATE
      .FontBold = G_FONTBOLDPAGEDATE
      
      If page <> .PageCount Then
          .currentX = 3000
         .Text = "ดัชนีสภาพฯ" & space$(5) & "0 = จำหน่าย (1%)" & space$(5) & "1 = ซ่อมปรับปรุงสภาพ ทั้งคัน (10%)" & space$(5) & "2 = ซ่อมปรับปรุงสภาพ (30%)" & space$(5) & "3 = ซ่อมบำรุง (50%)" & space$(5) & "4 = ใช้งานได้ดี (70%)" & space$(5) & "5 = เครื่องจักรฯใหม่ (90%)"
      End If
              
      .TextAlign = taRightBottom
      .currentY = SmartIIf(.Orientation = orLandscape, G_PAGING_REPORT_LANDSCAPE_Y, G_PAGING_REPORT_PORTRAIT_Y)
      .FontName = G_FONTNAMEPAGEDATE
      .FontSize = G_FONTSIZEPAGEDATE
      .FontBold = G_FONTBOLDPAGEDATE
      .Text = "หน้าที่ " & page & "/" & .PageCount & " "
      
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
   err.Raise gErrhandler.LastErrNo, "CheckNewPage", gErrhandler.LastErrMsg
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
    err.Raise gErrhandler.LastErrNo, "ClearParam", gErrhandler.LastErrMsg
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
   err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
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
   err.Raise gErrhandler.LastErrNo, "mVSP_EndPage", gErrhandler.LastErrMsg
End Sub

Private Sub mVSP_NewPage()
On Error GoTo ErrHandle
Dim strFormat As String
Dim strprint As String
Dim LastY As Double
Dim strTemp As String
Dim blnFBold As Boolean
Dim lngFSize As Long
Dim tblBorder As TableBorderSettings

   If Not mblnNewPage Then GoTo BEFORE_EXIT

With mVSP

   lngFSize = .FontSize
   blnFBold = .FontBold
   tblBorder = .TableBorder

   LastY = .currentY

   .FontName = G_FONTNAMETOP
   .FontSize = G_FONTSIZETOP
   .FontBold = G_FONTBOLDTOP
   strFormat = "<10|^80|^10" & VSP_NEW_LINE
   strprint = "|" & mBudgetEquipTypeDesc & REPORT_NAME2 & "|" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
   .currentY = LastY
   
   .FontName = G_FONTNAMEDETAIL
   .FontSize = 12 'G_FONTSIZEDETAIL
   .FontBold = G_FONTBOLDDETAIL
   strprint = mBudgetEquipTypeDesc & "||" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
   LastY = .currentY
   
   .FontName = G_FONTNAMETOP
   .FontSize = G_FONTSIZETOP
   .FontBold = G_FONTBOLDTOP
   strprint = "|" & REPORT_NAME & "|" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
   
   .currentY = LastY
   
   .FontName = G_FONTNAMEPAGEDATE
   .FontSize = 12 'G_FONTSIZEPAGEDATE
   .FontBold = G_FONTBOLDPAGEDATE
   strFormat = "<5|<95" & VSP_NEW_LINE
   If mBlnPrintPreform Then
      strprint = "หน่วยงาน|" & "" & VSP_NEW_LINE
   Else
      strprint = "หน่วยงาน|" & gUser.Org_FullName & VSP_NEW_LINE
   End If
   Call .AddTable(strFormat, "", strprint, mCol)

   mStartYofRect = .currentY

   .FontName = G_FONTNAMEDETAIL
   .FontSize = 12 'G_FONTSIZEDETAIL
   .FontBold = G_FONTBOLDDETAIL
   strFormat = "^14|^17|^17|^11|^12|^5|^11|<1|^8|^4" & VSP_NEW_LINE '10 cols
   strprint = "ประเภทเครื่องจักร|ยี่ห้อ|รุ่น|||เลขที่|" & mDOC_NO & "||สำเนาฉบับที่|" & VSP_NEW_LINE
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
   strprint = mDOH_NAME & "|" & mEQ_MAKE_NAME & "|" & mEQ_MODEL_NAME & "|||||||" & VSP_NEW_LINE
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
   If mBlnPrintPreform Then
      mDOH_NO = ""
      mORG_CODE_SCODE_OPERATE = ""
   End If
   strprint = mDOH_NO & "|" & mCHASSIS_NUM & "|" & mENGINE_NUM & "|" & mORG_CODE_SCODE_OPERATE & "|" & mDRIVER_NAME & "|" & mMETER & strTemp & "||" & mID$(mDOC_DATE, 1, 1) & "|" & mID$(mDOC_DATE, 2, 1) & "|" & mID$(mDOC_DATE, 4, 1) & "|" & mID$(mDOC_DATE, 5, 1) & "|" & mID$(mDOC_DATE, 9, 1) & "|" & mID$(mDOC_DATE, 10, 1) & VSP_NEW_LINE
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
   err.Raise gErrhandler.LastErrNo, "mVSP_NewPage", gErrhandler.LastErrMsg

End Sub


 
 
