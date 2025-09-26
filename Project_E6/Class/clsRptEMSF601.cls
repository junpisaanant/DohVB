VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSF601"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False

Option Explicit

Option Base 1
Implements ClsReport
Private Const MODULE_NAME = "clsRptEMSF601"   '"พ. 1-01"
Private Const SCREEN_ID = "EMSF601"
Private Const TITLE_NAME = "กรมทางหลวง"
Private Const TITLE_NAME2 = "แบบรายงานขอซื้อ / จ้าง"
Private Const C_ORIENTATION = orPortrait

Private Const C_MARGIN_END_PAGE_BOX = 1440

Private Const C_HEAD_FILE_FORMAT As String = "<100" & VSP_NEW_LINE
Private Const COLUMN_FORMAT  As String = "^5|^6|^7|^44|^18|^20" & VSP_NEW_LINE
Private Const COLUMN_FORMAT1  As String = "^5|^6|^7|^44|^8|^10|^10|^10" & VSP_NEW_LINE
Private Const DETAIL_FORMAT  As String = "^5|>6|<7|<44|^8|>10|>10|>10" & VSP_NEW_LINE
Private Const REMARK_FORMAT As String = "^5|>6|<7|<82" & VSP_NEW_LINE
Private Const SUMMARY_FORMAT  As String = "^5|>6|<7|<44|^8|>10|>10|>10" & VSP_NEW_LINE
Private Const TOTAL_FORMAT  As String = "^5|>6|<7|>44|^8|>10|>10|>10" & VSP_NEW_LINE
Private Const COMMITTEE_FORMAT As String = "^5|>6|<7|<~44|^8|<20|^10" & VSP_NEW_LINE

Private Const CONST_ADJ_Y = 100
Private Const BOXCHECKYES = "þ"
Private Const BOXCHECKNO = "o"

Private Const CONST_COL_COUNT = 9
Private Const CONST_NO = 0
Private Const CONST_QUANTITY = 1
Private Const CONST_UNIT_NAME = 2
Private Const CONST_PART_CODE = 3 '
Private Const CONST_PART_NAME = 4
Private Const CONST_LAST_PRICE_DATE = 5
Private Const CONST_LAST_PRICE = 6
Private Const CONST_QUOTATION_PRICE = 7
Private Const CONST_QUOTATION_MNY = 8

Private Const SERVICE_COL_COUNT = 8
Private Const SERVICE_NO = 0
Private Const SERVICE_QUANTITY = 1
Private Const SERVICE_UNIT = 2
Private Const SERVICE_DESCRIPTION = 3 '
Private Const SERVICE_LAST_PRICE_DATE = 4
Private Const SERVICE_LAST_PRICE = 5
Private Const SERVICE_PRICE = 6
Private Const SERVICE_PRICE_MNY = 7

Private F101_ID As String
Private F101_NO As String
Private F101_DATE As String
Private SUBJECT As String
Private Inform As String
Private REASON As String
Private Req_Type As String
Private MODULE_PRICE As String

Private PROCURE_TYPE As String
Private PROCURE_METHOD As String
Private PROCURE_REASON As String
Private EXPECT_PRICE As String
Private EXPECT_DATE As String
Private EXPECT_DATE_TYPE As String
Private COMMITTEE1_NAME As String
Private COMMITTEE1_POS As String
Private COMMITTEE2_NAME As String
Private COMMITTEE2_POS As String
Private COMMITTEE3_NAME As String
Private COMMITTEE3_POS As String
Private TOT_LIST As String
Private TOT_QUANTITY As Double
Private TOT_AMOUNT As String
Private COMMITTEE1_G1_NAME As String
Private COMMITTEE2_G1_NAME As String
Private COMMITTEE3_G1_NAME As String
Private COMMITTEE1_G2_NAME As String
Private COMMITTEE2_G2_NAME As String
Private COMMITTEE3_G2_NAME As String
Private COMMITTEE1_G1_POS As String
Private COMMITTEE2_G1_POS As String
Private COMMITTEE3_G1_POS As String
Private COMMITTEE1_G2_POS As String
Private COMMITTEE2_G2_POS As String
Private COMMITTEE3_G2_POS As String
Private RECEIVE_CASE1_NAME As String
Private RECEIVE_CASE1_POS As String
Private RECEIVE_CASE2_NAME As String
Private RECEIVE_CASE2_POS As String

Private FROM_ORG_NAME As String
Private Org_Name As String

Private F126_NO As String
Private TAMBON As String
Private PRV_NAME As String

Private Org_Level As String

Private mCgrdArray As CgrdArray
Private mDohArray As CgrdArray
Private mExcel As Object
Private WithEvents mVSP As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mParam As New Collection
Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean
Private mblnBfooter As Boolean
Private m_PWidth As Long
Private m_LWidth As Long
Private m_strHdrTables(5) As String
Private m_strFormats(5) As String
Private Const mBufHight As Double = 5000 '5338

Dim Last_Record As Boolean
Dim current_page As Long
Dim RowCount As Long
Dim rcode As Long
Dim pData() As String
Dim mXX As Long
Dim mYY As Double
Dim mcur_Y_committee As Double
Dim startY As Double
Dim endY As Double
Dim strprint As String
Dim pCol() As Long
Dim strFormat As String
Dim mSumPriceAssign() As Double
Dim mSumPriceReal() As Double
Dim mTB_null As Long

'22/04/2548
Dim mVAT_TYPE As String
Dim mVAT_RATE As String
Dim mVAT_AMOUNT As String
Dim mTot_Amount As String
Dim mTOT_AMOUNT_NOVAT As String
Dim mREMARK1 As String
Dim mREMARK2 As String
Dim mREMARK3 As String
Dim mREMARK4 As String
Dim mREMARK5 As String
'22/04/2548

'16/02/2549
Private mPROPOSE_NAME As String
Private mPROPOSE_POS As String
Private mCONTROL_BUDGET_NAME As String
Private mCONTROL_BUDGET_POS As String
Private mAPPROVE_NAME As String
Private mAPPROVE_POS As String
'16/02/2549

'03/06/2554
Private mAUDIT_NAME As String
Private mAUDIT_POS As String

Private mAUDIT_DATE As String

Private mAPPROVE_DATE As String
Private mPROPOSE_DATE As String
Private mCONTROL_BUDGET_DATE As String
'03/06/2554

'18/01/2555
Private Enum GDCOL
   C_PLAN_CODE = 0
   C_PROJECT_CODE
   C_FUND_CODE
   C_MONEY_CODE
   
   C_EXP_GROUP_NAME
   C_ACC_CODE
   C_ACC_NAME
   
   C_RESERVE_AMT
   C_COUNT
End Enum

Private Enum DOH_COL
   C_DOH_NO = 0
   C_PRICE_PER_DOH
   C_DOH_CNT
End Enum

Private Const ACCOUNT_TABLE_HEADER As String = "^!10|^!11|^!22|^!15|^!43|^18" & VSP_NEW_LINE
Private Const ACCOUNT_TABLE_DETAIL As String = "<!10|<!11|<!22|^!15|<!43|>18" & VSP_NEW_LINE

Private mAccountTable As String

Private mImplementFlag As String
Private mReserveStatus As String
'18/01/2555

Private mLastPage As Boolean

Private Sub Class_Initialize()
On Error GoTo ErrHandle
    mblnPrintHeader = True
    mblnNewPage = True
    mblnBfooter = True
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "Class_Initialize")
    Err.Raise gErrhandler.LastErrNo, "Class_Initialize", gErrhandler.LastErrMsg
End Sub

Private Sub Class_Terminate()
On Error GoTo ErrHandle
   Call ClearParam
   Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "Class_Terminate")
    Err.Raise gErrhandler.LastErrNo, "Class_Terminate", gErrhandler.LastErrMsg
End Sub

Private Sub clsReport_AddParam(ByVal varItem As Variant, ByVal strName As String)
On Error GoTo ErrHandle
    Call mParam.Add(varItem, strName)
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError("MODULE_NAME", "clsReport_AddParam")
    Err.Raise gErrhandler.LastErrNo, "clsReport_AddParam", gErrhandler.LastErrMsg
End Sub

Private Property Set clsReport_CGridArray(RHS As CgrdArray)
   
'   Set mcgrdArray = RHS
'   mcgrdArray.Init (CONST_COL_COUNT)
   
End Property

Private Property Let clsReport_CGridArrayIndex(RHS As Long)

End Property

Private Sub clsReport_ClearParam()
On Error GoTo ErrHandle
    Call ClearParam
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "clsReport_ClearParam")
    Err.Raise gErrhandler.LastErrNo, "clsReport_ClearParam", gErrhandler.LastErrMsg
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
Private Property Set clsReport_Excel(RHS As Object)
On Error GoTo ErrHandle
   Set mExcel = RHS
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropSet_clsReport_Excel")
   Err.Raise gErrhandler.LastErrNo, "PropSet_clsReport_Excel", gErrhandler.LastErrMsg
End Property

Private Function clsReport_ExcelPrint(Errcode As Long) As Boolean
On Error GoTo ErrHandle
   If mExcel Is Nothing Then Exit Function
   clsReport_ExcelPrint = ExcelPrint(Errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_ExcelPrint")
   Err.Raise gErrhandler.LastErrNo, "clsReport_ExcelPrint", gErrhandler.LastErrMsg
End Function

Public Function ExcelPrint(Errcode As Long) As Boolean
On Error GoTo ErrHandle
   ExcelPrint = False
   
   ExcelPrint = True
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ExcelPrint")
   Err.Raise gErrhandler.LastErrNo, "ExcelPrint", gErrhandler.LastErrMsg
End Function

Private Property Set clsReport_VSPrinter(RHS As SVSP)
On Error GoTo ErrHandle
   Set mVSP = RHS
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropSet_clsReport_VSPrinter")
   Err.Raise gErrhandler.LastErrNo, "PropSet_clsReport_VSPrinter", gErrhandler.LastErrMsg
End Property

Private Function clsReport_Previews(Errcode As Long) As Boolean
On Error GoTo ErrHandle
   If mVSP Is Nothing Then Exit Function
   clsReport_Previews = Previews(Errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Previews")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Previews", gErrhandler.LastErrMsg
End Function

Private Function clsReport_Prints(Errcode As Long) As Boolean
On Error GoTo ErrHandle
   If mVSP Is Nothing Then Exit Function
   clsReport_Prints = Prints(Errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Prints")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Prints", gErrhandler.LastErrMsg
End Function

Public Function Previews(Errcode As Long) As Boolean
On Error GoTo ErrHandle

   
'   Set mcgrdArray = New CgrdArray
   
   If Not Operate(Errcode) Then
      Previews = False
      GoTo BEFORE_EXIT
   End If
'   Call Operate
   Previews = True
   
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Previews")
   Err.Raise gErrhandler.LastErrNo, "Previews", gErrhandler.LastErrMsg
End Function

Public Function Prints(Errcode As Long) As Boolean
On Error GoTo ErrHandle
   'Prints = Operate(False, ErrCode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Prints")
   Err.Raise gErrhandler.LastErrNo, "Prints", gErrhandler.LastErrMsg
End Function

Private Sub mVSP_EndPage()
On Error GoTo ErrHandle

   
   If Not mLastPage Then GoTo BEFORE_EXIT

   Call DrawLineVerticalSpecial(mVSP, pCol, "^5|^90|^5" & VSP_NEW_LINE, 1, IIf(startY = G_MARGINTOP, C_MARGIN_END_PAGE_BOX, startY), mVSP.currentY)
   'Call DrawLineVerticalSpecial(mVSP, pCol, "^5|^90|^5" & VSP_NEW_LINE, 3, startY, mVSP.currentY)
   Call DrawLineVerticalSpecial(mVSP, pCol, "^5|^90|^5" & VSP_NEW_LINE, 4, IIf(startY = G_MARGINTOP, C_MARGIN_END_PAGE_BOX, startY), mVSP.currentY)
   mVSP.FontSize = 10
     strFormat = "^1|<98|^1" & VSP_NEW_LINE
   strprint = "|หมายเหตุ  กรณีจ้างใดที่ไม่สามารถใช้แบบฟอร์มนี้ได้  ขอให้ดำเนินการให้เป็นไปตามระเบียบสำนักนายกรัฐมนตรีว่าด้วยการพัสดุ พ.ศ. 2535 และที่แก้ไขเพิ่มเติม|"
   Call mVSP.AddTable(strFormat, "", strprint, pCol, , , , , , True)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_EndPage")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mVSP_NewPage()
On Error GoTo ErrHandle
   Dim TextAlign As TextAlignSettings
   Dim blnFBold As Boolean
   Dim blnFItalic As Boolean
   Dim blnFUnderLine As Boolean
   Dim intFSize As Integer
   Dim tblBorder As TableBorderSettings
   Dim strReportCode As String
   Dim strReportName As String
   Dim strDate As String
   
   With mVSP
      
      blnFBold = .FontBold
      intFSize = .FontSize
      tblBorder = .TableBorder

      If Not mblnNewPage Then Exit Sub
      .FontName = G_FONTNAMEDETAIL
      .FontSize = G_FONTSIZEDETAIL
      .FontBold = G_FONTBOLDDETAIL
      .TableBorder = tbNone
      If current_page = 1 Then
         Call Print_H_Report
'         Current_Page = 2
      End If
      current_page = current_page + 1
      If Last_Record = False Then
         Call PrintHeader
      End If
      
      startY = .currentY
      
      .TableBorder = tblBorder
      
      If mLastPage Then
         Call DrawLineHorizonSpecial(mVSP, pCol, "^50|^50" & VSP_NEW_LINE, 1, 2)
         'Call .DrawLine(.currentX + .MarginLeft, .currentY + .MarginTop, .PageWidth - (.MarginLeft + .MarginRight))
      End If
   
   End With
   
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_NewPage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_NewPage", gErrhandler.LastErrMsg
End Sub

Private Function GetData(Errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim sData As String
Dim pSASD As Long
Dim rcode As Long
Dim i As Long
   GetData = False


   pSASD = gSASc.SASDAlloc

   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   If Not SASDAddVar(gSASc, pSASD, "F101_NO", mParam("F101_NO")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", mParam("BUDGET_TYPE")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", mParam("ORG_ID")) Then GoTo BEFORE_EXIT
   
   
   ' If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT

'###################################  CALL SERVICE  ####################################'

'   rcode = gSASc.CallService("E6_GetF101", pSASD, 360)
'
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , "E6_GetF101" & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSASc, "E6_GetF101", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   'Check data
    
   If Not SASDShow_Return_Get(gSASc, rcode) Then GoTo BEFORE_EXIT

'   Output Data
   F101_ID = SASDGetValue(gSASc, rcode, "F101_ID")
   F101_NO = SASDGetValue(gSASc, rcode, "F101_NO")
   F101_DATE = SASDGetValue(gSASc, rcode, "F101_DATE")
   Inform = SASDGetValue(gSASc, rcode, "INFORM")
   SUBJECT = SASDGetValue(gSASc, rcode, "SUBJECT")
   REASON = SASDGetValue(gSASc, rcode, "REASON")
   gCurrReq_Type = SASDGetValue(gSASc, rcode, "REQ_TYPE")
   If SASDGetValue(gSASc, rcode, "MODULE_PRICE") = gModulePrice.PRICE Then
      MODULE_PRICE = gModulePrice.PriceName
   ElseIf SASDGetValue(gSASc, rcode, "MODULE_PRICE") = gModulePrice.PriceAndQuality Then
      MODULE_PRICE = gModulePrice.PriceAndQualityName
   End If
   
   PROCURE_METHOD = SASDGetValue(gSASc, rcode, "PROCURE_METHOD_DESC")
   
   PROCURE_REASON = SASDGetValue(gSASc, rcode, "PROCURE_REASON")
   EXPECT_PRICE = SASDGetValue(gSASc, rcode, "EXPECT_PRICE")
   EXPECT_DATE = SASDGetValue(gSASc, rcode, "EXPECT_DATE")
   EXPECT_DATE_TYPE = SASDGetValue(gSASc, rcode, "EXPECT_DATE_TYPE")
   COMMITTEE1_NAME = SASDGetValue(gSASc, rcode, "COMMITTEE1_NAME")
   COMMITTEE1_POS = SASDGetValue(gSASc, rcode, "COMMITTEE1_POS")
   COMMITTEE2_NAME = SASDGetValue(gSASc, rcode, "COMMITTEE2_NAME")
   COMMITTEE2_POS = SASDGetValue(gSASc, rcode, "COMMITTEE2_POS")
   COMMITTEE3_NAME = SASDGetValue(gSASc, rcode, "COMMITTEE3_NAME")
   COMMITTEE3_POS = SASDGetValue(gSASc, rcode, "COMMITTEE3_POS")
   TOT_LIST = SASDGetValue(gSASc, rcode, "TOT_LIST")
   TOT_AMOUNT = SASDGetValue(gSASc, rcode, "TOT_AMOUNT")
      
   COMMITTEE1_G1_NAME = SASDGetValue(gSASc, rcode, "COMMITTEE1_G1_NAME")
   COMMITTEE1_G1_POS = SASDGetValue(gSASc, rcode, "COMMITTEE1_G1_POS")
   COMMITTEE2_G1_NAME = SASDGetValue(gSASc, rcode, "COMMITTEE2_G1_NAME")
   COMMITTEE2_G1_POS = SASDGetValue(gSASc, rcode, "COMMITTEE2_G1_POS")
   COMMITTEE3_G1_NAME = SASDGetValue(gSASc, rcode, "COMMITTEE3_G1_NAME")
   COMMITTEE3_G1_POS = SASDGetValue(gSASc, rcode, "COMMITTEE3_G1_POS")
   COMMITTEE1_G2_NAME = SASDGetValue(gSASc, rcode, "COMMITTEE1_G2_NAME")
   COMMITTEE1_G2_POS = SASDGetValue(gSASc, rcode, "COMMITTEE1_G2_POS")
   COMMITTEE2_G2_NAME = SASDGetValue(gSASc, rcode, "COMMITTEE2_G2_NAME")
   COMMITTEE2_G2_POS = SASDGetValue(gSASc, rcode, "COMMITTEE2_G2_POS")
   COMMITTEE3_G2_NAME = SASDGetValue(gSASc, rcode, "COMMITTEE3_G2_NAME")
   COMMITTEE3_G2_POS = SASDGetValue(gSASc, rcode, "COMMITTEE3_G2_POS")
   
   RECEIVE_CASE1_NAME = SASDGetValue(gSASc, rcode, "RECEIVE_CASE1_NAME")
   RECEIVE_CASE1_POS = SASDGetValue(gSASc, rcode, "RECEIVE_CASE1_POS")
   RECEIVE_CASE2_NAME = SASDGetValue(gSASc, rcode, "RECEIVE_CASE2_NAME")
   RECEIVE_CASE2_POS = SASDGetValue(gSASc, rcode, "RECEIVE_CASE2_POS")
   
   
   '22/04/2548
   mVAT_TYPE = SASDGetValue(gSASc, rcode, "VAT_TYPE")
   mVAT_RATE = SASDGetValue(gSASc, rcode, "VAT_RATE")
   mVAT_AMOUNT = SASDGetValue(gSASc, rcode, "VAT_AMOUNT")
   mTot_Amount = SASDGetValue(gSASc, rcode, "TOT_AMOUNT")
   mTOT_AMOUNT_NOVAT = SASDGetValue(gSASc, rcode, "TOT_AMOUNT_NOVAT")
   
   mREMARK1 = SASDGetValue(gSASc, rcode, "REMARK1")
   mREMARK2 = SASDGetValue(gSASc, rcode, "REMARK2")
   mREMARK3 = SASDGetValue(gSASc, rcode, "REMARK3")
   mREMARK4 = SASDGetValue(gSASc, rcode, "REMARK4")
   mREMARK5 = SASDGetValue(gSASc, rcode, "REMARK5")
   '22/04/2548
   
   '16/02/2549
   mPROPOSE_NAME = SASDGetValue(gSASc, rcode, "PROPOSE_NAME")
   mPROPOSE_POS = SASDGetValue(gSASc, rcode, "PROPOSE_POS")
   
   mCONTROL_BUDGET_NAME = SASDGetValue(gSASc, rcode, "CONTROL_BUDGET_NAME")
   mCONTROL_BUDGET_POS = SASDGetValue(gSASc, rcode, "CONTROL_BUDGET_POS")
   
   mAPPROVE_NAME = SASDGetValue(gSASc, rcode, "APPROVE_NAME")
   mAPPROVE_POS = SASDGetValue(gSASc, rcode, "APPROVE_POS")
   '16/02/2549
   
   '03/06/2554
   mAUDIT_NAME = SASDGetValue(gSASc, rcode, "AUDIT_NAME")
   mAUDIT_POS = SASDGetValue(gSASc, rcode, "AUDIT_POS")
   
   mAUDIT_DATE = ThaiDate(SASDGetValue(gSASc, rcode, "AUDIT_DATE"))
   mAPPROVE_DATE = ThaiDate(SASDGetValue(gSASc, rcode, "APPROVE_DATE"))
   mCONTROL_BUDGET_DATE = ThaiDate(SASDGetValue(gSASc, rcode, "CONTROL_BUDGET_DATE"))
   mPROPOSE_DATE = ThaiDate(SASDGetValue(gSASc, rcode, "PROPOSE_DATE"))
   '03/06/2554
   
   '19/06/2555
   mImplementFlag = SASDGetValue(gSASc, rcode, "ACC_IMPLEMENT_FLAG")
   mReserveStatus = SASDGetValue(gSASc, rcode, "RESERVE_STATUS")
   
   
   'OUTPUT RELATION
   Set mCgrdArray = New CgrdArray
   
   If gCurrReq_Type = gFlagForRepair.Repair Or gCurrReq_Type = gFlagForRepair.Stock Then
      sData = gSASc.SASDGetValue(rcode, "ROW_COUNT_1")
      RowCount = val(sData)
      mCgrdArray.init (CONST_COL_COUNT)
      mCgrdArray.Clear
      ReDim pData(0 To CONST_COL_COUNT - 1) As String
      For i = 0 To RowCount - 1
         pData(CONST_NO) = SASDGetValue_Array(gSASc, rcode, "F101_ORDER_N", i)
         pData(CONST_QUANTITY) = Format_Number(SASDGetValue_Array(gSASc, rcode, "QUANTITY", i), 0, True)
         pData(CONST_UNIT_NAME) = SASDGetValue_Array(gSASc, rcode, "UNIT_SHORT_NAME", i)
         pData(CONST_PART_CODE) = SASDGetValue_Array(gSASc, rcode, "PART_CODE", i)
         pData(CONST_PART_NAME) = SASDGetValue_Array(gSASc, rcode, "PART_NAME", i)
         pData(CONST_LAST_PRICE_DATE) = ThaiDate(SASDGetValue_Array(gSASc, rcode, "LAST_PRICE_DATE", i))
         pData(CONST_LAST_PRICE) = SASDGetValue_Array(gSASc, rcode, "LAST_PRICE", i)
         pData(CONST_QUOTATION_PRICE) = SASDGetValue_Array(gSASc, rcode, "QUOTATION_PRICE", i)
         pData(CONST_QUOTATION_MNY) = pData(CONST_QUANTITY) * pData(CONST_QUOTATION_PRICE)
         TOT_QUANTITY = TOT_QUANTITY + pData(CONST_QUANTITY)
         '/* kam add  22/6/2547
         If pData(CONST_LAST_PRICE_DATE) = "01/01/2547" And val(pData(CONST_LAST_PRICE)) = 0 Then
            pData(CONST_LAST_PRICE_DATE) = ""
            pData(CONST_LAST_PRICE) = 0
         End If
         mCgrdArray.Add pData
         
         '*/

      Next i
      
   ElseIf gCurrReq_Type = gFlagForRepair.Private Then
      sData = gSASc.SASDGetValue(rcode, "ROW_COUNT_2")
      RowCount = val(sData)
      mCgrdArray.init (SERVICE_COL_COUNT)
      mCgrdArray.Clear
      ReDim pData(0 To SERVICE_COL_COUNT - 1) As String
      For i = 0 To RowCount - 1
         pData(SERVICE_NO) = i + 1
         pData(SERVICE_QUANTITY) = SASDGetValue_Array(gSASc, rcode, "QUANTITY", i)
         pData(SERVICE_UNIT) = SASDGetValue_Array(gSASc, rcode, "UNIT", i)
         pData(SERVICE_DESCRIPTION) = SASDGetValue_Array(gSASc, rcode, "DESCRIPTION", i)
         pData(SERVICE_PRICE) = SASDGetValue_Array(gSASc, rcode, "PRICE", i)
         pData(SERVICE_PRICE_MNY) = pData(SERVICE_QUANTITY) * pData(SERVICE_PRICE)
         TOT_QUANTITY = TOT_QUANTITY + pData(SERVICE_QUANTITY)
         mCgrdArray.Add pData
         
      Next i
   End If
   

'ส่วนของหน้าตาราง รหัสบัญชี
   Dim cls As clsPipeData
   Dim mCArrayAcc As CgrdArray
   Dim strMainActivity As String
   Dim dblTotalReserveAmt As Double
   Dim lngSout As Long, lngRowCount As Long, lngColCount As Long
   
   Set cls = New clsPipeData
   Set mCArrayAcc = New CgrdArray
   lngSout = rcode
   
   mCArrayAcc.init (GDCOL.C_COUNT)
   ReDim strData(0 To GDCOL.C_COUNT) As String
   Set cls = New clsPipeData
   
   lngRowCount = val(SASDGetValue(gSASc, lngSout, "ACC_TABLE_RCNT"))
   lngColCount = val(SASDGetValue(gSASc, lngSout, "ACC_TABLE_CCNT"))

   If lngRowCount > 0 Then
      With cls
         If Not .init(gSASc, ColumnPipe, lngRowCount, GDCOL.C_COUNT, lngSout) Then
            GoTo BEFORE_EXIT
         End If
         
         Call .SetValue(GDCOL.C_ACC_CODE, "A_ACC_CODE")
         Call .SetValue(GDCOL.C_ACC_NAME, "A_ACC_NAME")
         Call .SetValue(GDCOL.C_EXP_GROUP_NAME, "A_EXP_GROUP_NAME")
         
         Call .SetValue(GDCOL.C_FUND_CODE, "A_FUND_CODE")
         Call .SetValue(GDCOL.C_MONEY_CODE, "A_MONEY_CODE")
         Call .SetValue(GDCOL.C_PLAN_CODE, "A_PLAN_CODE")
         Call .SetValue(GDCOL.C_PROJECT_CODE, "A_PROJECT_CODE")
         
         Call .SetValue(GDCOL.C_RESERVE_AMT, "A_RESERVE_AMT")
   
         For i = 1 To lngRowCount
         
            strData(GDCOL.C_PLAN_CODE) = .GetValue(GDCOL.C_PLAN_CODE)
            strData(GDCOL.C_PROJECT_CODE) = .GetValue(GDCOL.C_PROJECT_CODE)
            strData(GDCOL.C_FUND_CODE) = .GetValue(GDCOL.C_FUND_CODE)
            strData(GDCOL.C_MONEY_CODE) = .GetValue(GDCOL.C_MONEY_CODE)
            
            strData(GDCOL.C_EXP_GROUP_NAME) = .GetValue(GDCOL.C_EXP_GROUP_NAME)
            strData(GDCOL.C_ACC_CODE) = .GetValue(GDCOL.C_ACC_CODE)
            strData(GDCOL.C_ACC_NAME) = .GetValue(GDCOL.C_ACC_NAME)
            
            strData(GDCOL.C_RESERVE_AMT) = .GetValue(GDCOL.C_RESERVE_AMT)
               
            If Not strMainActivity = "" Then
               strMainActivity = strMainActivity + vbCrLf
            End If
            strMainActivity = strMainActivity _
                              + strData(GDCOL.C_EXP_GROUP_NAME) + " " _
                              + "รายการค่า " + strData(GDCOL.C_ACC_NAME) + " " _
                              + "รหัสบัญชี " + strData(GDCOL.C_ACC_CODE)
               
            dblTotalReserveAmt = dblTotalReserveAmt + IIf(strData(GDCOL.C_RESERVE_AMT) = "", 0, CDbl(strData(GDCOL.C_RESERVE_AMT)))
         Next i
         
      End With
      
      mAccountTable = strData(GDCOL.C_PLAN_CODE) + "|" _
                   + strData(GDCOL.C_PROJECT_CODE) + "|" _
                   + strData(GDCOL.C_FUND_CODE) + "|" _
                   + strData(GDCOL.C_MONEY_CODE) + "|" _
                   + strMainActivity + "|" _
                   + Format_Number(CStr(dblTotalReserveAmt))
      
   End If
   
   'ราคารวมของรถแต่ละคัน
   Set mDohArray = New CgrdArray
   
   sData = gSASc.SASDGetValue(rcode, "DOH_REC_CNT")
   RowCount = val(sData)
   mDohArray.init (DOH_COL.C_DOH_CNT)
   mDohArray.Clear
   ReDim pData(0 To DOH_COL.C_DOH_CNT - 1) As String
   For i = 0 To RowCount - 1
      pData(DOH_COL.C_DOH_NO) = Format_Machine(SASDGetValue_Array(gSASc, rcode, "DOH_NO", i))
      pData(DOH_COL.C_PRICE_PER_DOH) = Format_Number(SASDGetValue_Array(gSASc, rcode, "PRICE_PER_DOH", i), 2, , True)
         
      mDohArray.Add pData
         
   Next i
   
   
   GetData = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   Err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Function

Private Function Operate(Errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim strType As String
Dim strDateconsign As String
Dim strMonthconsign As String
Dim position1 As String
Dim position2 As String
Dim position3 As String

   Operate = False
     With mVSP
     mLastPage = False
      If Not GetData(Errcode) Then GoTo BEFORE_EXIT
       .AutoRTF = False
      .newlineSymbol = VSP_NEW_LINE
      .TableSep = VSP_TABLE_SEP
      .MarginTop = G_MARGINTOP
      .MarginBottom = 360 'G_MARGINBOTTOM
      .MarginLeft = 500 'G_MARGINLEFT
      .MarginRight = 500 'G_MARGINRIGHT
      .Orientation = C_ORIENTATION
      m_PWidth = mVSP.PageWidth
      m_LWidth = m_PWidth - mVSP.MarginLeft - mVSP.MarginRight
      current_page = 1
      Last_Record = False
      mTB_null = 15
'/////////////////////////////////StartDoc//////////////////////////////////////
      
      .StartDoc (True)
      
      strFormat = DETAIL_FORMAT
            
      For i = 1 To mCgrdArray.ItemCount
         'Call Print_Sub_Detail(i)
         Call PrintDetail(i)
      Next i
     
      .TableBorder = tbBoxRows
      strFormat = "<20|<80" & VSP_NEW_LINE
      strprint = "|รวมทั้งสิ้น  " & Format(mCgrdArray.ItemCount, "#,##0") & "  รายการ  จำนวน    " & Format(TOT_QUANTITY, "#,##0") & "  หน่วย                เป็นเงิน  " & Format(TOT_AMOUNT, "#,##0.00") & "  บาท " & "" & VSP_NEW_LINE
      Call .AddTable(strFormat, "", strprint, pCol, , , , , False, True)
      Call DrawLineHorizonSpecial(mVSP, pCol, strFormat, 2, 2)
      .TableBorder = tbAll

      Last_Record = True
      If (.PageHeight - .currentY) - .MarginBottom > 1300 Then
         Call Print_last_page
      Else
         .NewPage
         Call Print_last_page
      End If
      
      .EndDoc
   '///////////////////////////////  EndDoc  ///////////////////////////////////
   End With

   Operate = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Operate")
   Err.Raise gErrhandler.LastErrNo, "Operate", gErrhandler.LastErrMsg
End Function

Private Function strDup(pAmount As Long, dup As String) As String
   Dim i As Long
   Dim s As String
   For i = 1 To pAmount
      s = s & dup
   Next i
   strDup = s
End Function

Private Function CalEndPage() As Double
On Error GoTo ErrHandle
Dim startY As Double, ColHei As Double
Dim strFormat As String, strprint As String
Dim intTmpFSize As Integer

Dim dblTempTopY As Double, dblTempButtomY As Double, dblDetailHei As Double
Dim dblAccTblHei As Double

   With mVSP
'      startY = .currentY
'      mYY = .currentY
'      strformat = "^5|^90|^5" & VSP_NEW_LINE
'      strprint = "|รหัสบัญชี|"
      ColHei = 0
      
      strFormat = "^5|^90|^5" & VSP_NEW_LINE
      strprint = "|รหัสบัญชี|" & VSP_NEW_LINE
      Call CalTable(mVSP, pCol, strFormat, strprint, ColHei)
      
      strFormat = ACCOUNT_TABLE_HEADER
      
      strprint = "แผนงาน" & "|" & "งาน/โครงการ" & "|" & "ศูนย์ต้นทุน|" & "แหล่งของเงิน" & "|" & "กิจกรรมหลัก" & "|" & "งบประมาณ" & VSP_NEW_LINE
      Call CalTable(mVSP, pCol, strFormat, strprint, ColHei)
   
'      strprint = "|||||" & VSP_NEW_LINE
'      Call CalTable(mVSP, pCol, strformat, strprint, ColHei)

'''ช่องว่าง ๆ
      strprint = "|||||" & VSP_NEW_LINE
      dblTempTopY = ColHei
      
      If Not mAccountTable = "" Then
         strFormat = ACCOUNT_TABLE_DETAIL
         strprint = mAccountTable
         Call CalTable(mVSP, pCol, strFormat, strprint, dblAccTblHei)
      End If
      
      strprint = "|||||" & VSP_NEW_LINE
      Call CalTable(mVSP, pCol, strFormat, strprint, ColHei)
      Call CalTable(mVSP, pCol, strFormat, strprint, ColHei)
      Call CalTable(mVSP, pCol, strFormat, strprint, ColHei)
      Call CalTable(mVSP, pCol, strFormat, strprint, ColHei)
      Call CalTable(mVSP, pCol, strFormat, strprint, ColHei)
      
      dblTempButtomY = ColHei
      dblDetailHei = dblTempButtomY - dblTempTopY

      'ถ้าข้อมูลรายการรหัสบัญชีมีมากกว่า 5 บรรทัด + ส่วนที่เกินไปใน ผลรวมความสูงที่คำนวณได้
      If dblAccTblHei > dblDetailHei Then
         ColHei = ColHei + (dblAccTblHei - dblDetailHei)
      End If
      
      strFormat = "<15|^2|<23|^2|<13|5|<40" & VSP_NEW_LINE
      strprint = "|" & "" & "|มีเงินงบประมาณ|" & "" & "|รอเงินงบประมาณ||           ตรวจสอบแล้ว เห็นควรดำเนินการต่อไป" & VSP_NEW_LINE
      Call CalTable(mVSP, pCol, strFormat, strprint, ColHei)
      
      strFormat = ">10|^25|<15|>15|^25|<10" & VSP_NEW_LINE
      strprint = "(ลงนาม|||(ลงนาม)||" & VSP_NEW_LINE
      Call CalTable(mVSP, pCol, strFormat, strprint, ColHei)

      strprint = "(|" & mCONTROL_BUDGET_NAME & "|)|(|" & mAUDIT_NAME & "|)" & VSP_NEW_LINE
      Call CalTable(mVSP, pCol, strFormat, strprint, ColHei)
      
      strprint = "ตำแหน่ง|" & mCONTROL_BUDGET_POS & "||ตำแหน่ง|" & mAUDIT_POS & "|" & VSP_NEW_LINE
      Call CalTable(mVSP, pCol, strFormat, strprint, ColHei)
      
      strprint = "|ผู้ควบคุมงบประมาณ||วันที่|" & ThaiShortDate(DateDMY2YMD(mAUDIT_DATE)) & "|" & VSP_NEW_LINE
      Call CalTable(mVSP, pCol, strFormat, strprint, ColHei)

      strprint = "วันที่|" & ThaiShortDate(DateDMY2YMD(mCONTROL_BUDGET_DATE)) & "||||" & VSP_NEW_LINE
      Call CalTable(mVSP, pCol, strFormat, strprint, ColHei)
      
      strFormat = ">30|^40|<30" & VSP_NEW_LINE
      intTmpFSize = .FontSize
      .FontSize = .FontSize / 3
      Call CalTable(mVSP, pCol, strFormat, "||" & VSP_NEW_LINE, ColHei)
      Call CalTable(mVSP, pCol, strFormat, "||" & VSP_NEW_LINE, ColHei)
      .FontSize = intTmpFSize
      strprint = "|อนุมัติให้ดำเนินการได้|" & VSP_NEW_LINE
      Call CalTable(mVSP, pCol, strFormat, strprint, ColHei)
      
      .FontSize = .FontSize / 2
      Call CalTable(mVSP, pCol, strFormat, "||" & VSP_NEW_LINE, ColHei)
      .FontSize = intTmpFSize
      
      strprint = "(ลงนาม)||" & VSP_NEW_LINE
      Call CalTable(mVSP, pCol, strFormat, strprint, ColHei)
      
      strprint = "(|" & mAPPROVE_NAME & "|)" & VSP_NEW_LINE
      Call CalTable(mVSP, pCol, strFormat, strprint, ColHei)
      
      strprint = "ตำแหน่ง|" & mAPPROVE_POS & "|" & VSP_NEW_LINE
      Call CalTable(mVSP, pCol, strFormat, strprint, ColHei)
      
      strFormat = ">30|^40|<30" & VSP_NEW_LINE
      strprint = "วันที่|" & ThaiShortDate(DateDMY2YMD(mAPPROVE_DATE)) & "|" & VSP_NEW_LINE
      Call CalTable(mVSP, pCol, strFormat, strprint, ColHei)
      
      Call CalTable(mVSP, pCol, strFormat, strprint, ColHei)
''      Call CalTable(mVSP, pCol, strformat, strprint, ColHei)
''      Call CalTable(mVSP, pCol, strformat, strprint, ColHei)
''      Call CalTable(mVSP, pCol, strformat, strprint, ColHei)
      
   End With

CalEndPage = ColHei

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CalEndPage")
   Err.Raise gErrhandler.LastErrNo, "CalEndPage", gErrhandler.LastErrMsg
End Function

Private Sub Print_last_page()
On Error GoTo ErrHandle
Dim strFormat1 As String
Dim strFormat2 As String
Dim strPrint1 As String
Dim strPrint2 As String
Dim strPrint3 As String
Dim strPrint4 As String
Dim strPrint5 As String
Dim strPrint6 As String
Dim strPrint7 As String
Dim intTmpFSize As Integer
Dim blogHeight As Double
Dim ColHei As Double
Dim y1 As Double

Dim i As Integer
Dim lngMaxUBound As Long
Dim strSelectedSymbol As String

 With mVSP
      .TableBorder = tbNone
      .FontSize = 12
      
      ColHei = 0
      blogHeight = 0
      
      strFormat = ">15|^30|<25|^20|^10" & VSP_NEW_LINE
      strPrint1 = "||||" & VSP_NEW_LINE
      strPrint2 = "(ลงนาม)|||" & ThaiShortDate(DateDMY2YMD(mPROPOSE_DATE)) & "|" & VSP_NEW_LINE
      strPrint3 = "(|" & mPROPOSE_NAME & "|)|วันที่|" & VSP_NEW_LINE
      strPrint4 = "ตำแหน่ง|" & mPROPOSE_POS & "|||" & VSP_NEW_LINE
      
      Call CalTable(mVSP, pCol, strFormat, strPrint1, ColHei)
      Call CalTable(mVSP, pCol, strFormat, strPrint2, ColHei)
      Call CalTable(mVSP, pCol, strFormat, strPrint3, ColHei)
      Call CalTable(mVSP, pCol, strFormat, strPrint4, ColHei)
      
      Call ChkNewPage(ColHei)
      Call .AddTable(strFormat, "", strPrint1, pCol, , , , , , True)
      Call .AddTable(strFormat, "", strPrint2, pCol, , , , , , True)
      Call DrawDotLine(mVSP, strFormat, 2, 2)
      Call DrawDotLine(mVSP, strFormat, 4, 4)
      
      Call .AddTable(strFormat, "", strPrint3, pCol, , , , , , True)
      Call DrawDotLine(mVSP, strFormat, 2, 2)
      
      Call .AddTable(strFormat, "", strPrint4, pCol, , , , , , True)
      Call DrawDotLine(mVSP, strFormat, 2, 2)
      
'ส่วนนี้จะคำนวณตารางสุดท้าย ว่าสามารถพิมพ์พอในหน้าเดียวกันหรือไม่
      ColHei = 0
      ColHei = CalEndPage()
      Call ChkNewPage(ColHei)
      
      mLastPage = True
'''หัว1
      If (.currentY = G_MARGINTOP) Then
         .currentY = C_MARGIN_END_PAGE_BOX
      End If
      
      startY = .currentY

      Call DrawLineHorizonSpecial(mVSP, pCol, strFormat, 1, UBound(Split(strFormat, "|")) + 1)
      strFormat = "^5|^90|^5" & VSP_NEW_LINE
      strprint = "|รหัสบัญชี|" & VSP_NEW_LINE
      
      Call .AddTable(strFormat, "", strprint, pCol, , , , , , True)
      Call DrawLineHorizonSpecial(mVSP, pCol, strFormat, 1, 3)
      '#############################################################################
      
      .TableBorder = tbNone
      Call DrawLineHorizonSpecial(mVSP, pCol, strFormat, 1, 1)
      strFormat = ACCOUNT_TABLE_HEADER
      '
      strprint = "แผนงาน" & "|" & "งาน/โครงการ" & "|" & "ศูนย์ต้นทุน" & _
                  "|" & "แหล่งของเงิน" & "|" & "กิจกรรมหลัก" & "|" & "งบประมาณ" & VSP_NEW_LINE
      
'''หัว2
      Call .AddTable(strFormat, "", strprint, pCol, , , , , , True)
      Call DrawLineHorizonSpecial(mVSP, pCol, strFormat, 1, 6)
      
'''ช่องว่าง 1
'      strprint = "|||||" & VSP_NEW_LINE
'      Call .AddTable(strformat, "", strprint, pCol, , , , , , True)

'''ช่องว่าง ๆ + dynamic table
      If mAccountTable = "" Then
         strprint = "|||||" & VSP_NEW_LINE
         Call .AddTable(strFormat, "", strprint, pCol, , , , , , True)
         Call .AddTable(strFormat, "", strprint, pCol, , , , , , True)
         Call .AddTable(strFormat, "", strprint, pCol, , , , , , True)
         Call .AddTable(strFormat, "", strprint, pCol, , , , , , True)
         Call .AddTable(strFormat, "", strprint, pCol, , , , , , True)
      Else
         strFormat = ACCOUNT_TABLE_DETAIL
         strprint = mAccountTable
         Call .AddTable_MAdj(strFormat, strprint, pCol, "|0.90|||0.95|")
         
         Dim retData() As String
         lngMaxUBound = 0
         For i = 0 To UBound(Split(strFormat, "|"))
            Call CalText_MAdj(mVSP, strFormat, strprint, (i + 1), "|0.90|||0.95|", retData, True)
            If UBound(retData) > lngMaxUBound Then
               lngMaxUBound = UBound(retData)
            End If
         Next i
         
         If ((lngMaxUBound + 1) < 5) Then
            For i = 1 To (5 - (lngMaxUBound + 1))
               strprint = "|||||" & vbNewLine
               Call .AddTable(strFormat, "", strprint, pCol)
            Next i
         End If
      End If
      
      Call DrawLineHorizonSpecial(mVSP, pCol, strFormat, 1, 6)

      If mImplementFlag = "Y" And mReserveStatus = REQ_STATUS_CLOSE Then
         strSelectedSymbol = CheckBoxYesNO("Y")
      Else
         strSelectedSymbol = CheckBoxYesNO("N")
      End If

      strFormat = "<15|^2|<23|^2|<13|5|<40" & VSP_NEW_LINE
      strPrint1 = "|" & strSelectedSymbol & "|มีเงินงบประมาณ|" & CheckBoxYesNO("N") & "|รอเงินงบประมาณ||           ตรวจสอบแล้ว เห็นควรดำเนินการต่อไป" & VSP_NEW_LINE
      
      strFormat = ">10|^25|<15|>15|^25|<10" & VSP_NEW_LINE
      strPrint2 = "(ลงนาม|||(ลงนาม)||" & VSP_NEW_LINE
      strPrint3 = "(|" & mCONTROL_BUDGET_NAME & "|)|(|" & mAUDIT_NAME & "|)" & VSP_NEW_LINE
      strPrint4 = "ตำแหน่ง|" & mCONTROL_BUDGET_POS & "||ตำแหน่ง|" & mAUDIT_POS & "|" & VSP_NEW_LINE
      strPrint5 = "|ผู้ควบคุมงบประมาณ||วันที่|" & ThaiShortDate(DateDMY2YMD(mAUDIT_DATE)) & "|" & VSP_NEW_LINE
      strPrint6 = "วันที่|" & ThaiShortDate(DateDMY2YMD(mCONTROL_BUDGET_DATE)) & "||||" & VSP_NEW_LINE

      .StartTable
      Call .AddTable("<15|^2|<23|^2|<13|5|<40" & VSP_NEW_LINE, "", strPrint1, pCol, , , , , , True)
      Call .TableCell("Wingdings", tcFontName, 1, 2)
      Call .TableCell("Wingdings", tcFontName, 1, 4)
      .EndTable

'---------------------------------------------------------------------------

      strFormat = ">10|^25|<15|>15|^25|<10" & VSP_NEW_LINE
      Call .AddTable(strFormat, "", strPrint2, pCol, , , , , , True)
      Call DrawDotLine(mVSP, strFormat, 2, 2)
      Call DrawDotLine(mVSP, strFormat, 5, 5)
      
      
      Call .AddTable(strFormat, "", strPrint3, pCol, , , , , , True)
      Call DrawDotLine(mVSP, strFormat, 2, 2)
      Call DrawDotLine(mVSP, strFormat, 5, 5)

      Call .AddTable(strFormat, "", strPrint4, pCol, , , , , , True)
      Call DrawDotLine(mVSP, strFormat, 2, 2)
      Call DrawDotLine(mVSP, strFormat, 5, 5)
      
      Call .AddTable(strFormat, "", strPrint5, pCol, , , , , , True)
      Call DrawDotLine(mVSP, strFormat, 5, 5)

      Call .AddTable(strFormat, "", strPrint6, pCol, , , , , , True)
      Call DrawDotLine(mVSP, strFormat, 2, 2)

'      colHei = 0
      
      strFormat = ">30|^40|<30" & VSP_NEW_LINE
      strPrint1 = "|อนุมัติให้ดำเนินการได้|" & VSP_NEW_LINE
      strPrint2 = "(ลงนาม)||" & VSP_NEW_LINE
      strPrint3 = "(|" & mAPPROVE_NAME & "|)" & VSP_NEW_LINE
      strPrint4 = "ตำแหน่ง|" & mAPPROVE_POS & "|" & VSP_NEW_LINE
      strPrint5 = "วันที่|" & ThaiShortDate(DateDMY2YMD(mAPPROVE_DATE)) & "|" & VSP_NEW_LINE
      
      strFormat = ">30|^40|<30" & VSP_NEW_LINE
      intTmpFSize = .FontSize
      .FontSize = .FontSize / 3
      Call .AddTable(strFormat, "", "||" & VSP_NEW_LINE, pCol, , , , , , True)
      .FontSize = intTmpFSize
      Call DrawLineHorizonSpecial(mVSP, pCol, strFormat, 1, 3)
      .FontSize = .FontSize / 3
      Call .AddTable(strFormat, "", "||" & VSP_NEW_LINE, pCol, , , , , , True)
      .FontSize = intTmpFSize
      Call .AddTable(strFormat, "", strPrint1, pCol, , , , , , True)
      
      .FontSize = .FontSize / 2
      Call .AddTable(strFormat, "", "||" & VSP_NEW_LINE, pCol, , , , , , True)
      .FontSize = intTmpFSize

      Call .AddTable(strFormat, "", strPrint2, pCol, , , , , , True)
      Call DrawDotLine(mVSP, strFormat, 2, 2)

      Call .AddTable(strFormat, "", strPrint3, pCol, , , , , , True)
      Call DrawDotLine(mVSP, strFormat, 2, 2)
      
      Call .AddTable(strFormat, "", strPrint4, pCol, , , , , , True)
      Call DrawDotLine(mVSP, strFormat, 2, 2)
      
      Call .AddTable(strFormat, "", strPrint5, pCol, , , , , , True)
      Call DrawDotLine(mVSP, strFormat, 2, 2)

      Call DrawLineHorizonSpecial(mVSP, pCol, strFormat, 1, 3)
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Print_last_page")
   Err.Raise gErrhandler.LastErrNo, "Print_last_page", gErrhandler.LastErrMsg
End Sub
Private Function ChkNewPage(ColHei As Double) As Boolean
On Error GoTo ErrHandle

   With mVSP
      If ColHei + .currentY > .PageHeight - .MarginBottom Then
         .NewPage
      End If
   End With
 
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ChkNewPage")
   Err.Raise gErrhandler.LastErrNo, "ChkNewPage", gErrhandler.LastErrMsg
End Function


Private Sub PrintHeader()
On Error GoTo ErrHandle
Dim strFormat As String
Dim strprint As String
Dim dblLastY As Double
Dim lpos() As Long
Dim tbdTemp As TableBorderSettings
Dim sTableHead As String

   If Not mblnPrintHeader Then Exit Sub

         
      mVSP.FontSize = 12
      mVSP.TableBorder = tbNone
      strFormat = "<7|<93" & VSP_NEW_LINE
      If mVSP.CurrentPage <> 1 Then
         strprint = "เลขที่" & "|" & Space$(3) & F101_NO '"........................................"
      End If
      Call mVSP.AddTable(strFormat, "", strprint, pCol, , , , , , True)
      
      mVSP.TableBorder = tbBottom
      mVSP.DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.MarginLeft + m_LWidth, mVSP.currentY
      dblLastY = mVSP.currentY
      mVSP.TableBorder = tbColumns
      
      m_strFormats(1) = VSP_CalTable(COLUMN_FORMAT, m_LWidth, lpos(), VSP_NEW_LINE)
      sTableHead = "ลำดับ|จำนวน|หน่วย|รายการ|ราคาครั้งหลังสุด|ราคาที่สืบทราบ / ประมาณได้" & VSP_NEW_LINE
      Call mVSP.AddTable(m_strFormats(1), "", sTableHead, pCol(), , , , , False)
      Call DrawLineHorizonSpecial(mVSP, lpos, COLUMN_FORMAT, 5, 6)
      'mVSP.DrawLine mVSP.MarginLeft + (60 / 100 * m_LWidth), mVSP.currentY, mVSP.MarginLeft + (100 / 100 * m_LWidth), mVSP.currentY
      m_strFormats(2) = VSP_CalTable(COLUMN_FORMAT1, m_LWidth, lpos(), VSP_NEW_LINE)
      sTableHead = "ที่|| ||ว.ด.ป.|หน่วยละ|หน่วยละ|รวม" & VSP_NEW_LINE
      Call mVSP.AddTable(m_strFormats(2), "", sTableHead, pCol())
      mVSP.DrawLine mVSP.MarginLeft, dblLastY, mVSP.MarginLeft, mVSP.currentY
      mVSP.DrawLine mVSP.MarginLeft + m_LWidth, dblLastY, mVSP.MarginLeft + m_LWidth, mVSP.currentY
      mVSP.DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.MarginLeft + m_LWidth, mVSP.currentY
   
   mVSP.TableBorder = tbNone
   
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub

Private Sub Draw_line_Col()
On Error GoTo ErrHandle
   
   
   With mVSP  '^5|>6|<~7|<~44|^8|>10|>10|>10" & VSP_NEW_LINE
      If current_page <> mVSP.CurrentPage Then
         mcur_Y_committee = startY
      End If

      Call .DrawLine(.MarginLeft + (5 / 100 * m_LWidth), mcur_Y_committee, .MarginLeft + (5 / 100 * m_LWidth), .currentY)
      Call .DrawLine(.MarginLeft + (11 / 100 * m_LWidth), mcur_Y_committee, .MarginLeft + (11 / 100 * m_LWidth), .currentY)
      Call .DrawLine(.MarginLeft + (18 / 100 * m_LWidth), mcur_Y_committee, .MarginLeft + (18 / 100 * m_LWidth), .currentY)
      Call .DrawLine(.MarginLeft + (62 / 100 * m_LWidth), mcur_Y_committee, .MarginLeft + (62 / 100 * m_LWidth), .currentY)
      Call .DrawLine(.MarginLeft + (70 / 100 * m_LWidth), mcur_Y_committee, .MarginLeft + (70 / 100 * m_LWidth), .currentY)
      Call .DrawLine(.MarginLeft + (80 / 100 * m_LWidth), mcur_Y_committee, .MarginLeft + (80 / 100 * m_LWidth), .currentY)
      Call .DrawLine(.MarginLeft + (90 / 100 * m_LWidth), mcur_Y_committee, .MarginLeft + (90 / 100 * m_LWidth), .currentY)
      Call .DrawLine(.MarginLeft + (100 / 100 * m_LWidth), mcur_Y_committee, .MarginLeft + (100 / 100 * m_LWidth), .currentY)
   End With

   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Draw_line_Col")
   Err.Raise gErrhandler.LastErrNo, "Draw_line_Col", gErrhandler.LastErrMsg
End Sub

Private Sub Print_Sub_Detail(Index As Long)
On Error GoTo ErrHandle
Dim mYear As String
Dim mLastdate As String
Dim mformat As String
Dim min_row As Long
Dim max_row As Long
Dim i As Long
Dim page_change_drawline As Boolean
Dim strPRICE As String
Dim strPRICE_NOVAT As String
Dim strVAT_AMOUNT As String

Dim tmpIndex As Integer
Dim ModIndex As Integer

         mVSP.TableBorder = tbAll
         If gCurrReq_Type <> gFlagForRepair.Private Then
         
            For Index = 1 To mCgrdArray.ItemCount
               If mCgrdArray(Index, CONST_LAST_PRICE_DATE) <> "" Then
                  mLastdate = Left$(mCgrdArray(Index, CONST_LAST_PRICE_DATE), 6)
                  mYear = Right$(mCgrdArray(Index, CONST_LAST_PRICE_DATE), 2)
                  mLastdate = mLastdate & mYear
               Else
                  mLastdate = ""
               End If
            
               strprint = mCgrdArray(Index, CONST_NO) & "|"
               strprint = strprint & mCgrdArray(Index, CONST_QUANTITY) & "|"
               strprint = strprint & mCgrdArray(Index, CONST_UNIT_NAME) & "|"
               strprint = strprint & Trim$(mCgrdArray(Index, CONST_PART_CODE)) & "  " & mCgrdArray(Index, CONST_PART_NAME) & "|"
                '/* kam add  22/6/2547
               If mLastdate = "" And val(mCgrdArray(Index, CONST_LAST_PRICE)) = 0 Then
                  strprint = strprint & "|"
                  strprint = strprint & "|"
               Else
                  strprint = strprint & mLastdate & "|"
                  strprint = strprint & Format(mCgrdArray(Index, CONST_LAST_PRICE), "#,##0.00") & "|"
               End If
               '*/
               strprint = strprint & Format(mCgrdArray(Index, CONST_QUOTATION_PRICE), "#,##0.00") & "|"
               strprint = strprint & Format(mCgrdArray(Index, CONST_QUOTATION_MNY), "#,##0.00") & "" & VSP_NEW_LINE
               Call mVSP.AddTable_MAdj(strFormat, strprint, pCol(), "0|0|0|0.95|0|0|0|0")
            Next Index
         Else
            For Index = 1 To mCgrdArray.ItemCount
               strprint = mCgrdArray(Index, SERVICE_NO) & "|" & _
                        mCgrdArray(Index, SERVICE_QUANTITY) & "|" & _
                        mCgrdArray(Index, SERVICE_UNIT) & "|" & _
                        mCgrdArray(Index, SERVICE_DESCRIPTION) & "|||" & _
                        Format(mCgrdArray(Index, SERVICE_PRICE), "#,##0.00") & "|" & _
                        Format(mCgrdArray(Index, SERVICE_PRICE_MNY), "#,##0.00") & "" & VSP_NEW_LINE
               Call mVSP.AddTable_MAdj(strFormat, strprint, pCol(), "0|0|0|0.95|0|0|0|0")
            Next Index
         End If
         min_row = 15 '14 '9
         max_row = 31

         If Index < min_row Then
            Call mVSP.AddTable(strFormat, "", "|||||||", pCol())
         ElseIf Index < max_row Then
                For i = Index To max_row
                   Call mVSP.AddTable(strFormat, "", "|||||||", pCol())
                Next i
         Else
            Call mVSP.AddTable(strFormat, "", "|||||||", pCol())
         End If
         
         tmpIndex = Index
         
         '26/04/2548
         mformat = strFormat
         If mVAT_TYPE = "V" Then
             strPRICE = Format_Number(mTot_Amount, 2, True)
             strPRICE_NOVAT = Format_Number(mTOT_AMOUNT_NOVAT, 2, True)
             strVAT_AMOUNT = Format_Number(mVAT_AMOUNT, 2, True)
             strFormat = TOTAL_FORMAT
             Call mVSP.AddTable(strFormat, "", "|||ราคารวมภาษีมูลค่าเพิ่ม||" & "||" & strPRICE, pCol())
             Call mVSP.AddTable(strFormat, "", "|||ราคาสินค้า||" & "||" & strPRICE_NOVAT, pCol())
             Call mVSP.AddTable(strFormat, "", "|||ภาษีมูลค่าเพิ่ม " & mVAT_RATE & " %||" & "||" & strVAT_AMOUNT, pCol())
             min_row = min_row - 3
                
         ElseIf mVAT_TYPE = "E" Then
             strPRICE = Format_Number(mTot_Amount, 2, True)
             strPRICE_NOVAT = Format_Number(mTOT_AMOUNT_NOVAT, 2, True)
             strVAT_AMOUNT = Format_Number(mVAT_AMOUNT, 2, True)
             strFormat = TOTAL_FORMAT
             Call mVSP.AddTable(strFormat, "", "|||ราคาสินค้า||" & "||" & strPRICE_NOVAT, pCol())
             Call mVSP.AddTable(strFormat, "", "|||ภาษีมูลค่าเพิ่ม " & mVAT_RATE & " %||" & "||" & strVAT_AMOUNT, pCol())
             Call mVSP.AddTable(strFormat, "", "|||รวมเป็นเงิน||" & "||" & strPRICE, pCol())
             min_row = min_row - 3
                
         ElseIf mVAT_TYPE = "N" Then
             strFormat = TOTAL_FORMAT
             strPRICE = Format_Number(mTot_Amount, 2, True)
             Call mVSP.AddTable(strFormat, "", "|||รวมเป็นเงิน||" & "||" & strPRICE, pCol())
             min_row = min_row - 1
         End If
         
         strFormat = mformat
         
         Call Draw_line_Col
         
         mTB_null = mTB_null - 3
         mVSP.TableBorder = tbAll

         '== ส่วนของสรุปค่าอะไหล่รายเครื่องจักร ==
         If mDohArray.ItemCount > 0 Then
            For i = 1 To mDohArray.ItemCount
               strFormat = TOTAL_FORMAT
               strPRICE = mDohArray(i, DOH_COL.C_DOH_NO) & " เป็นเงิน " & mDohArray(i, DOH_COL.C_PRICE_PER_DOH)
               If gCurrReq_Type = gFlagForRepair.Private Then
                  Call mVSP.AddTable(strFormat, "", "|||รวมจ้างซ่อมของเครื่องจักรหมายเลข " & strPRICE & "||||", pCol())
               Else
                  Call mVSP.AddTable(strFormat, "", "|||รวมเบิกของเครื่องจักรหมายเลข " & strPRICE & "||||", pCol())
               End If
               min_row = min_row - 1

              Next i
         End If

         '== ผู้ลงนาม ==
         If COMMITTEE1_G1_NAME <> "" Then
            mformat = strFormat
            mcur_Y_committee = mVSP.currentY
            
            strFormat = "^18|<~44|^8|<20|^10" & VSP_NEW_LINE
            Call mVSP.AddTable(strFormat, "", "|คณะกรรมการประเมินราคากลาง|||", pCol())
            Call mVSP.AddTable(strFormat, "", "|" & COMMITTEE1_G1_NAME & Space$(5) & COMMITTEE1_G1_POS & "||ประธานกรรมการ|", pCol())
            Call mVSP.AddTable(strFormat, "", "|" & COMMITTEE2_G1_NAME & Space$(5) & COMMITTEE2_G1_POS & "||กรรมการ|", pCol())
            Call mVSP.AddTable(strFormat, "", "|" & COMMITTEE3_G1_NAME & Space$(5) & COMMITTEE3_G1_POS & "||กรรมการ|", pCol())
            
            Call Draw_line_Col
            
            strFormat = mformat
            Call Draw_line_Col
            min_row = min_row - 3
            mTB_null = mTB_null - 3
            mVSP.TableBorder = tbAll
         End If
         
         If Len(RECEIVE_CASE1_NAME) <> 0 Or Len(RECEIVE_CASE2_NAME) <> 0 Then
            mformat = strFormat
            strFormat = "^18|<~44|^8|<20|^10" & VSP_NEW_LINE
            Call mVSP.AddTable(strFormat, "", "|เจ้าหน้าที่รับซองฯ|||", pCol())
            If Len(RECEIVE_CASE1_NAME) <> 0 Then
               mcur_Y_committee = mVSP.currentY
               Call mVSP.AddTable(strFormat, "", "|" & RECEIVE_CASE1_NAME & Space$(5) & RECEIVE_CASE1_POS & "|||", pCol())
               Call Draw_line_Col
               min_row = min_row - 1
               mTB_null = mTB_null - 1
            End If
            If Len(RECEIVE_CASE2_NAME) <> 0 Then
               mcur_Y_committee = mVSP.currentY
               Call mVSP.AddTable(strFormat, "", "|" & RECEIVE_CASE2_NAME & Space$(5) & RECEIVE_CASE2_POS & "|||", pCol())
               Call Draw_line_Col
               min_row = min_row - 1
               mTB_null = mTB_null - 1
            End If
            
            strFormat = mformat
            
            mVSP.TableBorder = tbAll
         End If
         
         If COMMITTEE1_G2_NAME <> "" Then
            mformat = strFormat
            mcur_Y_committee = mVSP.currentY
            
            strFormat = "^18|<~44|^8|<20|^10" & VSP_NEW_LINE
            Dim str As String
            With gProcureMethod
            Select Case PROCURE_METHOD
               Case .TenderName, .EbiddingName   'ประกวดราคาอิเล็กทรอนิกส์, ประกาศเชิญชวนทั่วไป (ประกวดราคาอิเล็กทรอนิกส์)
                  str = "คณะกรรมการพิจารณาผลการประกวดราคาอิเล็คทรอนิกส์"
               Case .QuotationName, .AnnQuotationName   'สอบราคา, ประกาศเชิญชวนทั่วไป (สอบราคา)
                  str = "คณะกรรมการพิจารณาผลการสอบราคา"
               Case .ChooseName ' วิธีคัดเลือก
                  str = "คณะกรรมการซื้อหรือจ้างโดยวิธีคัดเลือก"
               Case .SpecifyName 'วิธีเฉพาะเจาะจง
                  str = "คณะกรรมการซื้อหรือจ้างโดยวิธีเฉพาะเจาะจง"
               Case .DealName, .SpecialName, .EmarketName ' ตกลงราคา, กรณีพิเศษ, ประกาศเชิญชวนทั่วไป (ตลาดอิเล็กทรอนิกส์)
                  str = "คณะกรรมการพิจารณาฯ"
            End Select
            End With
            Call mVSP.AddTable(strFormat, "", "|" & str & "|||", pCol())
            
            Call mVSP.AddTable(strFormat, "", "|" & COMMITTEE1_G2_NAME & Space$(5) & COMMITTEE1_G2_POS & "||ประธานกรรมการ|", pCol())
            Call mVSP.AddTable(strFormat, "", "|" & COMMITTEE2_G2_NAME & Space$(5) & COMMITTEE2_G2_POS & "||กรรมการ|", pCol())
            Call mVSP.AddTable(strFormat, "", "|" & COMMITTEE3_G2_NAME & Space$(5) & COMMITTEE3_G2_POS & "||กรรมการ|", pCol())
            strFormat = mformat
            
            Call Draw_line_Col
            
            min_row = min_row - 3
            mTB_null = mTB_null - 3
            mVSP.TableBorder = tbAll
         End If
         
         'Find Cell Height
         Dim cellHeight As Double
         Dim remarkHeight As Double
         strFormat = REMARK_FORMAT & VSP_NEW_LINE
         Call CalTable(mVSP, pCol, strFormat, "|||" & Space(1), cellHeight)
         cellHeight = mVSP.TextHei + 100
        
        '== หมายเหตุ ==
         If mREMARK1 <> "" Then
            mformat = strFormat
            mcur_Y_committee = mVSP.currentY
            strFormat = REMARK_FORMAT & VSP_NEW_LINE
            remarkHeight = 0
            Call CalTable(mVSP, pCol, strFormat, "|||" & mREMARK1, remarkHeight)
            Do While (remarkHeight > cellHeight)
               mREMARK1 = Mid(mREMARK1, 1, Len(mREMARK1) - 1)
               remarkHeight = 0
               Call CalTable(mVSP, pCol, strFormat, "|||" & mREMARK1, remarkHeight)
            Loop
            Call mVSP.AddTable(strFormat, "", "|||" & mREMARK1, pCol())
            strFormat = mformat
            min_row = min_row - 1
            mTB_null = mTB_null - 1
         End If
         
         If mREMARK2 <> "" Then
            mformat = strFormat
            mcur_Y_committee = mVSP.currentY
            strFormat = REMARK_FORMAT & VSP_NEW_LINE
            remarkHeight = 0
            Call CalTable(mVSP, pCol, strFormat, "|||" & mREMARK2, remarkHeight)
            Do While (remarkHeight > cellHeight)
               mREMARK2 = Mid(mREMARK2, 1, Len(mREMARK2) - 1)
               remarkHeight = 0
               Call CalTable(mVSP, pCol, strFormat, "|||" & mREMARK2, remarkHeight)
            Loop
            Call mVSP.AddTable(strFormat, "", "|||" & mREMARK2, pCol())
         End If

         If mREMARK3 <> "" Then
            mformat = strFormat
            mcur_Y_committee = mVSP.currentY
            strFormat = REMARK_FORMAT & VSP_NEW_LINE
            remarkHeight = 0
            Call CalTable(mVSP, pCol, strFormat, "|||" & mREMARK3, remarkHeight)
            Do While (remarkHeight > cellHeight)
               mREMARK3 = Mid(mREMARK3, 1, Len(mREMARK3) - 1)
               remarkHeight = 0
               Call CalTable(mVSP, pCol, strFormat, "|||" & mREMARK3, remarkHeight)
            Loop
            Call mVSP.AddTable(strFormat, "", "|||" & mREMARK3, pCol())
         End If

         If mREMARK4 <> "" Then
            mformat = strFormat
            mcur_Y_committee = mVSP.currentY
            strFormat = REMARK_FORMAT & VSP_NEW_LINE
            remarkHeight = 0
            Call CalTable(mVSP, pCol, strFormat, "|||" & mREMARK4, remarkHeight)
            Do While (remarkHeight > cellHeight)
               mREMARK4 = Mid(mREMARK4, 1, Len(mREMARK4) - 1)
               remarkHeight = 0
               Call CalTable(mVSP, pCol, strFormat, "|||" & mREMARK4, remarkHeight)
            Loop
            Call mVSP.AddTable(strFormat, "", "|||" & mREMARK4, pCol())
         End If

         If mREMARK5 <> "" Then
            mformat = strFormat
            mcur_Y_committee = mVSP.currentY
            strFormat = REMARK_FORMAT & VSP_NEW_LINE
            remarkHeight = 0
            Call CalTable(mVSP, pCol, strFormat, "|||" & mREMARK5, remarkHeight)
            Do While (remarkHeight > cellHeight)
               mREMARK5 = Mid(mREMARK5, 1, Len(mREMARK5) - 1)
               remarkHeight = 0
               Call CalTable(mVSP, pCol, strFormat, "|||" & mREMARK5, remarkHeight)
            Loop
            Call mVSP.AddTable(strFormat, "", "|||" & mREMARK5, pCol())
         End If
         
         '=========================== เกณฑ์พิจารณา ==============================
         If MODULE_PRICE <> "" Then
            mcur_Y_committee = mVSP.currentY
            strFormat = DETAIL_FORMAT & VSP_NEW_LINE
            mformat = strFormat
            Call mVSP.AddTable(strFormat, "", "|||" & "เกณฑ์การพิจารณา ใช้" & MODULE_PRICE & "||||" & VSP_NEW_LINE, pCol())
            strFormat = mformat
            min_row = min_row - 1
            mTB_null = mTB_null - 1
            mVSP.TableBorder = tbAll
         End If
         '===================================================================
                  
         '22/04/2548
Dim ColHei As Double
Dim Cal1Row As Double
Dim CalCommitee As Double
Dim TempStrFormat As String
Dim PrintedRowCount As Long
Dim strPrint1 As String, strPrint2 As String, strPrint3 As String, strPrint4 As String
Dim strPrint0 As String

      With mVSP
      
         Call CalTable(mVSP, pCol, "<100|" & VSP_NEW_LINE, "|", Cal1Row)
         TempStrFormat = strFormat
         
         strFormat = ">15|^30|<25|^20|^10" & VSP_NEW_LINE
         strPrint0 = "รวมทั้งสิ้น"
         strPrint1 = "||||" & VSP_NEW_LINE
         strPrint2 = "(ลงนาม)|||" & ThaiShortDate(DateDMY2YMD(mPROPOSE_DATE)) & "|"
         strPrint3 = "(|" & mPROPOSE_NAME & "|)|วันที่|" & VSP_NEW_LINE
         strPrint4 = "ตำแหน่ง|" & mPROPOSE_POS & "|||" & VSP_NEW_LINE
         Call CalTable(mVSP, pCol, strFormat, strPrint0, CalCommitee)
         Call CalTable(mVSP, pCol, strFormat, strPrint1, CalCommitee)
         Call CalTable(mVSP, pCol, strFormat, strPrint1, CalCommitee)
         Call CalTable(mVSP, pCol, strFormat, strPrint2, CalCommitee)
         Call CalTable(mVSP, pCol, strFormat, strPrint3, CalCommitee)
         Call CalTable(mVSP, pCol, strFormat, strPrint4, CalCommitee)
         strFormat = TempStrFormat
         
         ColHei = CalEndPage() + CalCommitee
         If Not (.currentY + ColHei) > (.PageHeight - .MarginBottom) Then
            strprint = "|||||||"
            Do
               Call .AddTable(strFormat, "", strprint, pCol())
               PrintedRowCount = PrintedRowCount + 1
            Loop While Not (.currentY + ColHei) >= (.PageHeight - .MarginBottom)
            
         End If
         
         PrintedRowCount = 0
         
      End With

      strFormat = mformat
      mVSP.TableBorder = tbAll
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Print_Sub_Detail")
   Err.Raise gErrhandler.LastErrNo, "Print_Sub_Detail", gErrhandler.LastErrMsg
End Sub

Private Sub PrintDetail(Index As Long)
On Error GoTo ErrHandle
Dim mYear As String
Dim mLastdate As String
Dim mformat As String
Dim min_row As Long
Dim max_row As Long
Dim i As Long
Dim page_change_drawline As Boolean
Dim strPRICE As String
Dim strPRICE_NOVAT As String
Dim strVAT_AMOUNT As String

Dim tmpIndex As Integer
Dim ModIndex As Integer

Dim TextHeight As Double

         mVSP.TableBorder = tbAll
         If gCurrReq_Type <> gFlagForRepair.Private Then
         
            For Index = 1 To mCgrdArray.ItemCount
               If mCgrdArray(Index, CONST_LAST_PRICE_DATE) <> "" Then
                  mLastdate = Left$(mCgrdArray(Index, CONST_LAST_PRICE_DATE), 6)
                  mYear = Right$(mCgrdArray(Index, CONST_LAST_PRICE_DATE), 2)
                  mLastdate = mLastdate & mYear
               Else
                  mLastdate = ""
               End If
            
               strprint = mCgrdArray(Index, CONST_NO) & "|"
               strprint = strprint & mCgrdArray(Index, CONST_QUANTITY) & "|"
               strprint = strprint & mCgrdArray(Index, CONST_UNIT_NAME) & "|"
               strprint = strprint & Trim$(mCgrdArray(Index, CONST_PART_CODE)) & "  " & mCgrdArray(Index, CONST_PART_NAME) & "|"
                '/* kam add  22/6/2547
               If mLastdate = "" And val(mCgrdArray(Index, CONST_LAST_PRICE)) = 0 Then
                  strprint = strprint & "|"
                  strprint = strprint & "|"
               Else
                  strprint = strprint & mLastdate & "|"
                  strprint = strprint & Format(mCgrdArray(Index, CONST_LAST_PRICE), "#,##0.00") & "|"
               End If
               '*/
               strprint = strprint & Format(mCgrdArray(Index, CONST_QUOTATION_PRICE), "#,##0.00") & "|"
               strprint = strprint & Format(mCgrdArray(Index, CONST_QUOTATION_MNY), "#,##0.00") & "" & VSP_NEW_LINE
               Call mVSP.AddTable_MAdj(strFormat, strprint, pCol(), "0|0|0|0.95|0|0|0|0")
            Next Index
         Else
            Dim summaryHeight As Double
            For Index = 1 To mCgrdArray.ItemCount
               strprint = mCgrdArray(Index, SERVICE_NO) & "|" & _
                        mCgrdArray(Index, SERVICE_QUANTITY) & "|" & _
                        mCgrdArray(Index, SERVICE_UNIT) & "|" & _
                        mCgrdArray(Index, SERVICE_DESCRIPTION) & "|||" & _
                        Format(mCgrdArray(Index, SERVICE_PRICE), "#,##0.00") & "|" & _
                        Format(mCgrdArray(Index, SERVICE_PRICE_MNY), "#,##0.00") & "" & VSP_NEW_LINE
               summaryHeight = PrintOrCalSummary(False)
               strFormat = DETAIL_FORMAT
               TextHeight = 0
               
               Call CalTable(mVSP, pCol, strFormat, strprint, TextHeight, "0|0|0|0.95|0|0|0|0")
               If (Index = mCgrdArray.ItemCount) Then
                  If (summaryHeight + TextHeight) > (mVSP.PageHeight - mVSP.MarginBottom - mVSP.currentY) Then
                     mVSP.NewPage
                  End If
               End If
               
               Call mVSP.AddTable_MAdj(strFormat, strprint, pCol(), "0|0|0|0.95|0|0|0|0")
            Next Index
         End If
         min_row = 15 '14 '9
         max_row = 31

'         If Index < min_row Then
'            Call mVSP.AddTable(strFormat, "", "|||||||", pCol())
'         ElseIf Index < max_row Then
'                For i = Index To max_row
'                   Call mVSP.AddTable(strFormat, "", "|||||||", pCol())
'                Next i
'         Else
'            Call mVSP.AddTable(strFormat, "", "|||||||", pCol())
'         End If
         
         tmpIndex = Index
         
         Call PrintOrCalSummary(True)
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintDetail")
   Err.Raise gErrhandler.LastErrNo, "PrintDetail", gErrhandler.LastErrMsg
End Sub

Private Sub PrintOrCalTable(calculateTableOnly As Boolean, mVSP As SVSP, COL() As Long, ByVal pFormat As String, ByVal strprint As String, ByRef TextHeight As Double, Optional ByVal pAdjFormat As String = "")
   On Error GoTo ErrHandle
   
   If calculateTableOnly Then
      Call CalTable(mVSP, pCol, pFormat, strprint, TextHeight, pAdjFormat)
   Else
      Call mVSP.AddTable(pFormat, "", strprint, pCol())
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintOrCalTable")
   Err.Raise gErrhandler.LastErrNo, "PrintOrCalTable", gErrhandler.LastErrMsg
End Sub

Private Sub PrintRemark(calculateTableOnly As Boolean, mVSP As SVSP, COL() As Long, ByVal strprint As String, ByRef TextHeight As Double, Optional ByVal pAdjFormat As String = "")
   On Error GoTo ErrHandle
   Dim cellHeight As Double
   Dim remarkHeight As Double
   Dim tmpFormat As String
      
   If strprint <> "" Then
      'Find Cell Height
      Call CalTable(mVSP, pCol, REMARK_FORMAT, "|||" & Space(1), cellHeight)
      cellHeight = mVSP.TextHei + 100
      
      tmpFormat = strFormat
      mcur_Y_committee = mVSP.currentY
      remarkHeight = 0
      Call CalTable(mVSP, pCol, REMARK_FORMAT, "|||" & strprint, remarkHeight)
      Do While (remarkHeight > cellHeight)
         strprint = Mid(strprint, 1, Len(strprint) - 1)
         remarkHeight = 0
         Call CalTable(mVSP, pCol, REMARK_FORMAT, "|||" & strprint, remarkHeight)
      Loop
      Call PrintOrCalTable(calculateTableOnly, mVSP, pCol, REMARK_FORMAT, "|||" & strprint, TextHeight)
      strFormat = tmpFormat
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintRemark")
   Err.Raise gErrhandler.LastErrNo, "PrintRemark", gErrhandler.LastErrMsg
End Sub

Private Function PrintOrCalSummary(PrintFlag As Boolean) As Long
On Error GoTo ErrHandle
'Dim printTable As Boolean
Dim calculateTableOnly As Boolean
Dim tmpFormat As String
Dim strprint As String
Dim i As Long
Dim strPRICE As String
Dim strPRICE_NOVAT As String
Dim strVAT_AMOUNT As String
Dim calTableHeight As Double
         
      calculateTableOnly = Not PrintFlag
      
      'Free Record
      strprint = "|||||||" & VSP_NEW_LINE
      Call PrintOrCalTable(calculateTableOnly, mVSP, pCol, DETAIL_FORMAT, strprint, calTableHeight)
         
      If mVAT_TYPE = "V" Then
         strPRICE = Format_Number(mTot_Amount, 2, True)
         strPRICE_NOVAT = Format_Number(mTOT_AMOUNT_NOVAT, 2, True)
         strVAT_AMOUNT = Format_Number(mVAT_AMOUNT, 2, True)
         Call PrintOrCalTable(calculateTableOnly, mVSP, pCol, TOTAL_FORMAT, "|||ราคารวมภาษีมูลค่าเพิ่ม||" & "||" & strPRICE, calTableHeight)
         Call PrintOrCalTable(calculateTableOnly, mVSP, pCol, TOTAL_FORMAT, "|||ราคาสินค้า||" & "||" & strPRICE_NOVAT, calTableHeight)
         Call PrintOrCalTable(calculateTableOnly, mVSP, pCol, TOTAL_FORMAT, "|||ภาษีมูลค่าเพิ่ม " & mVAT_RATE & " %||" & "||" & strVAT_AMOUNT, calTableHeight)
         
      ElseIf mVAT_TYPE = "E" Then
         strPRICE = Format_Number(mTot_Amount, 2, True)
         strPRICE_NOVAT = Format_Number(mTOT_AMOUNT_NOVAT, 2, True)
         strVAT_AMOUNT = Format_Number(mVAT_AMOUNT, 2, True)
         Call PrintOrCalTable(calculateTableOnly, mVSP, pCol, TOTAL_FORMAT, "|||ราคาสินค้า||" & "||" & strPRICE_NOVAT, calTableHeight)
         Call PrintOrCalTable(calculateTableOnly, mVSP, pCol, TOTAL_FORMAT, "|||ภาษีมูลค่าเพิ่ม " & mVAT_RATE & " %||" & "||" & strVAT_AMOUNT, calTableHeight)
         Call PrintOrCalTable(calculateTableOnly, mVSP, pCol, TOTAL_FORMAT, "|||รวมเป็นเงิน||" & "||" & strPRICE, calTableHeight)
         
      ElseIf mVAT_TYPE = "N" Then
         strPRICE = Format_Number(mTot_Amount, 2, True)
         Call PrintOrCalTable(calculateTableOnly, mVSP, pCol, TOTAL_FORMAT, "|||รวมเป็นเงิน||" & "||" & strPRICE, calTableHeight)
      End If
         
      strFormat = tmpFormat
         
      If PrintFlag Then
         Call Draw_line_Col
         mVSP.TableBorder = tbAll
      End If

      '== ส่วนของสรุปค่าอะไหล่รายเครื่องจักร ==
      If mDohArray.ItemCount > 0 Then
         For i = 1 To mDohArray.ItemCount
            strPRICE = mDohArray(i, DOH_COL.C_DOH_NO) & " เป็นเงิน " & mDohArray(i, DOH_COL.C_PRICE_PER_DOH)
            If gCurrReq_Type = gFlagForRepair.Private Then
               Call PrintOrCalTable(calculateTableOnly, mVSP, pCol, TOTAL_FORMAT, "|||รวมจ้างซ่อมของเครื่องจักรหมายเลข " & strPRICE & "||||", calTableHeight)
            Else
               Call PrintOrCalTable(calculateTableOnly, mVSP, pCol, TOTAL_FORMAT, "|||รวมเบิกของเครื่องจักรหมายเลข " & strPRICE & "||||", calTableHeight)
            End If
         Next i
      End If

      '== ผู้ลงนาม ==
      If COMMITTEE1_G1_NAME <> "" Then
         tmpFormat = strFormat
         mcur_Y_committee = mVSP.currentY
         'strFormat = "^18|<~44|^8|<20|^10" & VSP_NEW_LINE
         Call PrintOrCalTable(calculateTableOnly, mVSP, pCol, COMMITTEE_FORMAT, "|||คณะกรรมการประเมินราคากลาง|||", calTableHeight)
         Call PrintOrCalTable(calculateTableOnly, mVSP, pCol, COMMITTEE_FORMAT, "|||" & COMMITTEE1_G1_NAME & Space$(5) & COMMITTEE1_G1_POS & "||ประธานกรรมการ|", calTableHeight)
         Call PrintOrCalTable(calculateTableOnly, mVSP, pCol, COMMITTEE_FORMAT, "|||" & COMMITTEE2_G1_NAME & Space$(5) & COMMITTEE2_G1_POS & "||กรรมการ|", calTableHeight)
         Call PrintOrCalTable(calculateTableOnly, mVSP, pCol, COMMITTEE_FORMAT, "|||" & COMMITTEE3_G1_NAME & Space$(5) & COMMITTEE3_G1_POS & "||กรรมการ|", calTableHeight)
         
         If PrintFlag Then
            Call Draw_line_Col
            strFormat = tmpFormat
            Call Draw_line_Col
            mVSP.TableBorder = tbAll
         End If
      End If
         
      '== เจ้าหน้าที่รับซองฯ ==
      If Len(RECEIVE_CASE1_NAME) <> 0 Or Len(RECEIVE_CASE2_NAME) <> 0 Then
         tmpFormat = strFormat
         'strFormat = "^18|<~44|^8|<20|^10" & VSP_NEW_LINE
         Call PrintOrCalTable(calculateTableOnly, mVSP, pCol, COMMITTEE_FORMAT, "|||เจ้าหน้าที่รับซองฯ|||", calTableHeight)
         If Len(RECEIVE_CASE1_NAME) <> 0 Then
            mcur_Y_committee = mVSP.currentY
            Call PrintOrCalTable(calculateTableOnly, mVSP, pCol, COMMITTEE_FORMAT, "|||" & RECEIVE_CASE1_NAME & Space$(5) & RECEIVE_CASE1_POS & "|||", calTableHeight)
            If PrintFlag Then Call Draw_line_Col
         End If
         If Len(RECEIVE_CASE2_NAME) <> 0 Then
            mcur_Y_committee = mVSP.currentY
            Call PrintOrCalTable(calculateTableOnly, mVSP, pCol, COMMITTEE_FORMAT, "|||" & RECEIVE_CASE2_NAME & Space$(5) & RECEIVE_CASE2_POS & "|||", calTableHeight)
            If PrintFlag Then Call Draw_line_Col
         End If
         strFormat = tmpFormat
         If PrintFlag Then mVSP.TableBorder = tbAll
      End If
         
      If COMMITTEE1_G2_NAME <> "" Then
         tmpFormat = strFormat
         mcur_Y_committee = mVSP.currentY
         'strFormat = "^18|<~44|^8|<20|^10" & VSP_NEW_LINE
         With gProcureMethod
         Select Case PROCURE_METHOD
            Case .TenderName, .EbiddingName   'ประกวดราคาอิเล็กทรอนิกส์, ประกาศเชิญชวนทั่วไป (ประกวดราคาอิเล็กทรอนิกส์)
               strprint = "คณะกรรมการพิจารณาผลการประกวดราคาอิเล็คทรอนิกส์"
            Case .QuotationName, .AnnQuotationName   'สอบราคา, ประกาศเชิญชวนทั่วไป (สอบราคา)
               strprint = "คณะกรรมการพิจารณาผลการสอบราคา"
            Case .ChooseName ' วิธีคัดเลือก
               strprint = "คณะกรรมการซื้อหรือจ้างโดยวิธีคัดเลือก"
            Case .SpecifyName 'วิธีเฉพาะเจาะจง
               strprint = "คณะกรรมการซื้อหรือจ้างโดยวิธีเฉพาะเจาะจง"
            Case .DealName, .SpecialName, .EmarketName ' ตกลงราคา, กรณีพิเศษ, ประกาศเชิญชวนทั่วไป (ตลาดอิเล็กทรอนิกส์)
               strprint = "คณะกรรมการพิจารณาฯ"
         End Select
         End With
         
         Call PrintOrCalTable(calculateTableOnly, mVSP, pCol, COMMITTEE_FORMAT, "|||" & strprint & "|||", calTableHeight)
         Call PrintOrCalTable(calculateTableOnly, mVSP, pCol, COMMITTEE_FORMAT, "|||" & COMMITTEE1_G2_NAME & Space$(5) & COMMITTEE1_G2_POS & "||ประธานกรรมการ|", calTableHeight)
         Call PrintOrCalTable(calculateTableOnly, mVSP, pCol, COMMITTEE_FORMAT, "|||" & COMMITTEE2_G2_NAME & Space$(5) & COMMITTEE2_G2_POS & "||กรรมการ|", calTableHeight)
         Call PrintOrCalTable(calculateTableOnly, mVSP, pCol, COMMITTEE_FORMAT, "|||" & COMMITTEE3_G2_NAME & Space$(5) & COMMITTEE3_G2_POS & "||กรรมการ|", calTableHeight)
         strFormat = tmpFormat
         If PrintFlag Then
            Call Draw_line_Col
            mVSP.TableBorder = tbAll
         End If
         
      End If
         
      '== หมายเหตุ ==
      Call PrintRemark(calculateTableOnly, mVSP, pCol, mREMARK1, calTableHeight)
      Call PrintRemark(calculateTableOnly, mVSP, pCol, mREMARK2, calTableHeight)
      Call PrintRemark(calculateTableOnly, mVSP, pCol, mREMARK3, calTableHeight)
      Call PrintRemark(calculateTableOnly, mVSP, pCol, mREMARK4, calTableHeight)
      Call PrintRemark(calculateTableOnly, mVSP, pCol, mREMARK5, calTableHeight)
         
      '== เกณฑ์พิจารณา ==
      If MODULE_PRICE <> "" Then
         mcur_Y_committee = mVSP.currentY
         tmpFormat = strFormat
         Call PrintOrCalTable(calculateTableOnly, mVSP, pCol, DETAIL_FORMAT, "|||" & "เกณฑ์การพิจารณา ใช้" & MODULE_PRICE & "||||" & VSP_NEW_LINE, calTableHeight)
         strFormat = tmpFormat
         If PrintFlag Then mVSP.TableBorder = tbAll
      End If
      '===================================================================
                  
         '22/04/2548
Dim ColHei As Double
Dim Cal1Row As Double
Dim CalCommitee As Double
Dim TempStrFormat As String
Dim PrintedRowCount As Long
Dim strPrint1 As String, strPrint2 As String, strPrint3 As String, strPrint4 As String
Dim strPrint0 As String

      With mVSP
      
         Call CalTable(mVSP, pCol, "<100|" & VSP_NEW_LINE, "|", Cal1Row)
         TempStrFormat = strFormat
         
         strFormat = ">15|^30|<25|^20|^10" & VSP_NEW_LINE
         strPrint0 = "รวมทั้งสิ้น"
         strPrint1 = "||||" & VSP_NEW_LINE
         strPrint2 = "(ลงนาม)|||" & ThaiShortDate(DateDMY2YMD(mPROPOSE_DATE)) & "|"
         strPrint3 = "(|" & mPROPOSE_NAME & "|)|วันที่|" & VSP_NEW_LINE
         strPrint4 = "ตำแหน่ง|" & mPROPOSE_POS & "|||" & VSP_NEW_LINE
         
         Call CalTable(mVSP, pCol, strFormat, strPrint0, CalCommitee)
         Call CalTable(mVSP, pCol, strFormat, strPrint1, CalCommitee)
         Call CalTable(mVSP, pCol, strFormat, strPrint1, CalCommitee)
         Call CalTable(mVSP, pCol, strFormat, strPrint2, CalCommitee)
         Call CalTable(mVSP, pCol, strFormat, strPrint3, CalCommitee)
         Call CalTable(mVSP, pCol, strFormat, strPrint4, CalCommitee)
         calTableHeight = calTableHeight + CalCommitee
         
         strFormat = TempStrFormat
         
'         ColHei = CalEndPage() + CalCommitee
'         If Not (.currentY + ColHei) > (.PageHeight - .MarginBottom) Then
'            strprint = "|||||||"
'            Do
'               Call .AddTable(strformat, "", strprint, pCol())
'               PrintedRowCount = PrintedRowCount + 1
'            Loop While Not (.currentY + ColHei) >= (.PageHeight - .MarginBottom)
'         End If
'         PrintedRowCount = 0
      
      End With

      strFormat = tmpFormat
      mVSP.TableBorder = tbAll
      
BEFORE_EXIT:
   
   PrintOrCalSummary = calTableHeight
   
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintOrCalSummary")
   Err.Raise gErrhandler.LastErrNo, "PrintOrCalSummary", gErrhandler.LastErrMsg
End Function

Private Function CheckBoxYesNO(pData As String) As String
On Error GoTo ErrHandle
   If pData = "Y" Then
      CheckBoxYesNO = BOXCHECKYES
   Else
      CheckBoxYesNO = BOXCHECKNO
   End If
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckBoxYesNO")
   Err.Raise gErrhandler.LastErrNo, "CheckBoxYesNO", gErrhandler.LastErrMsg
End Function

Private Sub Print_H_Report()
On Error GoTo ErrHandle
Dim position1 As String
Dim position2 As String
Dim position3 As String
Dim lenReason As Long

   With mVSP
      strFormat = "<35|^30|<15|>20" & VSP_NEW_LINE
      strprint = "|" & TITLE_NAME & "||" & "พ.1-01" & "" & VSP_NEW_LINE
      .StartTable
      Call .AddTable(strFormat, "", strprint, pCol, , , , , , True)
      Call .TableCell(True, tcFontBold, 1, 2)
      Call .TableCell("16", tcFontSize, 1, 2)
      .EndTable
      
      strprint = "|" & TITLE_NAME2 & "||" & TITLE_NAME & "" & VSP_NEW_LINE
      .StartTable
      Call .AddTable(strFormat, "", strprint, pCol, , , , , , True)
      Call .TableCell(True, tcFontBold, 1, 2)
      Call .TableCell("16", tcFontSize, 1, 2)
      .EndTable
'/*line ขีดฆ่าตัวหนังสือ   ซื้อ / จ้าง
      If gCurrReq_Type <> gFlagForRepair.Private Then
         .DrawLine .MarginLeft + 6140, .currentY - 220, .MarginLeft + 6575, .currentY - 220
      Else
         .DrawLine .MarginLeft + 5650, .currentY - 220, .MarginLeft + 6050, .currentY - 220
      End If
'*/
      strprint = "|||" & "เริ่มใช้ 19 ธ.ค. 45" & "" & VSP_NEW_LINE
      Call .AddTable(strFormat, "", strprint, pCol, , , , , , True)
      
      strFormat = "<7|<93" & VSP_NEW_LINE
      
      strprint = "เลขที่" & "|" & Space$(3) & F101_NO '"........................................"
      Call .AddTable(strFormat, "", strprint, pCol, , , , , , True)

'/*line
      If gCurrReq_Type <> gFlagForRepair.Private Then
         .DrawLine .MarginLeft + 1900, .currentY + 160, .MarginLeft + 2200, .currentY + 160
      Else
         .DrawLine .MarginLeft + 1550, .currentY + 160, .MarginLeft + 1650, .currentY + 160
      End If

      strprint = "เรื่อง" & "|" & Space$(3) & "ขออนุมัติซื้อ / จ้าง  " & SUBJECT
      Call .AddTable_MAdj(strFormat, strprint, pCol, "|0.95")

'*/
      
      strprint = "เรียน" & "|" & Space$(3) & Inform
      Call .AddTable_MAdj(strFormat, strprint, pCol, "|0.95")
      
'/*line
      If gCurrReq_Type <> gFlagForRepair.Private Then
         .DrawLine .MarginLeft + 2750, (.currentY - 250) + 396, .MarginLeft + 3050, (.currentY - 250) + 396
      Else
         .DrawLine .MarginLeft + 2400, (.currentY - 250) + 396, .MarginLeft + 2600, (.currentY - 250) + 396
      End If
'*/
      
      strprint = Space$(27) & "เหตุที่ขออนุมัติซื้อ / จ้าง  " & REASON & "|" & "" & VSP_NEW_LINE
      strFormat = "<100|" & VSP_NEW_LINE
      Call .AddTable_MAdj(strFormat, strprint, pCol, "0.94")
      lenReason = Len(REASON)
      If lenReason > 60 And lenReason < 160 Then
         mTB_null = mTB_null - 1
      ElseIf lenReason > 160 Then
         mTB_null = mTB_null - 2
      End If
      
      strFormat = "<7|<33|^2|<27|^2|<29" & VSP_NEW_LINE
      If gCurrReq_Type = gFlagForRepair.Private Then
         strprint = "|" & Space$(13) & "ฉะนั้น จึงเรียนมาเพื่อขออนุมัติ" & "|" & CheckBoxYesNO("N") & "|" & "จัดซื้อโดยวิธี   ................." & "|" & CheckBoxYesNO("Y") & "|" & "จัดจ้างโดยวิธี   " & PROCURE_METHOD & "" & VSP_NEW_LINE
      Else
         strprint = "|" & Space$(13) & "ฉะนั้น จึงเรียนมาเพื่อขออนุมัติ" & "|" & CheckBoxYesNO("Y") & "|" & "จัดซื้อโดยวิธี  " & PROCURE_METHOD & "|" & CheckBoxYesNO("N") & "|" & "จัดจ้างโดยวิธี   ................." & "" & VSP_NEW_LINE
      End If
      .StartTable
      Call .AddTable(strFormat, "", strprint, pCol, , , , , , True)
      Call .TableCell("Wingdings", tcFontName, 1, 3)
      Call .TableCell("Wingdings", tcFontName, 1, 5)
      .EndTable
      
      
      strFormat = "~<70|<30" & VSP_NEW_LINE
      strprint = "เนื่องจาก " & Space$(2) & PROCURE_REASON & "|" & "วงเงินที่จะซื้อ / จ้าง   " & Format(EXPECT_PRICE, "#,##0.00") & "  บาท" & "" & VSP_NEW_LINE
      Call .AddTable(strFormat, "", strprint, pCol, , , , , , True)
'/*line
      If gCurrReq_Type <> gFlagForRepair.Private Then
'         .DrawLine .MarginLeft + 7600, .currentY - 160, .MarginLeft + 7900, .currentY - 160
         .DrawLine .MarginLeft + 8670, .currentY - 160, .MarginLeft + 8970, .currentY - 160
      Else
'         .DrawLine .MarginLeft + 7200, .currentY - 160, .MarginLeft + 7450, .currentY - 160
         .DrawLine .MarginLeft + 8310, .currentY - 160, .MarginLeft + 8560, .currentY - 160
      End If
'*/
      
      If EXPECT_DATE_TYPE = gExpectDate.Working Then
         strprint = "ต้องการใช้พัสดุหรือให้งานนั้นแล้วเสร็จภายใน " & Space$(3) & EXPECT_DATE & Space$(3) & gExpectDate.WorkingName & "  และขอแต่งตั้งคณะกรรมการ ดังนี้" & "|" & "" & VSP_NEW_LINE
      ElseIf EXPECT_DATE_TYPE = gExpectDate.NonWorking Then
         strprint = "ต้องการใช้พัสดุหรือให้งานนั้นแล้วเสร็จภายใน " & Space$(3) & EXPECT_DATE & Space$(3) & gExpectDate.NonWorkingName & "  และขอแต่งตั้งคณะกรรมการ ดังนี้" & "|" & "" & VSP_NEW_LINE
      End If
      
      strFormat = "<100" & VSP_NEW_LINE
      Call .AddTable(strFormat, "", strprint, pCol, , , , , , True)
      If COMMITTEE1_NAME <> "" Then
         If frmEMSS602.Combo2(0).Text <> "" Then
            position1 = frmEMSS602.Combo2(0).Text
         End If
         strFormat = "<40|<37|<23" & VSP_NEW_LINE
         'strformat = "~<49|~<37|~<14" & VSP_NEW_LINE
         strprint = COMMITTEE1_NAME & "|" & "ตำแหน่ง  " & COMMITTEE1_POS & "|" & position1 & "" & VSP_NEW_LINE
         Call .AddTable_MAdj(strFormat, strprint, pCol, "|0.95|")
         mTB_null = mTB_null - 1
      End If
      If COMMITTEE2_NAME <> "" Then
         If frmEMSS602.Combo2(1).Text <> "" Then
            position2 = frmEMSS602.Combo2(1).Text
         End If
         strprint = COMMITTEE2_NAME & "|" & "ตำแหน่ง  " & COMMITTEE2_POS & "|" & position2 & "" & VSP_NEW_LINE
         Call .AddTable_MAdj(strFormat, strprint, pCol, "|0.95|")
         mTB_null = mTB_null - 1
      End If
      If COMMITTEE3_NAME <> "" Then
         If frmEMSS602.Combo2(2).Text <> "" Then
            position3 = frmEMSS602.Combo2(2).Text
         End If
         strprint = COMMITTEE3_NAME & "|" & "ตำแหน่ง  " & COMMITTEE3_POS & "|" & position3 & "" & VSP_NEW_LINE
         Call .AddTable_MAdj(strFormat, strprint, pCol, "|0.95|")
         mTB_null = mTB_null - 1
      End If

   End With


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Print_H_Report")
   Err.Raise gErrhandler.LastErrNo, "Print_H_Report", gErrhandler.LastErrMsg
End Sub


