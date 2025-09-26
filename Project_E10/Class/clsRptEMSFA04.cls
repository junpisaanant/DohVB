VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSFA04"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "clsRptEMSFA04"
Private Const SCREEN_ID = "EMSFA04"
Private Const TITLE_NAME = "แบบรายงานขอซื้อ / จ้าง"

Private Enum GCOL
   C_SEQUENCE
   C_QUANTITY
   C_UNIT_SHORT_NAME
   C_OFFICE_MAT_CODE
   C_OFFICE_MAT_NAME
   C_LAST_PRICE_DATE
   C_LAST_PRICE
   C_QUOTATION_PRICE
   C_TOTAL_QUOTATION_PRICE
   C_OFFICE_MAT_ID
   C_UNIT_ID
   C_UNIT_CODE
   C_UNIT_NAME
   C_TMP_LAST_PRICE
   C_TMP_LAST_PRICE_NOVAT
   C_COUNT
End Enum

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

Private Const COLUMN_FORMAT  As String = "^5|^6|^7|^42|^20|^20;"
Private Const COLUMN_FORMAT2  As String = "^5|^6|^7|^42|^10|^10|^10|^10;"
Private Const DETAIL_FORMAT  As String = "^5|>6|<7|<42|^10|>10|>10|>10;"
Private Const REMARK_FORMAT  As String = "^5|>6|<7|<82;"

Private Const ACCOUNT_TABLE_HEADER As String = "^14|^15|^22|^15|^35|^18;"
Private Const ACCOUNT_TABLE_DETAIL As String = "<14|<15|^22|^15|<35|>18;"

Private Const CHECKBOX_YES As String = "þ"
Private Const CHECKBOX_NO As String = "o"

Private Const MARGIN_TOP_EX As Variant = 1440

Private WithEvents mVSP As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mcArray As CgrdArray
Private mCol() As Long
Private m_LWidth As Long

Private mF101ID As String
Private mF101No As String
Private mF101Date As String
Private mBudgetYear As String
Private mInform As String
Private mSubject As String
Private mReason As String
Private mReqType As String
Private mProcureMethod As String
Private mProcureRefNo As String
Private mProcureReason As String
Private mExpectPrice As String
Private mExpectDate As String
Private mExpectDateType As String
Private mProposeName As String
Private mProposePos As String
Private mProposeDate As String
Private mControlBudgetName As String
Private mControlBudgetPos As String
Private mControlBudgetDate As String
Private mAuditName As String
Private mAuditPos As String
Private mAuditDate As String
Private mApproveName As String
Private mApprovePos As String
Private mApproveDate As String
Private mRemark1 As String
Private mRemark2 As String
Private mRemark3 As String
Private mRemark4 As String
Private mRemark5 As String
Private mCommittee1Name As String
Private mCommittee1Pos As String
Private mCommittee1Res As String
Private mCommittee2Name As String
Private mCommittee2Pos As String
Private mCommittee2Res As String
Private mCommittee3Name As String
Private mCommittee3Pos As String
Private mCommittee3Res As String
Private mCommittee1G1Name As String
Private mCommittee1G1Pos As String
Private mCommittee2G1Name As String
Private mCommittee2G1Pos As String
Private mCommittee3G1Name As String
Private mCommittee3G1Pos As String
Private mTotalList As String
Private mVatType As String
Private mVatRate As String
Private mVatAmount As String
Private mTotalAmount As String
Private mTotalAmountNoVat As String

Private mPrintDetailComplete As Boolean
Private mTextHeight1 As Double
Private mTextHeight2 As Double

Private mAccountTable As String
Private mReserveStatus As String
Private mModulePrice As String

' ========== PROPERTY =========='

Public Property Let P_F101_ID(value As String)
   mF101ID = value
End Property

Public Property Set P_VSP(value As SVSP)
   Set mVSP = value
End Property


' ========== CLASS EVENT ========== '

Private Sub Class_Initialize()
On Error GoTo ErrHandle
   
   Set mcArray = New CgrdArray
   mcArray.init (GCOL.C_COUNT)
   
   mPrintDetailComplete = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Class_Initialize")
   Err.Raise gErrhandler.LastErrNo, "Class_Initialize", gErrhandler.LastErrMsg
End Sub

Private Sub Class_Terminate()
On Error GoTo ErrHandle
   
   Set mcArray = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Class_Terminate")
   Err.Raise gErrhandler.LastErrNo, "Class_Terminate", gErrhandler.LastErrMsg
End Sub


' ========== VSP EVENT ========== '

Private Sub mVSP_EndPage()
On Error GoTo ErrHandle
   
   Dim strPrint As String
   Dim strFormat As String
   
   With mVSP
   
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_EndPage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_EndPage", gErrhandler.LastErrMsg
End Sub

Private Sub mVSP_NewPage()
On Error GoTo ErrHandle
   
   Dim strPrint As String
   Dim strFormat As String
   
   Dim blnFontBold As Boolean
   Dim intFontSize As Integer
   Dim tbsTableBorder As TableBorderSettings
   
   With mVSP
      
      blnFontBold = .FontBold
      intFontSize = .FontSize
      tbsTableBorder = .TableBorder
      
      If .CurrentPage = 1 Then
         Call PrintReportHeader
      End If
      
      If Not mPrintDetailComplete Then
         Call PrintTableHeader
      End If
      
      .FontBold = blnFontBold
      .FontSize = intFontSize
      .TableBorder = tbsTableBorder
      
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_NewPage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_NewPage", gErrhandler.LastErrMsg
End Sub


' ========== FUNCTION ========== '

Public Function Preview() As Boolean
On Error GoTo ErrHandle
   
   Preview = False
   
   If Not Operate Then
      GoTo BEFORE_EXIT
   End If

   Preview = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Preview")
   Err.Raise gErrhandler.LastErrNo, "Preview", gErrhandler.LastErrMsg
End Function

Private Function DecodeCommitteeRes(value As String) As String
On Error GoTo ErrHandle
   
   Select Case value
      Case COMMITTEE_RES_A
         DecodeCommitteeRes = COMMITTEE_RES_A_DESC
      Case COMMITTEE_RES_B
         DecodeCommitteeRes = COMMITTEE_RES_B_DESC
      Case COMMITTEE_RES_C
         DecodeCommitteeRes = COMMITTEE_RES_C_DESC
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DecodeCommittee3Res")
   Err.Raise gErrhandler.LastErrNo, "DecodeCommittee3Res", gErrhandler.LastErrMsg
End Function

Private Function DecodeProcureMethod(value As String) As String
On Error GoTo ErrHandle
   
   Select Case value
      Case PROCURE_METHOD_DEAL
         DecodeProcureMethod = PROCURE_METHOD_DEAL_DESC
      Case PROCURE_METHOD_QUATATION
         DecodeProcureMethod = PROCURE_METHOD_QUATATION_DESC
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DecodeProcureMethod")
   Err.Raise gErrhandler.LastErrNo, "DecodeProcureMethod", gErrhandler.LastErrMsg
End Function

Private Function DecodeExpectDateType(value As String) As String
On Error GoTo ErrHandle
   
   Select Case value
      Case EXPECT_DATE_TYPE_W
         DecodeExpectDateType = EXPECT_DATE_TYPE_W_DESC
      Case EXPECT_DATE_TYPE_N
         DecodeExpectDateType = EXPECT_DATE_TYPE_N_DESC
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DecodeExpectDateType")
   Err.Raise gErrhandler.LastErrNo, "DecodeExpectDateType", gErrhandler.LastErrMsg
End Function

Private Function GetData() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim i As Integer
   Dim lngRowCount As Long
   Dim lngColCount As Long
   Dim strData() As String
   Dim cls As clsPipeData
   
   Dim strOrgID As String
   Dim strF101ID As String
   
   GetData = False
   
   strServiceName = "E10_GetF101"

   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   strOrgID = gUser.ORG_ID
   strF101ID = mF101ID
   
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", strOrgID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "F101_ID", strF101ID) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
      
   If Not SASDShow_Return_Get(gSaSc, lngSout, lngRetCode, strRetMsg) Then
      GoTo BEFORE_EXIT
   End If
   
   mF101No = SASDGetValue(gSaSc, lngSout, "F101_NO")
   mF101ID = SASDGetValue(gSaSc, lngSout, "F101_ID")
   mF101Date = ThaiDate(SASDGetValue(gSaSc, lngSout, "F101_DATE"))
   mInform = SASDGetValue(gSaSc, lngSout, "INFORM")
   mSubject = SASDGetValue(gSaSc, lngSout, "SUBJECT")
   mVatType = SASDGetValue(gSaSc, lngSout, "VAT_TYPE")
   mVatRate = SASDGetValue(gSaSc, lngSout, "VAT_RATE")
   mReason = SASDGetValue(gSaSc, lngSout, "REASON")
   mReqType = SASDGetValue(gSaSc, lngSout, "REQ_TYPE")
   If SASDGetValue(gSaSc, lngSout, "MODULE_PRICE") = gModulePrice.Price Then
      mModulePrice = gModulePrice.PriceName
   ElseIf SASDGetValue(gSaSc, lngSout, "MODULE_PRICE") = gModulePrice.PriceAndQuality Then
      mModulePrice = gModulePrice.PriceAndQualityName
   End If
   mProcureMethod = SASDGetValue(gSaSc, lngSout, "PROCURE_METHOD_DESC")
   mProcureRefNo = SASDGetValue(gSaSc, lngSout, "PROCURE_REF_NO")
   mProcureReason = SASDGetValue(gSaSc, lngSout, "PROCURE_REASON")
   mExpectPrice = Format_Number(SASDGetValue(gSaSc, lngSout, "EXPECT_PRICE"))
   mExpectDate = Trim$(SASDGetValue(gSaSc, lngSout, "EXPECT_DATE"))
   mExpectDateType = DecodeExpectDateType(SASDGetValue(gSaSc, lngSout, "EXPECT_DATE_TYPE"))
   
   mProposeName = SASDGetValue(gSaSc, lngSout, "PROPOSE_NAME")
   mProposePos = SASDGetValue(gSaSc, lngSout, "PROPOSE_POS")
   mProposeDate = ThaiDate(SASDGetValue(gSaSc, lngSout, "PROPOSE_DATE"))
   mControlBudgetName = SASDGetValue(gSaSc, lngSout, "CONTROL_BUDGET_NAME")
   mControlBudgetPos = SASDGetValue(gSaSc, lngSout, "CONTROL_BUDGET_POS")
   mControlBudgetDate = ThaiDate(SASDGetValue(gSaSc, lngSout, "CONTROL_BUDGET_DATE"))
   mAuditName = SASDGetValue(gSaSc, lngSout, "AUDIT_NAME")
   mAuditPos = SASDGetValue(gSaSc, lngSout, "AUDIT_POS")
   mAuditDate = ThaiDate(SASDGetValue(gSaSc, lngSout, "AUDIT_DATE"))
   mApproveName = SASDGetValue(gSaSc, lngSout, "APPROVE_NAME")
   mApprovePos = SASDGetValue(gSaSc, lngSout, "APPROVE_POS")
   mApproveDate = ThaiDate(SASDGetValue(gSaSc, lngSout, "APPROVE_DATE"))

   mRemark1 = SASDGetValue(gSaSc, lngSout, "REMARK1")
   mRemark2 = SASDGetValue(gSaSc, lngSout, "REMARK2")
   mRemark3 = SASDGetValue(gSaSc, lngSout, "REMARK3")
   mRemark4 = SASDGetValue(gSaSc, lngSout, "REMARK4")
   mRemark5 = SASDGetValue(gSaSc, lngSout, "REMARK5")

   mCommittee1Name = SASDGetValue(gSaSc, lngSout, "COMMITTEE1_NAME")
   mCommittee1Pos = SASDGetValue(gSaSc, lngSout, "COMMITTEE1_POS")
   mCommittee1Res = DecodeCommitteeRes(SASDGetValue(gSaSc, lngSout, "COMMITTEE1_RES"))
   mCommittee2Name = SASDGetValue(gSaSc, lngSout, "COMMITTEE2_NAME")
   mCommittee2Pos = SASDGetValue(gSaSc, lngSout, "COMMITTEE2_POS")
   mCommittee2Res = DecodeCommitteeRes(SASDGetValue(gSaSc, lngSout, "COMMITTEE2_RES"))
   mCommittee3Name = SASDGetValue(gSaSc, lngSout, "COMMITTEE3_NAME")
   mCommittee3Pos = SASDGetValue(gSaSc, lngSout, "COMMITTEE3_POS")
   mCommittee3Res = DecodeCommitteeRes(SASDGetValue(gSaSc, lngSout, "COMMITTEE3_RES"))

   mCommittee1G1Name = SASDGetValue(gSaSc, lngSout, "COMMITTEE1_G1_NAME")
   mCommittee1G1Pos = SASDGetValue(gSaSc, lngSout, "COMMITTEE1_G1_POS")
   mCommittee2G1Name = SASDGetValue(gSaSc, lngSout, "COMMITTEE2_G1_NAME")
   mCommittee2G1Pos = SASDGetValue(gSaSc, lngSout, "COMMITTEE2_G1_POS")
   mCommittee3G1Name = SASDGetValue(gSaSc, lngSout, "COMMITTEE3_G1_NAME")
   mCommittee3G1Pos = SASDGetValue(gSaSc, lngSout, "COMMITTEE3_G1_POS")
   
   mTotalList = SASDGetValue(gSaSc, lngSout, "TOT_LIST")
   mVatAmount = Format_Number(SASDGetValue(gSaSc, lngSout, "VAT_AMOUNT"), 2, True)
   mTotalAmount = Format_Number(SASDGetValue(gSaSc, lngSout, "TOT_AMOUNT"), 2, True)
   mTotalAmountNoVat = Format_Number(SASDGetValue(gSaSc, lngSout, "TOT_AMOUNT_NOVAT"), 2, True)
   
   mReserveStatus = SASDGetValue(gSaSc, lngSout, "RESERVE_STATUS")
   
   lngRowCount = val(SASDGetValue(gSaSc, lngSout, "ROW_COUNT"))
   lngColCount = val(SASDGetValue(gSaSc, lngSout, "COL_COUNT"))

   ReDim strData(GCOL.C_COUNT) As String
   Set cls = New clsPipeData

   With cls
      If Not .init(gSaSc, ColumnPipe, lngRowCount, GCOL.C_COUNT, lngSout) Then
         GoTo BEFORE_EXIT
      End If

      Call .SetValue(GCOL.C_SEQUENCE, "F101_ORDER_N")
      Call .SetValue(GCOL.C_OFFICE_MAT_ID, "OFFICE_MAT_ID")
      Call .SetValue(GCOL.C_OFFICE_MAT_CODE, "OFFICE_MAT_CODE")
      Call .SetValue(GCOL.C_OFFICE_MAT_NAME, "OFFICE_MAT_NAME")
      Call .SetValue(GCOL.C_UNIT_ID, "UNIT_ID")
      Call .SetValue(GCOL.C_UNIT_CODE, "UNIT_CODE")
      Call .SetValue(GCOL.C_UNIT_SHORT_NAME, "UNIT_SHORT_NAME")
      Call .SetValue(GCOL.C_UNIT_NAME, "UNIT_NAME")
      Call .SetValue(GCOL.C_QUANTITY, "QUANTITY")
      Call .SetValue(GCOL.C_LAST_PRICE_DATE, "LAST_PRICE_DATE")
      Call .SetValue(GCOL.C_LAST_PRICE, "LAST_PRICE")
      Call .SetValue(GCOL.C_QUOTATION_PRICE, "QUOTATION_PRICE")

      For i = 1 To lngRowCount
         strData(GCOL.C_SEQUENCE) = .GetValue(GCOL.C_SEQUENCE)
         strData(GCOL.C_OFFICE_MAT_ID) = .GetValue(GCOL.C_OFFICE_MAT_ID)
         strData(GCOL.C_OFFICE_MAT_CODE) = .GetValue(GCOL.C_OFFICE_MAT_CODE)
         strData(GCOL.C_OFFICE_MAT_NAME) = .GetValue(GCOL.C_OFFICE_MAT_NAME)
         strData(GCOL.C_UNIT_ID) = .GetValue(GCOL.C_UNIT_ID)
         strData(GCOL.C_UNIT_CODE) = .GetValue(GCOL.C_UNIT_CODE)
         strData(GCOL.C_UNIT_SHORT_NAME) = .GetValue(GCOL.C_UNIT_SHORT_NAME)
         strData(GCOL.C_UNIT_NAME) = .GetValue(GCOL.C_UNIT_NAME)
         strData(GCOL.C_QUANTITY) = Format_Number(.GetValue(GCOL.C_QUANTITY), 0)
         strData(GCOL.C_LAST_PRICE_DATE) = ThaiDate(.GetValue(GCOL.C_LAST_PRICE_DATE))
         strData(GCOL.C_LAST_PRICE) = Format_Number(.GetValue(GCOL.C_LAST_PRICE), 2, True, True)
         strData(GCOL.C_QUOTATION_PRICE) = Format_Number(.GetValue(GCOL.C_QUOTATION_PRICE))
         strData(GCOL.C_TOTAL_QUOTATION_PRICE) = Format_Number(CDbl(strData(GCOL.C_QUOTATION_PRICE)) * CDbl(strData(GCOL.C_QUANTITY)))

         If Not mcArray.Add(strData) Then
            GoTo BEFORE_EXIT
         End If
      Next i
   End With
   
'ส่วนของหน้าตาราง รหัสบัญชี

   Dim mCArrayAcc As CgrdArray
   Dim strMainActivity As String
   Dim dblTotalReserveAmt As Double
   Set mCArrayAcc = New CgrdArray
   
   mCArrayAcc.init (GDCOL.C_COUNT)
   ReDim strData(GDCOL.C_COUNT) As String
   Set cls = New clsPipeData
   
   lngRowCount = val(SASDGetValue(gSaSc, lngSout, "ACC_TABLE_RCNT"))
   lngColCount = val(SASDGetValue(gSaSc, lngSout, "ACC_TABLE_CCNT"))

   If lngRowCount > 0 Then
      With cls
         If Not .init(gSaSc, ColumnPipe, lngRowCount, GDCOL.C_COUNT, lngSout) Then
            GoTo BEFORE_EXIT
         End If
         
         Call .SetValue(GDCOL.C_PLAN_CODE, "A_PLAN_CODE")
         Call .SetValue(GDCOL.C_PROJECT_CODE, "A_PROJECT_CODE")
         Call .SetValue(GDCOL.C_FUND_CODE, "A_FUND_CODE")
         Call .SetValue(GDCOL.C_MONEY_CODE, "A_MONEY_CODE")
         
         Call .SetValue(GDCOL.C_EXP_GROUP_NAME, "A_EXP_GROUP_NAME")
         Call .SetValue(GDCOL.C_ACC_CODE, "A_ACC_CODE")
         Call .SetValue(GDCOL.C_ACC_NAME, "A_ACC_NAME")
         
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

   GetData = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   Err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Function

Private Function Operate() As Boolean
On Error GoTo ErrHandle
   
   Dim strFormat As String
   Dim strPrint As String
   Dim i As Integer
   Dim dblTmpY As Double
   Dim intFontSize As Integer
   
   Dim dblAccountTableHeight As Double
   Dim dblDetailHeight As Double
   Dim dblTempTopYDetail As Double
   Dim dblTempButtomYDetail As Double
   
   Dim lngMaxUBound As Long
   Dim strReservedCheckBox As String
   
   Dim dblCurrentBF_ACCCODE As Double
   Dim dblTempHeight As Double
   Dim dbl2ndHeaderRowHeight As Double
   
   Operate = False
   
   With mVSP
      If Not GetData() Then
         GoTo BEFORE_EXIT
      End If
      
      .MarginTop = G_MARGINTOP
      .MarginBottom = 360
      .MarginLeft = G_MARGINLEFT
      .MarginRight = G_MARGINRIGHT
      .Orientation = orPortrait
      m_LWidth = mVSP.PageWidth - mVSP.MarginLeft - mVSP.MarginRight
      
      .FontName = G_FONTNAMEDETAIL
      .FontSize = G_FONTSIZEDETAIL
      .FontBold = G_FONTBOLDDETAIL
      
      
      .StartDoc (True)
      
      ' ผู้ขออนุมัติ
      'Calculate Table
      mTextHeight1 = 0
      strFormat = ">15|^30|<25|^20|^10;"
      strPrint = "||||;"
      Call CalTable(mVSP, mCol, strFormat, strPrint, mTextHeight1)
      strPrint = "(ลงนาม)|||" & ThaiShortDate(DateDMY2YMD(mProposeDate)) & "|;"
      Call CalTable(mVSP, mCol, strFormat, strPrint, mTextHeight1)
      strPrint = "(|" & mProposeName & "|)|วันที่|;"
      Call CalTable(mVSP, mCol, strFormat, strPrint, mTextHeight1)
      strPrint = "ตำแหน่ง|" & mProposePos & "|||;"
      Call CalTable(mVSP, mCol, strFormat, strPrint, mTextHeight1)
      'End Calculate Table
      
      Debug.Print ("[คำนวณ] หลังรวมทั้งสิ้น -> ก่อนรหัสบัญชี = " & mTextHeight1)
      
      ' รหัสบัญชี
      'Calculate Table
      mTextHeight2 = 0
      strFormat = "^100|;"
      strPrint = "รหัสบัญชี|;"
      Call CalTable(mVSP, mCol, strFormat, strPrint, mTextHeight2)
      
      strFormat = ACCOUNT_TABLE_HEADER
      strPrint = "แผนงาน|งาน/โครงการ|ศูนย์ต้นทุน|แหล่งของเงิน|กิจกรรมหลัก|งบประมาณ;"
      Call CalTable(mVSP, mCol, strFormat, strPrint, dbl2ndHeaderRowHeight)
      
      dblTempTopYDetail = mTextHeight2
      
      If Not mAccountTable = "" Then
         strFormat = ACCOUNT_TABLE_DETAIL
         strPrint = mAccountTable
         Call CalTable(mVSP, mCol, strFormat, strPrint, dblAccountTableHeight, "0.9|0.9|||0.9|")
      End If
      
      strFormat = ACCOUNT_TABLE_HEADER
      strPrint = "|||||;"
      Call CalTable(mVSP, mCol, strFormat, strPrint, mTextHeight2)
      strPrint = "|||||;"
      Call CalTable(mVSP, mCol, strFormat, strPrint, mTextHeight2)
      strPrint = "|||||;"
      Call CalTable(mVSP, mCol, strFormat, strPrint, mTextHeight2)
      strPrint = "|||||;"
      Call CalTable(mVSP, mCol, strFormat, strPrint, mTextHeight2)
      strPrint = "|||||;"
      Call CalTable(mVSP, mCol, strFormat, strPrint, mTextHeight2)
      
      dblTempButtomYDetail = mTextHeight2
      dblDetailHeight = dblTempButtomYDetail - dblTempTopYDetail
      
      'ถ้าข้อมูลรายการรหัสบัญชีมีมากกว่า 5 บรรทัด + ส่วนที่เกินไปใน ผลรวมความสูงที่คำนวณได้
      If (dblAccountTableHeight + dbl2ndHeaderRowHeight) > dblDetailHeight Then
         mTextHeight2 = mTextHeight2 + ((dblAccountTableHeight + dbl2ndHeaderRowHeight) - dblDetailHeight)
      Else
         mTextHeight2 = mTextHeight2 + dbl2ndHeaderRowHeight
      End If
      
      Debug.Print ("[คำนวณ] ความสูงของตารางรหัสบัญชี = " & mTextHeight2)
      
      strFormat = "^18|^3|<20|^3|<20|^36;"
      strPrint = "||มีงบประมาณ||รอเงินงบประมาณ|ตรวจสอบแล้ว  เห็นควรดำเนินการต่อไป;"
      Call CalTable(mVSP, mCol, strFormat, strPrint, mTextHeight2)
      strFormat = ">10|^30|<5|>15|^30|<10;"
      strPrint = "(ลงนาม)|||(ลงนาม)||;"
      Call CalTable(mVSP, mCol, strFormat, strPrint, mTextHeight2)
      strPrint = "(|" & mControlBudgetName & "|)|(|" & mAuditName & "|);"
      Call CalTable(mVSP, mCol, strFormat, strPrint, mTextHeight2)
      strPrint = "ตำแหน่ง|" & mControlBudgetPos & "||ตำแหน่ง|" & mAuditPos & "|;"
      Call CalTable(mVSP, mCol, strFormat, strPrint, mTextHeight2)
      strPrint = "|ผู้ควบคุมงบประมาณ||วันที่|" & ThaiShortDate(DateDMY2YMD(mAuditDate)) & "|;"
      Call CalTable(mVSP, mCol, strFormat, strPrint, mTextHeight2)
      strPrint = "วันที่|" & ThaiShortDate(DateDMY2YMD(mControlBudgetDate)) & "||||;"
      Call CalTable(mVSP, mCol, strFormat, strPrint, mTextHeight2)
      strFormat = ">35|^30|<35;"
      strPrint = "|||;"
      Call CalTable(mVSP, mCol, strFormat, strPrint, mTextHeight2)
      strPrint = "|อนุมัติให้ดำเนินการได้|;"
      Call CalTable(mVSP, mCol, strFormat, strPrint, mTextHeight2)
      strPrint = "(ลงนาม)||;"
      Call CalTable(mVSP, mCol, strFormat, strPrint, mTextHeight2)
      strPrint = "(|" & mApproveName & "|);"
      Call CalTable(mVSP, mCol, strFormat, strPrint, mTextHeight2)
      strPrint = "ตำแหน่ง|" & mApprovePos & "|;"
      Call CalTable(mVSP, mCol, strFormat, strPrint, mTextHeight2)
      strPrint = "วันที่|" & ThaiShortDate(DateDMY2YMD(mApproveDate)) & "|;"
      Call CalTable(mVSP, mCol, strFormat, strPrint, mTextHeight2)
      intFontSize = .FontSize
      .FontSize = 10
      strFormat = "^3|<97;"
      strPrint = "|หมายเหตุ  กรณีจ้างใดที่ไม่สามารถใช้แบบฟอร์มนี้ได้  ขอให้ดำเนินการให้เป็นไปตามระเบียบสำนักนายกรัฐมนตรีว่าด้วยการพัสดุ  พ.ศ. 2535  และที่แก้ไขเพิ่มเติม;"
      Call CalTable(mVSP, mCol, strFormat, strPrint, mTextHeight2)
      .FontSize = intFontSize
      'End Calculate Table
      
      Debug.Print ("[คำนวณ] delta .Current รหัสบัญชี --> หมายเหตุ" & mTextHeight2)
      Debug.Print ("")
      
      Call PrintTableDetail
      
      mPrintDetailComplete = True
      
      ' ผู้ขออนุมัติ
      If Not CheckNotExceedPage(mVSP, mTextHeight1) Then
         .NewPage
      End If
      
      dblTempHeight = .currentY
      
      strFormat = ">15|^30|<25|^20|^10;"
      strPrint = "||||;"
      Call .AddTable(strFormat, "", strPrint, mCol)
      
      strPrint = "(ลงนาม)|||" & ThaiShortDate(DateDMY2YMD(mProposeDate)) & "|;"
      Call .AddTable(strFormat, "", strPrint, mCol)
      Call DrawDotUnderLine(mVSP, strFormat, 2, 75)
      Call DrawDotUnderLine(mVSP, strFormat, 4, 75)
      
      strPrint = "(|" & mProposeName & "|)|วันที่|;"
      Call .AddTable(strFormat, "", strPrint, mCol)
      Call DrawDotUnderLine(mVSP, strFormat, 2, 75)
      
      strPrint = "ตำแหน่ง|" & mProposePos & "|||;"
      Call .AddTable(strFormat, "", strPrint, mCol)
      Call DrawDotUnderLine(mVSP, strFormat, 2, 75)
      
      Debug.Print ("[พิมพ์จริง] หลังรวมทั้งสิ้น -> ก่อนรหัสบัญชี = " & .currentY - dblTempHeight)
      
      ' รหัสบัญชี ------------------------------------------------------------------------
      If Not CheckNotExceedPage(mVSP, mTextHeight2) Then
         .NewPage
         .currentY = MARGIN_TOP_EX
      End If
      
      dblCurrentBF_ACCCODE = .currentY
      Debug.Print ("[พิมพ์จริง] .CurrentY ก่อนพิมพ์ รหัสบัญชี == " & .currentY)
      
      .TableBorder = tbAll
      strFormat = "^100|;"
      strPrint = "รหัสบัญชี|;"
      Call .AddTable(strFormat, "", strPrint, mCol)
      
      strFormat = ACCOUNT_TABLE_HEADER
      strPrint = "แผนงาน|งาน/โครงการ|ศูนย์ต้นทุน|แหล่งของเงิน|กิจกรรมหลัก|งบประมาณ;"
      Call .AddTable(strFormat, "", strPrint, mCol)
      
      If mAccountTable = "" Then
         dblTmpY = .currentY
         .TableBorder = tbColumns
         strPrint = "|||||;"
         Call .AddTable(strFormat, "", strPrint, mCol)
         strPrint = "|||||;"
         Call .AddTable(strFormat, "", strPrint, mCol)
         strPrint = "|||||;"
         Call .AddTable(strFormat, "", strPrint, mCol)
         strPrint = "|||||;"
         Call .AddTable(strFormat, "", strPrint, mCol)
         strPrint = "|||||;"
         Call .AddTable(strFormat, "", strPrint, mCol)
      Else
         dblTmpY = .currentY
         
         .TableBorder = tbColumns
         strFormat = ACCOUNT_TABLE_DETAIL
         strPrint = mAccountTable
         Call .AddTable_MAdj(strFormat, strPrint, mCol, "0.9|0.9|||0.9|")
         
         Dim retData() As String
         lngMaxUBound = 0
         For i = 0 To UBound(Split(strFormat, "|"))
            Call CalText_MAdj(mVSP, strFormat, strPrint, (i + 1), "0.9|0.9|||0.9|", retData, True)
            If UBound(retData) > lngMaxUBound Then
               lngMaxUBound = UBound(retData)
            End If
         Next i
         
         If ((lngMaxUBound + 1) < 5) Then
            For i = 1 To (5 - (lngMaxUBound + 1))
               strPrint = "|||||;"
               Call .AddTable(strFormat, "", strPrint, mCol)
            Next i
         End If
         
      End If
      
      Debug.Print ("[พิมพ์จริง] ความสูงของตารางบัญชี = " & .currentY - dblTmpY)
      Debug.Print ("[พิมพ์จริง] รหัสบัญชี + ข้อมูลกันเงิน = " & .currentY - dblTempHeight)
      
      If mReserveStatus = RESERVE_STATUS_CLOSE Then
         strReservedCheckBox = CHECKBOX_YES
      Else
         strReservedCheckBox = CHECKBOX_NO
      End If
      
      .TableBorder = tbTop
      strFormat = "^18|^3|<20|^3|<20|^36;"
      strPrint = "|" & strReservedCheckBox & "|มีงบประมาณ|" & CHECKBOX_NO & "|รอเงินงบประมาณ|ตรวจสอบแล้ว  เห็นควรดำเนินการต่อไป;"
      .StartTable
      Call .AddTable(strFormat, "", strPrint, mCol)
      Call .TableCell("Wingdings", tcFontName, 1, 2)
      Call .TableCell("Wingdings", tcFontName, 1, 4)
      .EndTable

      'สิ้นสุดตารางรหัสบัญชี -------------------------------------------------------------------

      .TableBorder = tbNone
      strFormat = ">10|^30|<5|>15|^30|<10;"
      strPrint = "(ลงนาม)|||(ลงนาม)||;"
      Call .AddTable(strFormat, "", strPrint, mCol)
      Call DrawDotUnderLine(mVSP, strFormat, 2, 75)
      Call DrawDotUnderLine(mVSP, strFormat, 5, 75)
      
      strPrint = "(|" & mControlBudgetName & "|)|(|" & mAuditName & "|);"
      Call .AddTable(strFormat, "", strPrint, mCol)
      Call DrawDotUnderLine(mVSP, strFormat, 2, 75)
      Call DrawDotUnderLine(mVSP, strFormat, 5, 75)
      
      strPrint = "ตำแหน่ง|" & mControlBudgetPos & "||ตำแหน่ง|" & mAuditPos & "|;"
      Call .AddTable(strFormat, "", strPrint, mCol)
      Call DrawDotUnderLine(mVSP, strFormat, 2, 75)
      Call DrawDotUnderLine(mVSP, strFormat, 5, 75)
      
      strPrint = "|ผู้ควบคุมงบประมาณ||วันที่|" & ThaiShortDate(DateDMY2YMD(mAuditDate)) & "|;"
      Call .AddTable(strFormat, "", strPrint, mCol)
      Call DrawDotUnderLine(mVSP, strFormat, 5, 75)
      
      strPrint = "วันที่|" & ThaiShortDate(DateDMY2YMD(mControlBudgetDate)) & "||||;"
      Call .AddTable(strFormat, "", strPrint, mCol)
      Call DrawDotUnderLine(mVSP, strFormat, 2, 75)
      
      .TableBorder = tbTop
      strFormat = ">35|^30|<35;"
      strPrint = "|||;"
      Call .AddTable(strFormat, "", strPrint, mCol)
      
      .TableBorder = tbNone
      strPrint = "|อนุมัติให้ดำเนินการได้|;"
      Call .AddTable(strFormat, "", strPrint, mCol)
      
      strPrint = "(ลงนาม)||;"
      Call .AddTable(strFormat, "", strPrint, mCol)
      Call DrawDotUnderLine(mVSP, strFormat, 2, 75)
      
      strPrint = "(|" & mApproveName & "|);"
      Call .AddTable(strFormat, "", strPrint, mCol)
      Call DrawDotUnderLine(mVSP, strFormat, 2, 75)
      
      strPrint = "ตำแหน่ง|" & mApprovePos & "|;"
      Call .AddTable(strFormat, "", strPrint, mCol)
      Call DrawDotUnderLine(mVSP, strFormat, 2, 75)
      
      strPrint = "วันที่|" & ThaiShortDate(DateDMY2YMD(mApproveDate)) & "|;"
      Call .AddTable(strFormat, "", strPrint, mCol)
      Call DrawDotUnderLine(mVSP, strFormat, 2, 75)
      
      Call .DrawLine(.MarginLeft, dblTmpY, .MarginLeft, .currentY)
      Call .DrawLine(.PageWidth - .MarginRight, dblTmpY, .PageWidth - .MarginRight, .currentY)
      
      .TableBorder = tbTop
      intFontSize = .FontSize
      .FontSize = 10
      strFormat = "^2|<98;"
      strPrint = "|หมายเหตุ  กรณีจ้างใดที่ไม่สามารถใช้แบบฟอร์มนี้ได้  ขอให้ดำเนินการให้เป็นไปตามระเบียบสำนักนายกรัฐมนตรีว่าด้วยการพัสดุ  พ.ศ. 2535  และที่แก้ไขเพิ่มเติม;"
      Call .AddTable(strFormat, "", strPrint, mCol)
      .FontSize = intFontSize
      .TableBorder = tbNone
      
      Debug.Print ("[พิมพ์จริง] .CurrentY หลังพิมพ์หมายเหตุ == " & .currentY)
      Debug.Print ("[พิมพ์จริง] delta .CurrentY รหัสบัญชี --> หมายเหตุ == " & .currentY - dblCurrentBF_ACCCODE)
      
      .EndDoc
      
   End With

   Operate = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Operate")
   Err.Raise gErrhandler.LastErrNo, "Operate", gErrhandler.LastErrMsg
End Function

Private Sub PrintReportHeader()
On Error GoTo ErrHandle
   
   Dim strPrint As String
   Dim strFormat As String
   
   With mVSP
      
      strFormat = "^30|^40|>30;"
      strPrint = "|กรมทางหลวง|พ.1-01"
      .StartTable
      Call .AddTable(strFormat, "", strPrint, mCol)
      Call .TableCell(True, tcFontBold, 1, 2)
      Call .TableCell(16, tcFontSize, 1, 2)
      .EndTable
      
      strPrint = "|" & TITLE_NAME & "|กรมทางหลวง;"
      .StartTable
      Call .AddTable(strFormat, "", strPrint, mCol)
      Call .TableCell(True, tcFontBold, 1, 2)
      Call .TableCell(14, tcFontSize, 1, 2)
      .EndTable
      Call DrawLineStrikethrough(5830, 6180, 5430, 5670, 180)
      
      strPrint = "||เริ่มใช้ 19 ธ.ค. 45;"
      Call .AddTable(strFormat, "", strPrint, mCol)
      
      strFormat = "<8|<92;"
      strPrint = "เลขที่|" & mF101No & ";"
      Call .AddTable(strFormat, "", strPrint, mCol)
      strPrint = "เรื่อง|ขออนุมัติซื้อ/จ้าง  " & mSubject & ";"
      Call DrawLineStrikethrough(1720, 1970, 1470, 1650, -164)
      Call .AddTable_MAdj(strFormat, strPrint, mCol, "|0.95")
      strPrint = "เรียน|" & mInform & ";"
      Call .AddTable_MAdj(strFormat, strPrint, mCol, "|0.94")
      
      strFormat = "<100|;"
      strPrint = Space$(24) & "เหตุผลที่ขออนุมัติซื้อ/จ้าง  " & mReason & "|;"
      Call DrawLineStrikethrough(2680, 2920, 2440, 2620, -164)
      Call .AddTable_MAdj(strFormat, strPrint, mCol, "0.95|;")
      
      
      strFormat = "^12|<25|^3|<25|^3|<25|^7;"
      Select Case mReqType
         Case F101_REQ_TYPE_REC_PAY, F101_REQ_TYPE_STOCK
            strPrint = "|ฉะนั้น จึงเรียนมาเพื่อขอนุมัติ|" & CHECKBOX_YES & "|จัดซื้อโดยวิธี  " & mProcureMethod & "|" & CHECKBOX_NO & "|จัดจ้างโดยวิธี  ....................|;"
         Case Else
            strPrint = "|ฉะนั้น จึงเรียนมาเพื่อขอนุมัติ|" & CHECKBOX_NO & "|จัดซื้อโดยวิธี  ....................|" & CHECKBOX_YES & "|จัดจ้างโดยวิธี  " & mProcureMethod & "|;"
      End Select
      .StartTable
      'Call .AddTable(strFormat, "", strPrint, mCol, , , , , , , , , , "0|0|0|2|0|0|0")
      Call .AddTable_MAdj(strFormat, strPrint, mCol, "0|0|0|0.95|0|0|0")
      Call .TableCell("Wingdings", tcFontName, 1, 3)
      Call .TableCell("Wingdings", tcFontName, 1, 5)
      .EndTable
      
      strFormat = "<8|<60|<32;"
      strPrint = "เนื่องจาก|" & mProcureReason & "|วงเงินที่จะซื้อ/จ้าง  " & mExpectPrice & "  บาท;"
      Call .AddTable(strFormat, "", strPrint, mCol)
      Call DrawLineStrikethrough(8030, 8290, 7770, 7990, 160)
      
      strFormat = "<100|;"
      strPrint = "ต้องการใช้พัสดุหรือให้งานนั้นแล้วเสร็จภายใน  " & mExpectDate & "  " & mExpectDateType & "  และขอแต่งตั้งคณะกรรมการ ดังนี้|;"
      Call .AddTable(strFormat, "", strPrint, mCol)
      
      If Len(mCommittee1Name) <> 0 Then
         strFormat = "<40|<37|<23;"
         strPrint = mCommittee1Name & "|ตำแหน่ง  " & mCommittee1Pos & "|" & mCommittee1Res
         Call .AddTable(strFormat, "", strPrint, mCol)
      End If
      
      If Len(mCommittee2Name) <> 0 Then
         strFormat = "<40|<37|<23;"
         strPrint = mCommittee2Name & "|ตำแหน่ง  " & mCommittee2Pos & "|" & mCommittee2Res
         Call .AddTable(strFormat, "", strPrint, mCol)
      End If
      
      If Len(mCommittee3Name) <> 0 Then
         strFormat = "<40|<37|<23;"
         strPrint = mCommittee3Name & "|ตำแหน่ง  " & mCommittee3Pos & "|" & mCommittee3Res
         Call .AddTable(strFormat, "", strPrint, mCol)
      End If
      
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintReportHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintReportHeader", gErrhandler.LastErrMsg
End Sub

Private Sub PrintTableHeader()
On Error GoTo ErrHandle
   
   Dim strPrint As String
   Dim strFormat As String
   Dim dblStartY As Double
   Dim tbsTableBorder As TableBorderSettings
   
   With mVSP
      
      tbsTableBorder = .TableBorder
      .TableBorder = tbNone
      
      If .CurrentPage <> 1 Then
         strFormat = "<8|<92;"
         strPrint = "เลขที่|" & mF101No & ";"
         Call .AddTable(strFormat, "", strPrint, mCol)
      End If
      
      .TableBorder = tbAll
      dblStartY = .currentY
      
      strFormat = COLUMN_FORMAT
      Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 1, 6)
      .TableBorder = tbColumns
      strPrint = "ลำดับ|จำนวน|หน่วย|รายการ|ราคาครั้งหลังสุด|ราคาที่สืบทราบ/ประมาณได้;"
      Call .AddTable(strFormat, "", strPrint, mCol)
      Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 5, 6)
      
      strFormat = COLUMN_FORMAT2
      strPrint = "ที่||||ว.ด.ป.|หน่วยละ|หน่วยละ|รวม;"
      Call .AddTable(strFormat, "", strPrint, mCol)
      Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 1, 8)
      
      Call .DrawLine(.MarginLeft, dblStartY, .MarginLeft, .currentY)
      Call .DrawLine(.PageWidth - .MarginRight, dblStartY, .PageWidth - .MarginRight, .currentY)
      
      .TableBorder = tbsTableBorder
      
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintTableHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintTableHeader", gErrhandler.LastErrMsg
End Sub

Private Sub PrintTableDetail()
On Error GoTo ErrHandle
   
   Dim strFormat As String
   Dim strPrint As String
   Dim i As Integer
   Dim dblStartY As Double
   Dim dblTextHeightSummary As Double
   Dim dblTextHeightTotalUnit As Double
   Dim dDetailRowHeight As Double
   Dim lngTotalQuantity As Long
   Dim blnPrintVoid As Boolean
   
   Dim iFontSize As Integer
   
   With mVSP
      
      .TableBorder = tbAll
      
      ' ======================== Start Calculate Table ===============================
      dblTextHeightSummary = 0
      
      strFormat = DETAIL_FORMAT
      strPrint = "|||||||;"
      Call CalTable(mVSP, mCol, strFormat, strPrint, dblTextHeightSummary)
      
      Select Case mVatType
         Case VAT_TYPE_INCLUDE_VAT
            strFormat = "^5|>6|<7|>42|^10|>10|>10|>10;"
            strPrint = "|||ราคารวมภาษีมูลค่าเพิ่ม||||" & mTotalAmount & ";"
            Call CalTable(mVSP, mCol, strFormat, strPrint, dblTextHeightSummary)
            strPrint = "|||ราคาสินค้า||||" & mTotalAmountNoVat & ";"
            Call CalTable(mVSP, mCol, strFormat, strPrint, dblTextHeightSummary)
            strPrint = "|||ภาษีมูลค่าเพิ่ม  " & mVatRate & " %||||" & mVatAmount & ";"
            Call CalTable(mVSP, mCol, strFormat, strPrint, dblTextHeightSummary)
            
         Case VAT_TYPE_EXCLUDE_VAT
            strFormat = "^5|>6|<7|>42|^10|>10|>10|>10;"
            strPrint = "|||ราคาสินค้า||||" & mTotalAmountNoVat & ";"
            Call CalTable(mVSP, mCol, strFormat, strPrint, dblTextHeightSummary)
            strPrint = "|||ภาษีมูลค่าเพิ่ม  " & mVatRate & " %||||" & mVatAmount & ";"
            Call CalTable(mVSP, mCol, strFormat, strPrint, dblTextHeightSummary)
            strPrint = "|||รวมเป็นเงิน||||" & mTotalAmount & ";"
            Call CalTable(mVSP, mCol, strFormat, strPrint, dblTextHeightSummary)
            
         Case VAT_TYPE_NO_VAT
            strFormat = "^5|>6|<7|>42|^10|>10|>10|>10;"
            strPrint = "|||รวมเป็นเงิน||||" & mTotalAmount & ";"
            Call CalTable(mVSP, mCol, strFormat, strPrint, dblTextHeightSummary)
            
      End Select
      
      blnPrintVoid = True
      
      If Len(mCommittee1G1Name) <> 0 Then
         blnPrintVoid = False
         
         strFormat = "^18|<42|^10|<20|^10;"
         strPrint = "|คณะกรรมการประเมินราคากลาง|||;"
         Call CalTable(mVSP, mCol, strFormat, strPrint, dblTextHeightSummary)
         
         strPrint = "|" & mCommittee1G1Name & "     " & mCommittee1G1Pos & "||ประธานกรรมการ|;"
         Call CalTable(mVSP, mCol, strFormat, strPrint, dblTextHeightSummary)

         strPrint = "|" & mCommittee2G1Name & "     " & mCommittee2G1Pos & "||กรรมการ|;"
         Call CalTable(mVSP, mCol, strFormat, strPrint, dblTextHeightSummary)
         
         strPrint = "|" & mCommittee3G1Name & "     " & mCommittee3G1Pos & "||กรรมการ|;"
         Call CalTable(mVSP, mCol, strFormat, strPrint, dblTextHeightSummary)
      End If
      

      'Find Cell Height
      Dim cellHeight As Double
      Dim remarkHeight As Double
      'Dim sFormatAdjRemark As String
      Dim pCol() As Long
      
      'sFormatAdjRemark = "0|1"
      strFormat = REMARK_FORMAT
      Call CalTable(mVSP, pCol, strFormat, "|||" & Space(1), cellHeight)
      cellHeight = mVSP.TextHei + 100
         
      If Len(mRemark1) <> 0 Then
         blnPrintVoid = False
         strFormat = REMARK_FORMAT
         strPrint = "|||" & mRemark1 & ";"
         remarkHeight = 0
         Call CalTable(mVSP, pCol, strFormat, strPrint, remarkHeight)
         Do While (remarkHeight > cellHeight)
            mRemark1 = Mid(mRemark1, 1, Len(mRemark1) - 1)
            strPrint = "|||" & mRemark1 & ";"
            remarkHeight = 0
            Call CalTable(mVSP, pCol, strFormat, strPrint, remarkHeight)
         Loop
         Call CalTable(mVSP, pCol, strFormat, strPrint, dblTextHeightSummary)
      End If

      If Len(mRemark2) <> 0 Then
         blnPrintVoid = False
         strFormat = REMARK_FORMAT
         strPrint = "|||" & mRemark2 & ";"
         remarkHeight = 0
         Call CalTable(mVSP, pCol, strFormat, strPrint, remarkHeight)
         Do While (remarkHeight > cellHeight)
            mRemark2 = Mid(mRemark2, 1, Len(mRemark2) - 1)
            strPrint = "|||" & mRemark2 & ";"
            remarkHeight = 0
            Call CalTable(mVSP, pCol, strFormat, strPrint, remarkHeight)
         Loop
         Call CalTable(mVSP, pCol, strFormat, strPrint, dblTextHeightSummary)
      End If

      If Len(mRemark3) <> 0 Then
         blnPrintVoid = False
         strFormat = REMARK_FORMAT
         strPrint = "|||" & mRemark3 & ";"
         remarkHeight = 0
         Call CalTable(mVSP, pCol, strFormat, strPrint, remarkHeight)
         Do While (remarkHeight > cellHeight)
            mRemark3 = Mid(mRemark3, 1, Len(mRemark3) - 1)
            strPrint = "|||" & mRemark3 & ";"
            remarkHeight = 0
            Call CalTable(mVSP, pCol, strFormat, strPrint, remarkHeight)
         Loop
         Call CalTable(mVSP, pCol, strFormat, strPrint, dblTextHeightSummary)
      End If

      If Len(mRemark4) <> 0 Then
         blnPrintVoid = False
         strFormat = REMARK_FORMAT
         strPrint = "|||" & mRemark4 & ";"
         remarkHeight = 0
         Call CalTable(mVSP, pCol, strFormat, strPrint, remarkHeight)
         Do While (remarkHeight > cellHeight)
            mRemark4 = Mid(mRemark4, 1, Len(mRemark4) - 1)
            strPrint = "|||" & mRemark4 & ";"
            remarkHeight = 0
            Call CalTable(mVSP, pCol, strFormat, strPrint, remarkHeight)
         Loop
         Call CalTable(mVSP, pCol, strFormat, strPrint, dblTextHeightSummary)
      End If
                  
      If Len(mRemark5) <> 0 Then
         blnPrintVoid = False
         strFormat = REMARK_FORMAT
         strPrint = "|||" & mRemark5 & ";"
         remarkHeight = 0
         Call CalTable(mVSP, pCol, strFormat, strPrint, remarkHeight)
         Do While (remarkHeight > cellHeight)
            mRemark5 = Mid(mRemark5, 1, Len(mRemark5) - 1)
            strPrint = "|||" & mRemark5 & ";"
            remarkHeight = 0
            Call CalTable(mVSP, pCol, strFormat, strPrint, remarkHeight)
         Loop
         Call CalTable(mVSP, pCol, strFormat, strPrint, dblTextHeightSummary)
      End If
      
      '=========================== เกณฑ์พิจารณา ==============================
      If mModulePrice <> "" Then
         strFormat = DETAIL_FORMAT
         strPrint = "|||" & "เกณฑ์การพิจารณา ใช้" & mModulePrice & "||||;"
         Call CalTable(mVSP, pCol, strFormat, strPrint, dblTextHeightSummary)
      End If
      '===================================================================
      
      If blnPrintVoid Then
         strFormat = DETAIL_FORMAT
         strPrint = "|||||||;"
         Call CalTable(mVSP, mCol, strFormat, strPrint, dblTextHeightSummary)
      End If
      
      dblTextHeightTotalUnit = 0
      strFormat = "^20|<80;"
      strPrint = "|รวมทั้งสิ้น  " & mTotalList & "  รายการ  จำนวน  " & lngTotalQuantity & "  หน่วย" & Space$(10) & "เป็นเงิน  " & mTotalAmount & "  บาท"
      Call CalTable(mVSP, mCol, strFormat, strPrint, dblTextHeightTotalUnit)
      ' ======================== End Calculate Table ===============================
      
      ' ========================== Start Add Table =================================
      lngTotalQuantity = 0
      strFormat = DETAIL_FORMAT
      For i = 1 To mcArray.ItemCount
      
         dDetailRowHeight = 0
         strPrint = mcArray(i, GCOL.C_SEQUENCE) & "|" _
                           & mcArray(i, GCOL.C_QUANTITY) & "|" _
                           & mcArray(i, GCOL.C_UNIT_SHORT_NAME) & "|" _
                           & mcArray(i, GCOL.C_OFFICE_MAT_CODE) & "  " & mcArray(i, GCOL.C_OFFICE_MAT_NAME) & "|" _
                           & mcArray(i, GCOL.C_LAST_PRICE_DATE) & "|" _
                           & mcArray(i, GCOL.C_LAST_PRICE) & "|" _
                           & mcArray(i, GCOL.C_QUOTATION_PRICE) & "|" _
                           & mcArray(i, GCOL.C_TOTAL_QUOTATION_PRICE) & ";"
                           
         Call CalTable(mVSP, mCol, strFormat, strPrint, dDetailRowHeight, "0|0|0|0.9|0|0|0|0")
         If i + 1 > mcArray.ItemCount Then
            If Not CheckNotExceedPage(mVSP, dDetailRowHeight + dblTextHeightSummary + dblTextHeightTotalUnit + mTextHeight1) Then
               .NewPage
            End If
         End If
         
         Call .AddTable_MAdj(strFormat, strPrint, mCol, "0|0|0|0.9|0|0|0|0")
         
         lngTotalQuantity = lngTotalQuantity + CLng(mcArray(i, GCOL.C_QUANTITY))

      Next i
      
      strPrint = "|||||||;"
      Call .AddTable(strFormat, "", strPrint, mCol)
      
      Select Case mVatType
         Case VAT_TYPE_INCLUDE_VAT
            strFormat = "^5|>6|<7|>42|^10|>10|>10|>10;"
            strPrint = "|||ราคารวมภาษีมูลค่าเพิ่ม||||" & mTotalAmount & ";"
            Call .AddTable(strFormat, "", strPrint, mCol)
            strPrint = "|||ราคาสินค้า||||" & mTotalAmountNoVat & ";"
            Call .AddTable(strFormat, "", strPrint, mCol)
            strPrint = "|||ภาษีมูลค่าเพิ่ม  " & mVatRate & " %||||" & mVatAmount & ";"
            Call .AddTable(strFormat, "", strPrint, mCol)
            
         Case VAT_TYPE_EXCLUDE_VAT
            strFormat = "^5|>6|<7|>42|^10|>10|>10|>10;"
            strPrint = "|||ราคาสินค้า||||" & mTotalAmountNoVat & ";"
            Call .AddTable(strFormat, "", strPrint, mCol)
            strPrint = "|||ภาษีมูลค่าเพิ่ม  " & mVatRate & " %||||" & mVatAmount & ";"
            Call .AddTable(strFormat, "", strPrint, mCol)
            strPrint = "|||รวมเป็นเงิน||||" & mTotalAmount & ";"
            Call .AddTable(strFormat, "", strPrint, mCol)
            
         Case VAT_TYPE_NO_VAT
            strFormat = "^5|>6|<7|>42|^10|>10|>10|>10;"
            strPrint = "|||รวมเป็นเงิน||||" & mTotalAmount & ";"
            Call .AddTable(strFormat, "", strPrint, mCol)
            
      End Select
      
      dblStartY = .currentY
      blnPrintVoid = True
      
      If Len(mCommittee1G1Name) <> 0 Then
         blnPrintVoid = False
         
         strFormat = "^18|<42|^10|<20|^10;"
         strPrint = "|คณะกรรมการประเมินราคากลาง|||;"
         Call .AddTable(strFormat, "", strPrint, mCol)
         
         strPrint = "|" & mCommittee1G1Name & "     " & mCommittee1G1Pos & "||ประธานกรรมการ|;"
         Call .AddTable(strFormat, "", strPrint, mCol)

         strPrint = "|" & mCommittee2G1Name & "     " & mCommittee2G1Pos & "||กรรมการ|;"
         Call .AddTable(strFormat, "", strPrint, mCol)
         
         strPrint = "|" & mCommittee3G1Name & "     " & mCommittee3G1Pos & "||กรรมการ|;"
         Call .AddTable(strFormat, "", strPrint, mCol)
         
         'format is  "^5|>6|<7|>42|^10|>10|>10|>10;"
         Call .DrawLine(.MarginLeft + ((5 + 6 + 7 + 42 + 10 + 10) / 100 * m_LWidth), dblStartY, .MarginLeft + ((5 + 6 + 7 + 42 + 10 + 10) / 100 * m_LWidth), .currentY)
         
      End If
      
      
   
      strFormat = "^18|<~82;"
      Call CalTable(mVSP, pCol, strFormat, "|" & Space(1), cellHeight)
      cellHeight = mVSP.TextHei + 100
         
      If Len(mRemark1) <> 0 Then
         blnPrintVoid = False
         strFormat = REMARK_FORMAT
         strPrint = "|||" & mRemark1 & ";"
         remarkHeight = 0
         Call CalTable(mVSP, pCol, strFormat, strPrint, remarkHeight)
         Do While (remarkHeight > cellHeight)
            mRemark1 = Mid(mRemark1, 1, Len(mRemark1) - 1)
            strPrint = "|||" & mRemark1 & ";"
            remarkHeight = 0
            Call CalTable(mVSP, pCol, strFormat, strPrint, remarkHeight)
         Loop
         Call mVSP.AddTable(strFormat, "", strPrint, pCol())
      End If

      If Len(mRemark2) <> 0 Then
         blnPrintVoid = False
         strFormat = REMARK_FORMAT
         strPrint = "|||" & mRemark2 & ";"
         remarkHeight = 0
         Call CalTable(mVSP, pCol, strFormat, strPrint, remarkHeight)
         Do While (remarkHeight > cellHeight)
            mRemark2 = Mid(mRemark2, 1, Len(mRemark2) - 1)
            strPrint = "|||" & mRemark2 & ";"
            remarkHeight = 0
            Call CalTable(mVSP, pCol, strFormat, strPrint, remarkHeight)
         Loop
         Call mVSP.AddTable(strFormat, "", strPrint, pCol())
      End If

      If Len(mRemark3) <> 0 Then
         blnPrintVoid = False
         strFormat = REMARK_FORMAT
         strPrint = "|||" & mRemark3 & ";"
         remarkHeight = 0
         Call CalTable(mVSP, pCol, strFormat, strPrint, remarkHeight)
         Do While (remarkHeight > cellHeight)
            mRemark3 = Mid(mRemark3, 1, Len(mRemark3) - 1)
            strPrint = "|||" & mRemark3 & ";"
            remarkHeight = 0
            Call CalTable(mVSP, pCol, strFormat, strPrint, remarkHeight)
         Loop
         Call mVSP.AddTable(strFormat, "", strPrint, pCol())
      End If

      If Len(mRemark4) <> 0 Then
         blnPrintVoid = False
         strFormat = REMARK_FORMAT
         strPrint = "|||" & mRemark4 & ";"
         remarkHeight = 0
         Call CalTable(mVSP, pCol, strFormat, strPrint, remarkHeight)
         Do While (remarkHeight > cellHeight)
            mRemark4 = Mid(mRemark4, 1, Len(mRemark4) - 1)
            strPrint = "|||" & mRemark4 & ";"
            remarkHeight = 0
            Call CalTable(mVSP, pCol, strFormat, strPrint, remarkHeight)
         Loop
         Call mVSP.AddTable(strFormat, "", strPrint, pCol())
      End If
                  
      If Len(mRemark5) <> 0 Then
         blnPrintVoid = False
         strFormat = REMARK_FORMAT
         strPrint = "|||" & mRemark5 & ";"
         remarkHeight = 0
         Call CalTable(mVSP, pCol, strFormat, strPrint, remarkHeight)
         Do While (remarkHeight > cellHeight)
            mRemark5 = Mid(mRemark5, 1, Len(mRemark5) - 1)
            strPrint = "|||" & mRemark5 & ";"
            remarkHeight = 0
            Call CalTable(mVSP, pCol, strFormat, strPrint, remarkHeight)
         Loop
         Call mVSP.AddTable(strFormat, "", strPrint, pCol())
      End If
      
      '=========================== เกณฑ์พิจารณา ==============================
      If mModulePrice <> "" Then
         strFormat = DETAIL_FORMAT
         strPrint = "|||" & "เกณฑ์การพิจารณา ใช้" & mModulePrice & "||||;"
         Call mVSP.AddTable(strFormat, "", strPrint, pCol())
         mVSP.TableBorder = tbAll
      End If
      '===================================================================
         
      If blnPrintVoid Then
         strFormat = DETAIL_FORMAT
         strPrint = "|||||||;"
         Call .AddTable(strFormat, "", strPrint, mCol)
      End If
      
      strFormat = DETAIL_FORMAT
      Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 2, dblStartY, .currentY)
      Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 3, dblStartY, .currentY)
'      Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 7, dblStartY, .currentY)
      
      dDetailRowHeight = 0
      strFormat = DETAIL_FORMAT
      strPrint = "|||||||;"
      
      Call CalTable(mVSP, mCol, strFormat, strPrint, dDetailRowHeight)
      Do While CheckNotExceedPage(mVSP, dDetailRowHeight + dblTextHeightTotalUnit + mTextHeight1 + mTextHeight2)
         Call .AddTable(strFormat, "", strPrint, mCol)
      Loop
      
      .TableBorder = tbBox
      
      strFormat = "^20|<80;"
      strPrint = "|รวมทั้งสิ้น  " & mTotalList & "  รายการ  จำนวน  " & lngTotalQuantity & "  หน่วย" & Space$(10) & "เป็นเงิน  " & mTotalAmount & "  บาท"
      Call .AddTable(strFormat, "", strPrint, mCol)
      
      .TableBorder = tbNone
       ' ========================== End Add Table =================================
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintTableDetail")
   Err.Raise gErrhandler.LastErrNo, "PrintTableDetail", gErrhandler.LastErrMsg
End Sub

Private Sub DrawLineStrikethrough(x1_1 As Double, x1_2 As Double, x2_1 As Double, x2_2 As Double, adjustY As Double)
On Error GoTo ErrHandle
   
   Dim intPenWidth As Integer
   
   With mVSP
      
      intPenWidth = .PenWidth
      .PenWidth = 10
      
      Select Case mReqType
         Case F101_REQ_TYPE_REC_PAY, F101_REQ_TYPE_STOCK
            Call .DrawLine(.MarginLeft + x1_1, .currentY - adjustY, .MarginLeft + x1_2, .currentY - adjustY)
            
         Case Else
            Call .DrawLine(.MarginLeft + x2_1, .currentY - adjustY, .MarginLeft + x2_2, .currentY - adjustY)
                       
      End Select
      
      .PenWidth = intPenWidth
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DrawLineStrikethrough")
   Err.Raise gErrhandler.LastErrNo, "DrawLineStrikethrough", gErrhandler.LastErrMsg
End Sub
