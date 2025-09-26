VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSR214"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME As String = "clsRptEMSR214"
Private Const C_REPORT_NO As String = "EMSR214"
Private WithEvents mvsp  As SVSP
Attribute mvsp.VB_VarHelpID = -1
Private mCArray As CgrdArray
Private mReportCondition As String
Private Const CONST_SERVICE_OPTION_ORG = "1"
Private Const CONST_SERVICE_OPTION_RENTER = "2"

' ตามศูนย์เครื่องจักรกล
Private Const C_1_COLUMN = 9
Private Const C_1_RENT_ORG_CODE = 0
Private Const C_1_RENT_ORG_NAME = 1
Private Const C_1_TOTAL_W = 2
Private Const C_1_TOTAL_M = 3
Private Const C_1_TOTAL_C = 4
Private Const C_1_TOTAL_V = 5
Private Const C_1_TOTAL_O = 6
Private Const C_1_TOTAL_S = 7
Private Const C_1_TOTAL_N = 8

' ตามผู้เช่า
Private Const C_2_COLUMN = 12
Private Const C_2_RENT_ID = 0
Private Const C_2_RENTER_CODE = 1
Private Const C_2_RENTER_NAME = 2
Private Const C_2_RENT_ORG_CODE = 3
Private Const C_2_RENT_ORG_NAME = 4
Private Const C_2_TOTAL_W = 5
Private Const C_2_TOTAL_M = 6
Private Const C_2_TOTAL_C = 7
Private Const C_2_TOTAL_V = 8
Private Const C_2_TOTAL_O = 9
Private Const C_2_TOTAL_S = 10
Private Const C_2_TOTAL_N = 11

Private Const C_TOTAL_W = 0
Private Const C_TOTAL_M = 1
Private Const C_TOTAL_C = 2
Private Const C_TOTAL_V = 3
Private Const C_TOTAL_O = 4
Private Const C_TOTAL_S = 5
Private Const C_TOTAL_N = 6

Private mCurrentIndex As Long
Private mTableHeaderY As Double

Private mBUDGET_YEAR As String
Private mORG_CODE_FROM As String
Private mORG_CODE_TO As String
Private mEQ_TYPE_CODE_FROM As String
Private mEQ_TYPE_CODE_TO As String
Private mEQ_GROUP_CODE_FROM As String
Private mEQ_GROUP_CODE_TO As String
Private mEQ_NUM_FROM As String
Private mEQ_NUM_TO As String
Private mYEAR_MONTH_FROM As String
Private mYEAR_MONTH_TO As String
Private mDOH_NO As String
Private mYear As String
Private mSERVICE_OPTION As String
Private mRENTER_TYPE As String
Private mRENTER_NAME As String
Private mDATA_TYPE As String
Private mDATA_TYPE_NAME As String

Private mREPORT_NAME As String
Private mREPORT_CODE As String

Private flaglastrec As Boolean
Private flgsave_pr_Head As Boolean
Private mOverleyY As Double

Public Property Let REPORT_NAME(pValue As String)
   mREPORT_NAME = pValue
End Property

Public Property Let REPORT_CODE(pValue As String)
   mREPORT_CODE = pValue
End Property

Public Property Let BUDGET_YEAR(pValue As String)
   mBUDGET_YEAR = pValue
End Property

Public Property Let ORG_CODE_FROM(pValue As String)
   mORG_CODE_FROM = pValue
End Property

Public Property Let ORG_CODE_TO(pValue As String)
   mORG_CODE_TO = pValue
End Property

Public Property Let EQ_TYPE_CODE_FROM(pValue As String)
   mEQ_TYPE_CODE_FROM = pValue
End Property

Public Property Let EQ_TYPE_CODE_TO(pValue As String)
   mEQ_TYPE_CODE_TO = pValue
End Property

Public Property Let EQ_GROUP_CODE_FROM(pValue As String)
   mEQ_GROUP_CODE_FROM = pValue
End Property

Public Property Let EQ_GROUP_CODE_TO(pValue As String)
   mEQ_GROUP_CODE_TO = pValue
End Property

Public Property Let EQ_NUM_FROM(pValue As String)
   mEQ_NUM_FROM = pValue
End Property

Public Property Let EQ_NUM_TO(pValue As String)
   mEQ_NUM_TO = pValue
End Property

Public Property Let YEAR_MONTH_FROM(pValue As String)
   mYEAR_MONTH_FROM = pValue
End Property

Public Property Let YEAR_MONTH_TO(pValue As String)
   mYEAR_MONTH_TO = pValue
End Property

Public Property Let DOH_NO(pValue As String)
   mDOH_NO = pValue
End Property

Public Property Let YEAR(pValue As String)
   mYear = pValue
End Property

Public Property Let SERVICE_OPTION(pValue As String)
   mSERVICE_OPTION = pValue
End Property

Public Property Let RENTER_TYPE(pValue As String)
   mRENTER_TYPE = pValue
End Property

Public Property Let RENTER_NAME(pValue As String)
   mRENTER_NAME = pValue
End Property

Public Property Let DATA_TYPE(pValue As String)
   mDATA_TYPE = pValue
End Property

Public Property Let DATA_TYPE_NAME(pValue As String)
   mDATA_TYPE_NAME = pValue
End Property

Private Sub cmdClose_Click()
   End
End Sub

Public Property Let LET_VSP(pValue As SVSP)
   Set mvsp = pValue
End Property

Private Sub PrintHeaderTable()
On Error GoTo errHandle
Dim blnFBold As Boolean
Dim lngFSize As Long
Dim tblBorder As TableBorderSettings
Dim lngstartY As Long
Dim sCaption As String
Dim sHeader As String
Dim lngLineSpacing As Long
Dim pcol() As Long
Dim pformat As String
Dim pData As String
Dim pCurY As Long
Dim i As Long
With mvsp

   lngFSize = .FontSize
   blnFBold = .FontBold
   tblBorder = .TableBorder
   lngstartY = .currentY
   
   .FontBold = G_FONTBOLDHEADER
   .FontName = G_FONTNAMEHEADER
     
   
   .TableBorder = tbColumns
   '.DrawLine .MarginLeft, .currentY + 30, .PageWidth - .MarginRight, .currentY + 30
   .DrawLine .MarginLeft, .currentY, .PageWidth - .MarginRight, .currentY
   
   pCurY = mvsp.currentY
   'Call DrawLineHorizonSpecial(mVSP, pcol, pformat, 1, 7)
   
   .FontSize = G_FONTSIZEHEADER
   
   Select Case mSERVICE_OPTION
      Case CONST_SERVICE_OPTION_ORG
         pformat = "^23|^12|^10.6|^10.6|^10.6|^10.6|^10.6|^12;"
'         pData = "สำนักทางหลวง / แขวง|รหัส W|รหัส M|รหัส C|รหัส V|รหัส O|รหัส S|รหัส N"
         pData = "สำนักทางหลวง / แขวง|รหัส W|รหัส M|รหัส C|รหัส V|รหัส O|รหัส S|รวม"
      Case CONST_SERVICE_OPTION_RENTER
         pformat = "^23|^21|^8|^8|^8|^8|^8|^8|^8;"
'         pData = "ผู้เช่า|สำนักทางหลวง / แขวง|รหัส W|รหัส M|รหัส C|รหัส V|รหัส O|รหัส S|รหัส N"
         pData = "ผู้เช่า|สำนักทางหลวง / แขวง|รหัส W|รหัส M|รหัส C|รหัส V|รหัส O|รหัส S|รวม"
   End Select
   
   
   Call .AddTable(pformat, "", pData, pcol)
   
   mTableHeaderY = .currentY
   
   .DrawLine .MarginLeft, pCurY, .MarginLeft, .currentY
   .DrawLine .PageWidth - .MarginRight, pCurY, .PageWidth - .MarginRight, .currentY
   .DrawLine .MarginLeft, .currentY, .PageWidth - .MarginRight, .currentY
   
   .FontSize = lngFSize
   .FontBold = blnFBold
   .TableBorder = tblBorder
End With


BEFORE_EXIT:
   Exit Sub
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeaderTable")
   Err.Raise gErrhandler.LastErrNo, "PrintHeaderTable", gErrhandler.LastErrMsg
End Sub

Private Sub Class_Initialize()
   Set mCArray = New CgrdArray
End Sub

Private Sub Class_Terminate()
   Set mCArray = Nothing
End Sub
Private Sub mVSP_EndPage()
On Error GoTo errHandle

   mvsp.CancelPrintFile = mvsp.SaveFile And Not flaglastrec
            
   Call PrintFooterGlobal(mvsp, C_REPORT_NO)
      
   mvsp.CancelPrintFile = False

BEFORE_EXIT:
   Exit Sub
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_EndPage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_EndPage", gErrhandler.LastErrMsg

End Sub

Private Sub mVSP_NewPage()
On Error GoTo errHandle
   Dim blnFBold As Boolean
   Dim lngFSize As Long
   Dim tblBorder As TableBorderSettings
   Dim strprint As String
   Dim strformat As String
   Dim mCol() As Long
   
   
'   lngFSize = mvsp.FontSize
'   blnFBold = mvsp.FontBold
'   tblBorder = mvsp.TableBorder
   
   mvsp.CancelPrintFile = mvsp.SaveFile And IIf(mvsp.CurrentPage > 1, True, False)
   
   mOverleyY = mvsp.currentY
   Select Case mSERVICE_OPTION
      Case CONST_SERVICE_OPTION_ORG
         Call modUtil.PrintHeaderGlobal(mvsp, mREPORT_NAME & " แยกตามศูนย์เครื่องจักรกล", gCurrBudgetEquipDesc & " ปีงบประมาณ " & mBUDGET_YEAR, GetServerUserDate(True))
      Case CONST_SERVICE_OPTION_RENTER
         Call modUtil.PrintHeaderGlobal(mvsp, mREPORT_NAME & " แยกตามผู้เช่า", gCurrBudgetEquipDesc & " ปีงบประมาณ " & mBUDGET_YEAR, GetServerUserDate(True))
   End Select
   
   If Len(mYEAR_MONTH_FROM) <> 0 And Len(mYEAR_MONTH_TO) <> 0 Then
'      mvsp.FontName = G_FONTNAMETOP
'      mvsp.FontSize = G_FONTSIZETOP
'      mvsp.FontBold = G_FONTBOLDTOP
'      mvsp.currentY = mvsp.currentY - 300
'      strformat = "^20|^60|^20;"
'      strprint = "|ตั้งแต่เดือน " & LongMonthTH(CLng(Right$(mYEAR_MONTH_FROM, 2))) & " " & Left$(mYEAR_MONTH_FROM, 4) & "  ถึง " & LongMonthTH(CLng(Right$(mYEAR_MONTH_TO, 2))) & " " & Left$(mYEAR_MONTH_TO, 4) & "|;"
'      Call mvsp.AddTable(strformat, "", strprint, mCol)
'      strprint = "ตั้งแต่เดือน " & LongMonthTH(CLng(Right$(mYEAR_MONTH_FROM, 2))) & " " & Left$(mYEAR_MONTH_FROM, 4) & "  ถึง " & LongMonthTH(CLng(Right$(mYEAR_MONTH_TO, 2))) & " " & Left$(mYEAR_MONTH_TO, 4)
'      Call modUtil.PrintHeaderGlobal(mvsp, strprint, "", "")
   ElseIf Len(mYEAR_MONTH_FROM) <> 0 Then
'      mvsp.FontName = G_FONTNAMETOP
'      mvsp.FontSize = G_FONTSIZETOP
'      mvsp.FontBold = G_FONTBOLDTOP
'      mvsp.currentY = mvsp.currentY - 300
'      strformat = "^20|^60|^20;"
'      strprint = "|เดือน " & LongMonthTH(CLng(Right$(mYEAR_MONTH_FROM, 2))) & " " & Left$(mYEAR_MONTH_FROM, 4) & "|;"
'      Call mvsp.AddTable(strformat, "", strprint, mCol)
'      strprint = "เดือน " & LongMonthTH(CLng(Right$(mYEAR_MONTH_FROM, 2))) & " " & Left$(mYEAR_MONTH_FROM, 4)
'      Call modUtil.PrintHeaderGlobal(mvsp, strprint, "", "")
   End If
   
'   mvsp.TableBorder = tbNone
'   mvsp.FontSize = 12
'   mvsp.FontBold = False
'   Call mvsp.AddTable_MAdj("100|;", mReportCondition & "|;", mCol, "0.95")
'   mvsp.TableBorder = tbAll

   
   Call PrintHeaderTable
   
   mvsp.CancelPrintFile = False
   
'   mvsp.FontSize = lngFSize
'   mvsp.FontBold = blnFBold
'   mvsp.TableBorder = tblBorder
   
BEFORE_EXIT:
   Exit Sub
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_NewPage")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function E2_RepEMSR214() As Boolean
On Error GoTo errHandle

   Dim lngSin As Long
   Dim lngSout As Long
   
   Dim lngRowCount As Long
   Dim lngColCount As Long
   
   Dim i As Long
   Dim pData() As String
   Dim strRetMsg As String
   Dim lngRetCode As Long
   Dim cls As clsPipeData
   Dim sumAllType As Double
   
   Dim blnHaveData As Boolean
   
   sumAllType = 0
   
   E2_RepEMSR214 = False
   
   lngSin = gSASc.SASDAlloc
   
   Select Case mSERVICE_OPTION
      Case CONST_SERVICE_OPTION_ORG
         Call mCArray.init(C_1_COLUMN)
      Case CONST_SERVICE_OPTION_RENTER
         Call mCArray.init(C_2_COLUMN)
   End Select
   
   With frmEMSS225
      
      blnHaveData = False
      mReportCondition = "เงื่อนไข : " 'ปีงบประมาณ " & mBUDGET_YEAR
      
      If .cboMonth(12).Text <> "" And .cboMonth(13).Text <> "" And .cboMonth(12).Text <> .cboMonth(13).Text Then
         blnHaveData = True
         mReportCondition = mReportCondition & "เดือน จาก " & .cboMonth(12).Text
         mReportCondition = mReportCondition & " ถึง " & .cboMonth(13).Text
      ElseIf .cboMonth(51).Text <> "" Then
         blnHaveData = True
         mReportCondition = mReportCondition & "เดือน " & .cboMonth(12).Text
      End If
         
      If .mskOrgCode(8).Text <> ClearMskEd(.mskOrgCode(8)) And .mskOrgCode(9).Text <> ClearMskEd(.mskOrgCode(9)) And .mskOrgCode(8).Text <> .mskOrgCode(9).Text Then
         mReportCondition = mReportCondition & IIf(blnHaveData, ", ", "")
         mReportCondition = mReportCondition & "ศูนย์เครื่องจักรกล จาก " & .mskOrgCode(8).Text & " "
         mReportCondition = mReportCondition & .txtOrgName(8).Text & " "
         mReportCondition = mReportCondition & " ถึง " & .mskOrgCode(9).Text & " "
         mReportCondition = mReportCondition & .txtOrgName(9).Text & " "
         blnHaveData = True
      ElseIf .mskOrgCode(8).Text <> ClearMskEd(.mskOrgCode(8)) Then
         mReportCondition = mReportCondition & IIf(blnHaveData, ", ", "")
         mReportCondition = mReportCondition & "ศูนย์เครื่องจักรกล " & .mskOrgCode(8).Text & " "
         mReportCondition = mReportCondition & .txtOrgName(8).Text & " "
         blnHaveData = True
      End If
      
      If .txtEqTypeCode(17).Text <> "" And .txtEqTypeCode(18).Text <> "" And .txtEqTypeCode(17).Text <> .txtEqTypeCode(18).Text Then
         mReportCondition = mReportCondition & IIf(blnHaveData, ", ", "")
         mReportCondition = mReportCondition & "รหัสเครื่องจักรกล จาก " & .txtEqTypeCode(17).Text & " "
         mReportCondition = mReportCondition & .txtEqTypeName(17).Text & " "
         mReportCondition = mReportCondition & " ถึง " & .txtEqTypeCode(18).Text & " "
         mReportCondition = mReportCondition & .txtEqTypeName(18).Text & " "
         blnHaveData = True
      ElseIf .txtEqTypeCode(17).Text <> "" Then
         mReportCondition = mReportCondition & IIf(blnHaveData, ", ", "")
         mReportCondition = mReportCondition & "รหัสเครื่องจักรกล " & .txtEqTypeCode(17).Text & " "
         mReportCondition = mReportCondition & .txtEqTypeName(17).Text & " "
         blnHaveData = True
      End If
      
      If .txtEqGroupCode(6).Text <> "" And .txtEqGroupCode(7).Text <> "" And .txtEqGroupCode(6).Text <> .txtEqGroupCode(7).Text Then
         mReportCondition = mReportCondition & IIf(blnHaveData, ", ", "")
         mReportCondition = mReportCondition & "กลุ่มเครื่องจักรกล จาก " & .txtEqGroupCode(6).Text & " "
         mReportCondition = mReportCondition & .txtEqGroupName(6).Text & " "
         mReportCondition = mReportCondition & " ถึง " & .txtEqGroupCode(7).Text & " "
         mReportCondition = mReportCondition & .txtEqGroupName(7).Text & " "
         blnHaveData = True
      ElseIf .txtEqTypeCode(6).Text <> "" Then
         mReportCondition = mReportCondition & IIf(blnHaveData, ", ", "")
         mReportCondition = mReportCondition & "กลุ่มเครื่องจักรกล " & .txtEqGroupCode(6).Text & " "
         mReportCondition = mReportCondition & .txtEqGroupName(6).Text & " "
         blnHaveData = True
      End If
      
      If .txtEqNum(3).Text <> "" And .txtEqNum(4).Text <> "" And .txtEqNum(3).Text <> .txtEqNum(4).Text Then
         mReportCondition = mReportCondition & IIf(blnHaveData, ", ", "")
         mReportCondition = mReportCondition & "Running Number จาก " & .txtEqNum(3).Text & " "
         mReportCondition = mReportCondition & " ถึง " & .txtEqNum(4).Text & " "
         blnHaveData = True
      ElseIf .txtEqNum(1).Text <> "" Then
         mReportCondition = mReportCondition & IIf(blnHaveData, ", ", "")
         mReportCondition = mReportCondition & "Running Number  " & .txtEqNum(3).Text & " "
         blnHaveData = True
      End If
      
      If .mskDohNo(2).Text <> ClearMskEd(.mskDohNo(2)) Then
         mReportCondition = mReportCondition & IIf(blnHaveData, ", ", "")
         mReportCondition = mReportCondition & "หมายเลขเครื่องจักรกล " & .mskDohNo(2).Text
         blnHaveData = True
      End If
      
      If .txtYearR214.Text <> "" Then
         mReportCondition = mReportCondition & IIf(blnHaveData, ", ", "")
         mReportCondition = mReportCondition & "ปี ค.ศ. ที่ผลิต " & .txtYearR214.Text
      End If
      
      If frmEMSS225.optServiceOption(0).value Then
         mReportCondition = mReportCondition & IIf(blnHaveData, ", ", "")
         mReportCondition = mReportCondition & "แสดงรายงานตาม ศูนย์เครื่องจักรกล "
      ElseIf frmEMSS225.optServiceOption(1).value Then
         mReportCondition = mReportCondition & IIf(blnHaveData, ", ", "")
         mReportCondition = mReportCondition & "แสดงรายงานตาม ผู้เช่า "
         If frmEMSS225.cboRenterType(0).Text <> "" Then
            mReportCondition = mReportCondition & ", ประเภทผู้เช่า " & frmEMSS225.cboRenterType(0).Text
         End If
         
         If Trim$(frmEMSS225.txtRenterName(0).Text) <> "" Then
            mReportCondition = mReportCondition & ", ชื่อผู้เช่า " & frmEMSS225.txtRenterName(0).Text
         End If
      End If
      mReportCondition = mReportCondition & ", " & mDATA_TYPE_NAME
   End With
   
   mCArray.Clear
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   'input Data
   If Not SASDAddVar(gSASc, lngSin, "SERVICE_OPTION", mSERVICE_OPTION) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "SERVICE_OPTION2", "2") Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_YEAR", mBUDGET_YEAR) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "ORG_CODE_FR", mORG_CODE_FROM) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "ORG_CODE_TO", mORG_CODE_TO) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "YEAR_MONTH_FR", mYEAR_MONTH_FROM) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "YEAR_MONTH_TO", mYEAR_MONTH_TO) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "EQ_TYPE_CODE_FR", mEQ_TYPE_CODE_FROM) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "EQ_TYPE_CODE_TO", mEQ_TYPE_CODE_TO) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "RENT_GROUP_CODE_FR", mEQ_GROUP_CODE_FROM) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "RENT_GROUP_CODE_TO", mEQ_GROUP_CODE_TO) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "EQ_NUM_FR", mEQ_NUM_FROM) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "EQ_NUM_TO", mEQ_NUM_TO) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "DOH_NO", mDOH_NO) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "EQ_YYYY", mYear) Then
      GoTo BEFORE_EXIT
   End If
   If mSERVICE_OPTION = CONST_SERVICE_OPTION_RENTER Then
      If Not SASDAddVar(gSASc, lngSin, "RENTER_TYPE", mRENTER_TYPE) Then
         GoTo BEFORE_EXIT
      End If
      If Not SASDAddVar(gSASc, lngSin, "RENTER_NAME", mRENTER_NAME) Then
         GoTo BEFORE_EXIT
      End If
   End If
   If Not SASDAddVar(gSASc, lngSin, "DATA_TYPE", mDATA_TYPE) Then
      GoTo BEFORE_EXIT
   End If
 
   ' Change Call E2_RepEMSR214 to E2_RepEMSR202 ตาม CR 5/5/2560
   If Not CallService(gSASc, "E2_RepEMSR202", lngSin, lngSout, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_Get(gSASc, lngSout, lngRetCode, strRetMsg) Then
      GoTo BEFORE_EXIT
   End If
   
   lngRowCount = val(gSASc.SASDGetValue(lngSout, "ROW_COUNT"))
   Set cls = New clsPipeData
   
   With cls
      Select Case mSERVICE_OPTION
         Case CONST_SERVICE_OPTION_ORG
            ReDim pData(C_1_COLUMN) As String
            
            If Not .init(gSASc, ColumnPipe, lngRowCount, C_1_COLUMN, lngSout) Then
               GoTo BEFORE_EXIT
            End If
            
            Call .SetValue(C_1_RENT_ORG_CODE, "F_ORG_CODE")
            Call .SetValue(C_1_RENT_ORG_NAME, "F_ORG_NAME")
            Call .SetValue(C_1_TOTAL_W, "TOT_AMOUNT_W")
            Call .SetValue(C_1_TOTAL_M, "TOT_AMOUNT_M")
            Call .SetValue(C_1_TOTAL_C, "TOT_AMOUNT_C")
            Call .SetValue(C_1_TOTAL_V, "TOT_AMOUNT_V")
            Call .SetValue(C_1_TOTAL_O, "TOT_AMOUNT_O")
            Call .SetValue(C_1_TOTAL_S, "TOT_AMOUNT_S")
            Call .SetValue(C_1_TOTAL_N, "TOT_AMOUNT_N")

            For i = 1 To lngRowCount
               pData(C_1_RENT_ORG_CODE) = .GetValue(C_1_RENT_ORG_CODE)
               pData(C_1_RENT_ORG_NAME) = .GetValue(C_1_RENT_ORG_NAME)
               pData(C_1_TOTAL_W) = Format_Number(.GetValue(C_1_TOTAL_W))
               pData(C_1_TOTAL_M) = Format_Number(.GetValue(C_1_TOTAL_M))
               pData(C_1_TOTAL_C) = Format_Number(.GetValue(C_1_TOTAL_C))
               pData(C_1_TOTAL_V) = Format_Number(.GetValue(C_1_TOTAL_V))
               pData(C_1_TOTAL_O) = Format_Number(.GetValue(C_1_TOTAL_O))
               pData(C_1_TOTAL_S) = Format_Number(.GetValue(C_1_TOTAL_S))
               
               sumAllType = val(UnFormat_Number(pData(C_1_TOTAL_W))) + _
                            val(UnFormat_Number(pData(C_1_TOTAL_M))) + _
                            val(UnFormat_Number(pData(C_1_TOTAL_C))) + _
                            val(UnFormat_Number(pData(C_1_TOTAL_V))) + _
                            val(UnFormat_Number(pData(C_1_TOTAL_O))) + _
                            val(UnFormat_Number(pData(C_1_TOTAL_S)))
               
'               pData(C_1_TOTAL_N) = Format_Number(.GetValue(C_1_TOTAL_N))
               pData(C_1_TOTAL_N) = FormatNumber(sumAllType)
               
               Call mCArray.Add(pData)
            Next i
            
         Case CONST_SERVICE_OPTION_RENTER
            ReDim pData(C_2_COLUMN) As String
            
            If Not .init(gSASc, ColumnPipe, lngRowCount, C_2_COLUMN, lngSout) Then
               GoTo BEFORE_EXIT
            End If
            
            'Call .SetValue(C_2_RENT_ID, "RENT_ID")
            Call .SetValue(C_2_RENTER_CODE, "RENTER_CODE")
            Call .SetValue(C_2_RENTER_NAME, "RENTER_NAME")
            Call .SetValue(C_2_RENT_ORG_CODE, "F_ORG_CODE")
            Call .SetValue(C_2_RENT_ORG_NAME, "F_ORG_NAME")
            Call .SetValue(C_2_TOTAL_W, "TOT_AMOUNT_W")
            Call .SetValue(C_2_TOTAL_M, "TOT_AMOUNT_M")
            Call .SetValue(C_2_TOTAL_C, "TOT_AMOUNT_C")
            Call .SetValue(C_2_TOTAL_V, "TOT_AMOUNT_V")
            Call .SetValue(C_2_TOTAL_O, "TOT_AMOUNT_O")
            Call .SetValue(C_2_TOTAL_S, "TOT_AMOUNT_S")
            Call .SetValue(C_2_TOTAL_N, "TOT_AMOUNT_N")
            
            For i = 1 To lngRowCount
               'pData(C_2_RENT_ID) = .GetValue(C_2_RENT_ID)
               pData(C_2_RENTER_CODE) = .GetValue(C_2_RENTER_CODE)
               pData(C_2_RENTER_NAME) = .GetValue(C_2_RENTER_NAME)
               pData(C_2_RENT_ORG_CODE) = .GetValue(C_2_RENT_ORG_CODE)
               pData(C_2_RENT_ORG_NAME) = .GetValue(C_2_RENT_ORG_NAME)
               pData(C_2_TOTAL_W) = Format_Number(.GetValue(C_2_TOTAL_W))
               pData(C_2_TOTAL_M) = Format_Number(.GetValue(C_2_TOTAL_M))
               pData(C_2_TOTAL_C) = Format_Number(.GetValue(C_2_TOTAL_C))
               pData(C_2_TOTAL_V) = Format_Number(.GetValue(C_2_TOTAL_V))
               pData(C_2_TOTAL_O) = Format_Number(.GetValue(C_2_TOTAL_O))
               pData(C_2_TOTAL_S) = Format_Number(.GetValue(C_2_TOTAL_S))
               
               
               sumAllType = val(UnFormat_Number(pData(C_2_TOTAL_W))) + _
                            val(UnFormat_Number(pData(C_2_TOTAL_M))) + _
                            val(UnFormat_Number(pData(C_2_TOTAL_C))) + _
                            val(UnFormat_Number(pData(C_2_TOTAL_V))) + _
                            val(UnFormat_Number(pData(C_2_TOTAL_O))) + _
                            val(UnFormat_Number(pData(C_2_TOTAL_S)))
               
               
'               pData(C_2_TOTAL_N) = Format_Number(.GetValue(C_2_TOTAL_N))
               pData(C_2_TOTAL_N) = FormatNumber(sumAllType)
               Call mCArray.Add(pData)
            Next i
            
      End Select
   End With
   
   E2_RepEMSR214 = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
errHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "E2_RepEMSR214")
   Err.Raise gErrhandler.LastErrNo, "E2_RepEMSR214", gErrhandler.LastErrMsg
End Function

Private Function RentTypeCode2Name(pCode As String) As String
   
   Select Case pCode
      Case "A"
         RentTypeCode2Name = "รายปี"
      Case "M"
         RentTypeCode2Name = "รายเดือน"
      Case "D"
         RentTypeCode2Name = "รายวัน"
      Case "H"
         RentTypeCode2Name = "รายชั่วโมง"
   End Select
End Function

Public Function PrintReport() As Boolean
On Error GoTo errHandle
   Dim i As Long
   Dim iPage As Integer
   Dim mLastY As Long
   Dim strformat As String
   Dim strprint As String
   Dim mCol() As Long
   Dim recordCount As Long
   Dim sumData(C_TOTAL_W To C_TOTAL_N) As Double
   Dim sumAllData(C_TOTAL_W To C_TOTAL_N) As Double
   Dim mTextHeight As Double
   
   PrintReport = False
   
   
   
   Call E2_RepEMSR214
   
   With mvsp
      Select Case mSERVICE_OPTION
         Case CONST_SERVICE_OPTION_ORG
            .Orientation = orPortrait
         Case CONST_SERVICE_OPTION_RENTER
            .Orientation = orLandscape
      End Select
      .MarginLeft = G_MARGINLEFT
      .MarginRight = G_MARGINRIGHT
      .MarginBottom = G_MARGINBOTTOM
      .MarginTop = G_MARGINTOP

      .StartDoc
      
      flaglastrec = False
      
      .FontSize = G_FONTSIZEDETAIL
      .FontBold = G_FONTBOLDDETAIL
            
      sumData(C_TOTAL_W) = 0
      sumData(C_TOTAL_M) = 0
      sumData(C_TOTAL_C) = 0
      sumData(C_TOTAL_V) = 0
      sumData(C_TOTAL_O) = 0
      sumData(C_TOTAL_S) = 0
      sumData(C_TOTAL_N) = 0
      
      sumAllData(C_TOTAL_W) = 0
      sumAllData(C_TOTAL_M) = 0
      sumAllData(C_TOTAL_C) = 0
      sumAllData(C_TOTAL_V) = 0
      sumAllData(C_TOTAL_O) = 0
      sumAllData(C_TOTAL_S) = 0
      sumAllData(C_TOTAL_N) = 0
      
      Select Case mSERVICE_OPTION
         'ตามศูนย์เครื่องจักรกล
         Case CONST_SERVICE_OPTION_ORG
            
            For i = 1 To mCArray.ItemCount
               .TableBorder = tbBoxColumns
               strformat = "<23|>12|>10.6|>10.6|>10.6|>10.6|>10.6|>12;"
               strprint = mCArray(i, C_1_RENT_ORG_NAME) & "|" _
                           & mCArray(i, C_1_TOTAL_W) & "|" _
                           & mCArray(i, C_1_TOTAL_M) & "|" _
                           & mCArray(i, C_1_TOTAL_C) & "|" _
                           & mCArray(i, C_1_TOTAL_V) & "|" _
                           & mCArray(i, C_1_TOTAL_O) & "|" _
                           & mCArray(i, C_1_TOTAL_S) & "|" _
                           & mCArray(i, C_1_TOTAL_N) & ";"
               Call mvsp.AddTable_MAdj(strformat, strprint, mCol(), "0|0.9|0.9|0.9|0.9|0.9|0.9|0.9")
'               Call .AddTable(strformat, "", strprint, mCol)
               
               sumData(C_TOTAL_W) = sumData(C_TOTAL_W) + CDbl(mCArray(i, C_1_TOTAL_W))
               sumData(C_TOTAL_M) = sumData(C_TOTAL_M) + CDbl(mCArray(i, C_1_TOTAL_M))
               sumData(C_TOTAL_C) = sumData(C_TOTAL_C) + CDbl(mCArray(i, C_1_TOTAL_C))
               sumData(C_TOTAL_V) = sumData(C_TOTAL_V) + CDbl(mCArray(i, C_1_TOTAL_V))
               sumData(C_TOTAL_O) = sumData(C_TOTAL_O) + CDbl(mCArray(i, C_1_TOTAL_O))
               sumData(C_TOTAL_S) = sumData(C_TOTAL_S) + CDbl(mCArray(i, C_1_TOTAL_S))
               sumData(C_TOTAL_N) = sumData(C_TOTAL_N) + CDbl(mCArray(i, C_1_TOTAL_N))
            Next i
            
            strformat = ">23|>12|>10.6|>10.6|>10.6|>10.6|>10.6|>12;"
            strprint = "รวมทั้งสิ้น|" _
                           & Format_Number(sumData(C_TOTAL_W)) & "|" _
                           & Format_Number(sumData(C_TOTAL_M)) & "|" _
                           & Format_Number(sumData(C_TOTAL_C)) & "|" _
                           & Format_Number(sumData(C_TOTAL_V)) & "|" _
                           & Format_Number(sumData(C_TOTAL_O)) & "|" _
                           & Format_Number(sumData(C_TOTAL_S)) & "|" _
                           & Format_Number(sumData(C_TOTAL_N)) & ";"
            .FontBold = True
            Call mvsp.AddTable_MAdj(strformat, strprint, mCol(), "0|0.9|0.9|0.9|0.9|0.9|0.9|0.95")
'            Call .AddTable(strFormat, "", strprint, mCol)
         
         'ตามผู้เช่า
         Case CONST_SERVICE_OPTION_RENTER
         
            For i = 1 To mCArray.ItemCount
               .TableBorder = tbBoxColumns
               strformat = "<!23|<!21|>!8|>!8|>!8|>!8|>!8|>!8|>!8;"
               
               If mCArray(i - 1, C_2_RENTER_NAME) = mCArray(i, C_2_RENTER_NAME) Then
                  strprint = "|"
               Else
                  strprint = mCArray(i, C_2_RENTER_NAME) & "|"
               End If
            
               strprint = strprint & mCArray(i, C_2_RENT_ORG_NAME) & "|" _
                           & mCArray(i, C_2_TOTAL_W) & "|" _
                           & mCArray(i, C_2_TOTAL_M) & "|" _
                           & mCArray(i, C_2_TOTAL_C) & "|" _
                           & mCArray(i, C_2_TOTAL_V) & "|" _
                           & mCArray(i, C_2_TOTAL_O) & "|" _
                           & mCArray(i, C_2_TOTAL_S) & "|" _
                           & mCArray(i, C_2_TOTAL_N) & ";"
                           
               mTextHeight = 0
               Call CalTable(mvsp, mCol, strformat, strprint, mTextHeight)
               If .currentY + mTextHeight > .PageHeight - .MarginBottom Then
                  Call .DrawLine(.MarginLeft, mTableHeaderY, .MarginLeft, .currentY)
               End If
               
               Call .AddTable(strformat, "", strprint, mCol)
               Call DrawLineHorizonSpecial(mvsp, mCol, strformat, 2, 8)
               
               sumData(C_TOTAL_W) = sumData(C_TOTAL_W) + CDbl(mCArray(i, C_2_TOTAL_W))
               sumData(C_TOTAL_M) = sumData(C_TOTAL_M) + CDbl(mCArray(i, C_2_TOTAL_M))
               sumData(C_TOTAL_C) = sumData(C_TOTAL_C) + CDbl(mCArray(i, C_2_TOTAL_C))
               sumData(C_TOTAL_V) = sumData(C_TOTAL_V) + CDbl(mCArray(i, C_2_TOTAL_V))
               sumData(C_TOTAL_O) = sumData(C_TOTAL_O) + CDbl(mCArray(i, C_2_TOTAL_O))
               sumData(C_TOTAL_S) = sumData(C_TOTAL_S) + CDbl(mCArray(i, C_2_TOTAL_S))
               sumData(C_TOTAL_N) = sumData(C_TOTAL_N) + CDbl(mCArray(i, C_2_TOTAL_N))
               
               If mCArray(i, C_2_RENTER_NAME) <> mCArray(i + 1, C_2_RENTER_NAME) Then
                  strformat = "<!23|>!21|>!8|>!8|>!8|>!8|>!8|>!8|>!8;"
                  strprint = "|รวมผู้เช่า : " & mCArray(i, C_2_RENTER_NAME) & "|" _
                                 & Format_Number(sumData(C_TOTAL_W)) & "|" _
                                 & Format_Number(sumData(C_TOTAL_M)) & "|" _
                                 & Format_Number(sumData(C_TOTAL_C)) & "|" _
                                 & Format_Number(sumData(C_TOTAL_V)) & "|" _
                                 & Format_Number(sumData(C_TOTAL_O)) & "|" _
                                 & Format_Number(sumData(C_TOTAL_S)) & "|" _
                                 & Format_Number(sumData(C_TOTAL_N)) & ";"
                  
                  mTextHeight = 0
                  Call CalTable(mvsp, mCol, strformat, strprint, mTextHeight)
                  If .currentY + mTextHeight > .PageHeight - .MarginBottom Then
                     Call .DrawLine(.MarginLeft, mTableHeaderY, .MarginLeft, .currentY)
                  End If
                  
                  Call .AddTable(strformat, "", strprint, mCol)
                  Call DrawLineHorizonSpecial(mvsp, mCol, strformat, 1, 8)
                  
                  sumAllData(C_TOTAL_W) = sumAllData(C_TOTAL_W) + sumData(C_TOTAL_W)
                  sumAllData(C_TOTAL_M) = sumAllData(C_TOTAL_M) + sumData(C_TOTAL_M)
                  sumAllData(C_TOTAL_C) = sumAllData(C_TOTAL_C) + sumData(C_TOTAL_C)
                  sumAllData(C_TOTAL_V) = sumAllData(C_TOTAL_V) + sumData(C_TOTAL_V)
                  sumAllData(C_TOTAL_O) = sumAllData(C_TOTAL_O) + sumData(C_TOTAL_O)
                  sumAllData(C_TOTAL_S) = sumAllData(C_TOTAL_S) + sumData(C_TOTAL_S)
                  sumAllData(C_TOTAL_N) = sumAllData(C_TOTAL_N) + sumData(C_TOTAL_N)
                  
                  sumData(C_TOTAL_W) = 0
                  sumData(C_TOTAL_M) = 0
                  sumData(C_TOTAL_C) = 0
                  sumData(C_TOTAL_V) = 0
                  sumData(C_TOTAL_O) = 0
                  sumData(C_TOTAL_S) = 0
                  sumData(C_TOTAL_N) = 0
                  
               End If
               
            Next i
            
            strformat = "<23|>21|>8|>8|>8|>8|>8|>8|>8;"
            strprint = "|รวมทั้งสิ้น|" _
                           & Format_Number(sumAllData(C_TOTAL_W)) & "|" _
                           & Format_Number(sumAllData(C_TOTAL_M)) & "|" _
                           & Format_Number(sumAllData(C_TOTAL_C)) & "|" _
                           & Format_Number(sumAllData(C_TOTAL_V)) & "|" _
                           & Format_Number(sumAllData(C_TOTAL_O)) & "|" _
                           & Format_Number(sumAllData(C_TOTAL_S)) & "|" _
                           & Format_Number(sumAllData(C_TOTAL_N)) & ";"
            
            mTextHeight = 0
            Call CalTable(mvsp, mCol, strformat, strprint, mTextHeight)
            If .currentY + mTextHeight > .PageHeight - .MarginBottom Then
               Call .DrawLine(.MarginLeft, mTableHeaderY, .MarginLeft, .currentY)
            End If
            .FontBold = True
            Call mvsp.AddTable_MAdj(strformat, strprint, mCol(), "0|0|0.9|0.9|0.9|0.9|0.9|0.9|0.9")
'            Call .AddTable(strformat, "", strprint, mCol)
            Call DrawLineHorizonSpecial(mvsp, mCol, strformat, 1, 8)
            Call .DrawLine(.MarginLeft, mTableHeaderY, .MarginLeft, .currentY)
      End Select
      
      
      .TableBorder = tbNone
      
      flaglastrec = True
      
'      For iPage = 1 To .PageCount
'         .StartOverlay iPage
'         .currentY = G_PAGING_REPORT_LANDSCAPE_Y
'         .currentX = G_PAGING_REPORT_LANDSCAPE_X
'         .FontName = G_FONTNAMEPAGEDATE
'         .FontSize = G_FONTSIZEPAGEDATE
'         .FontBold = G_FONTBOLDPAGEDATE
'         .Text = "หน้าที่ " & iPage & "/" & .PageCount
'         .EndOverlay
'      Next iPage
      
      .EndDoc
      Call modUtil.PrintOverlayPageNo(mvsp, , mOverleyY)
   End With
   
   PrintReport = True
   
BEFORE_EXIT:
   Exit Function
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintReport")
   Err.Raise gErrhandler.LastErrNo, "PrintReport", gErrhandler.LastErrMsg
End Function
