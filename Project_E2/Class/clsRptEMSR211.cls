VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSR211"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME As String = "clsRptEMSR211"
Private Const C_REPORT_NO As String = "EMSR211"
Private WithEvents mVSP  As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mParam As clsParameter
Private mReportCondition As String

Private Const C_ORIENTATION = orLandscape

Private Const C2_ORG_ID = 0
Private Const C2_ORG_CODE = 1
Private Const C2_ORG_NAME = 2

Private Const C_ORG_ID = 0
Private Const C_F_ORG_CODE = 1
Private Const C_DOH_NO = 2
Private Const C_YEAR_MONTH = 3
Private Const C_TOT_OIL_AMOUNT = 4

Private mCurrentOrg As Long

Private mBUDGET_EQUIP_TYPE As String
Private mORG_CODE_FROM As String
Private mORG_CODE_TO As String
Private mBUDGET_YEAR As String
Private mYEAR_MONTH_FR As String
Private mYEAR_MONTH_TO As String
Private mEQ_TYPE_CODE_FR As String
Private mEQ_TYPE_CODE_TO As String
Private mRENT_GROUP_CODE_FR As String
Private mRENT_GROUP_CODE_TO As String
Private mEQ_NUM_FR As String
Private mEQ_NUM_TO As String
Private mDOH_NO As String
Private mEQ_YYYY As String


Private REPORT_NAME As String
Dim flaglastrec As Boolean
Dim flgsave_pr_Head As Boolean
Private mOverleyY As Double

Public Property Let LET_REPORT_NAME(pValue As String)
   REPORT_NAME = pValue
End Property

Public Property Let BUDGET_EQUIP_TYPE(pValue As String)
   mBUDGET_EQUIP_TYPE = pValue
End Property

Public Property Let ORG_CODE_FROM(pValue As String)
   mORG_CODE_FROM = pValue
End Property

Public Property Let ORG_CODE_TO(pValue As String)
   mORG_CODE_TO = pValue
End Property

Public Property Let BUDGET_YEAR(pValue As String)
   mBUDGET_YEAR = pValue
End Property

Public Property Let YEAR_MONTH_FR(pValue As String)
   mYEAR_MONTH_FR = pValue
End Property

Public Property Let YEAR_MONTH_TO(pValue As String)
   mYEAR_MONTH_TO = pValue
End Property

Public Property Let EQ_TYPE_CODE_FR(pValue As String)
   mEQ_TYPE_CODE_FR = pValue
End Property

Public Property Let EQ_TYPE_CODE_TO(pValue As String)
   mEQ_TYPE_CODE_TO = pValue
End Property

Public Property Let RENT_GROUP_CODE_FR(pValue As String)
   mRENT_GROUP_CODE_FR = pValue
End Property

Public Property Let RENT_GROUP_CODE_TO(pValue As String)
   mRENT_GROUP_CODE_TO = pValue
End Property

Public Property Let EQ_NUM_FR(pValue As String)
   mEQ_NUM_FR = pValue
End Property

Public Property Let EQ_NUM_TO(pValue As String)
   mEQ_NUM_TO = pValue
End Property

Public Property Let DOH_NO(pValue As String)
   mDOH_NO = pValue
End Property

Public Property Let EQ_YYYY(pValue As String)
   mEQ_YYYY = pValue
End Property

Private Sub cmdClose_Click()
   End
End Sub

Public Property Let LET_VSP(pValue As SVSP)
   Set mVSP = pValue
End Property

Private Sub PrintHeaderTable()
On Error GoTo ErrHandle
Dim blnFBold As Boolean
Dim lngFSize As Long
Dim tblBorder As TableBorderSettings
Dim sCaption As String
Dim sHeader As String
Dim lngstartY As Long
Dim lngLineSpacing As Long
Dim pCol() As Long
Dim pformat As String
Dim pData As String
Dim pCurY As Long
Dim i As Long
With mVSP

   lngFSize = .FontSize
   blnFBold = .FontBold
   tblBorder = .TableBorder
   lngstartY = .currentY
   
'   .FontBold = G_FONTBOLDHEADER
'   .FontName = G_FONTNAMEHEADER
'   .FontSize = 12
'   .FontBold = True
       
'   .TableBorder = tbNone
   
   'Call .AddTable("^5|^90|^5;", "", "|" & REPORT_NAME & " (ตุลาคม " & mBUDGET_YEAR - 1 & "- กันยายน " & mBUDGET_YEAR & ")|;", pcol)
   'Call .AddTable("^5|^90|^5;", "", "|" & gCurrBudgetEquipDesc & " " & mParam.GetValuesByName("ORG_NAME[" & mCurrentOrg - 1 & "]") & "|;", pcol)
     
   pformat = "^18|^6|^7|^6|^6|^6|^6|^6|^7|^6|^6|^6|^6|^8;"
   pCurY = mVSP.currentY
   .TableBorder = tbColumns
   .DrawLine .MarginLeft, .currentY, .PageWidth - .MarginRight, .currentY
   
   
   .FontSize = 10
   pData = "หมายเลขเครื่องจักรกล"
   For i = 10 To 12
      pData = pData & "|" & LongMonthTH(i) & " " & val(Right$(mBUDGET_YEAR, 2)) - 1
   Next i
   For i = 1 To 9
      pData = pData & "|" & LongMonthTH(i) & " " & val(Right$(mBUDGET_YEAR, 2))
   Next i
   pData = pData & "|รวมจำนวนลิตร;"
   
   Call .AddExportCol("ศูนย์เครื่องจักรกล")
   Call .AddTable(pformat, "", pData, pCol)
   For i = 1 To 15
      Call DrawLineVerticalSpecial(mVSP, pCol, pformat, i, CDbl(pCurY), .currentY)
   Next i
  ' .DrawLine .MarginLeft, pCurY, .MarginLeft, .currentY
   .DrawLine .PageWidth - .MarginRight, pCurY, .PageWidth - .MarginRight, .currentY
   .DrawLine .MarginLeft, .currentY, .PageWidth - .MarginRight, .currentY
   
   .FontSize = lngFSize
   .FontBold = blnFBold
   .TableBorder = tblBorder
   
End With


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeaderTable")
   Err.Raise gErrhandler.LastErrNo, "PrintHeaderTable", gErrhandler.LastErrMsg
End Sub

Private Sub Class_Initialize()
   Set mParam = New clsParameter
End Sub

Private Sub Class_Terminate()
   Set mParam = Nothing
End Sub
Private Sub mVSP_EndPage()
On Error GoTo ErrHandle
   
   mVSP.CancelPrintFile = mVSP.SaveFile And Not flaglastrec
        
   Call PrintFooterGlobal(mVSP, C_REPORT_NO)
   
   mVSP.CancelPrintFile = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_EndPage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_EndPage", gErrhandler.LastErrMsg

End Sub

Private Sub mVSP_NewPage()
On Error GoTo ErrHandle
   
   mVSP.CancelPrintFile = mVSP.SaveFile And IIf(mVSP.CurrentPage > 1, True, False)
   
   Dim pCol() As Long
   mOverleyY = mVSP.currentY
   
   mVSP.ForceExportData = False
   Call modUtil.PrintHeaderGlobal(mVSP, REPORT_NAME & vbCrLf & " (ตุลาคม " & mBUDGET_YEAR - 1 & "- กันยายน " & mBUDGET_YEAR & ")", gCurrBudgetEquipDesc & " " & Format_Org(mParam.GetValuesByName("ORG_CODE[" & mCurrentOrg - 1 & "]")) & "  " & mParam.GetValuesByName("ORG_NAME[" & mCurrentOrg - 1 & "]"), GetServerUserDate(True), , , , "<25|^50|>25;")
   mVSP.ForceExportData = True
   
   mVSP.ForcePrintData = False
   Call mVSP.AddTable("^100|;", "", REPORT_NAME & "|;", pCol())
   Call mVSP.AddTable("^100|;", "", "(ตุลาคม " & mBUDGET_YEAR - 1 & "- กันยายน " & mBUDGET_YEAR & ")|;", pCol())
   Call mVSP.AddTable("^100|;", "", gCurrBudgetEquipDesc & "|;", pCol())
   mVSP.ForcePrintData = True
   
   mVSP.TableBorder = tbNone
   Call mVSP.AddTable_MAdj("100|;", mReportCondition & "|;", pCol, "0.95")
   mVSP.TableBorder = tbAll

   Call PrintHeaderTable

   mVSP.CancelPrintFile = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_NewPage")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function E2_RepEMSR211() As Boolean
On Error GoTo ErrHandle
Dim pSASDIN As Long
Dim pSASDOUT As Long
Dim sData As String
Dim sOutput As String
Dim sRow As Long
Dim i As Long
Dim pData() As String
Dim pMsg As String
Dim oldOrg As String
Dim oldDOH As String
Dim count As Long
Dim pFormatMachine As String
Dim pYearMonthFr As String
Dim pYearMonthTo As String
   E2_RepEMSR211 = False
   
   If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then
      pFormatMachine = gConstMachineFormat9
   Else
      pFormatMachine = gConstMachineFormat8
   End If

   With frmEMSS225
      mReportCondition = "เงื่อนไข : ปีงบประมาณ " & mBUDGET_YEAR
      
      If .cboMonth(51).Text <> "" And .cboMonth(52).Text <> "" And .cboMonth(51).Text <> .cboMonth(52).Text Then
         mReportCondition = mReportCondition & " ,เดือน จาก " & .cboMonth(51).Text
         mReportCondition = mReportCondition & " ถึง " & .cboMonth(52).Text
      ElseIf .cboMonth(51).Text <> "" Then
         mReportCondition = mReportCondition & " ,เดือน " & .cboMonth(51).Text
      End If
         
      If .mskOrgCode(51).Text <> ClearMskEd(.mskOrgCode(51)) And .mskOrgCode(52).Text <> ClearMskEd(.mskOrgCode(52)) And .mskOrgCode(51).Text <> .mskOrgCode(52).Text Then
         mReportCondition = mReportCondition & " ,ศูนย์เครื่องจักรกล จาก " & .mskOrgCode(51).Text & " "
         mReportCondition = mReportCondition & .txtOrgName(51).Text & " "
         mReportCondition = mReportCondition & " ถึง " & .mskOrgCode(52).Text & " "
         mReportCondition = mReportCondition & .txtOrgName(52).Text & " "
      ElseIf .mskOrgCode(51).Text <> ClearMskEd(.mskOrgCode(51)) Then
         mReportCondition = mReportCondition & " ,ศูนย์เครื่องจักรกล " & .mskOrgCode(51).Text & " "
         mReportCondition = mReportCondition & .txtOrgName(51).Text & " "
      End If
      
      If .txtEqTypeCode(51).Text <> "" And .txtEqTypeCode(52).Text <> "" And .txtEqTypeCode(51).Text <> .txtEqTypeCode(52).Text Then
         mReportCondition = mReportCondition & " ,รหัสเครื่องจักรกล จาก " & .txtEqTypeCode(51).Text & " "
         mReportCondition = mReportCondition & .txtEqTypeName(51).Text & " "
         mReportCondition = mReportCondition & " ถึง " & .txtEqTypeCode(52).Text & " "
         mReportCondition = mReportCondition & .txtEqTypeName(52).Text & " "
      ElseIf .txtEqTypeCode(51).Text <> "" Then
         mReportCondition = mReportCondition & " ,รหัสเครื่องจักรกล " & .txtEqTypeCode(51).Text & " "
         mReportCondition = mReportCondition & .txtEqTypeName(51).Text & " "
      End If
      
      If .txtEqGroupCode(51).Text <> "" And .txtEqGroupCode(52).Text <> "" And .txtEqGroupCode(51).Text <> .txtEqGroupCode(52).Text Then
         mReportCondition = mReportCondition & " ,กลุ่มเครื่องจักรกล จาก " & .txtEqGroupCode(51).Text & " "
         mReportCondition = mReportCondition & .txtEqGroupName(51).Text & " "
         mReportCondition = mReportCondition & " ถึง " & .txtEqGroupCode(52).Text & " "
         mReportCondition = mReportCondition & .txtEqGroupName(52).Text & " "
      ElseIf .txtEqTypeCode(51).Text <> "" Then
         mReportCondition = mReportCondition & " ,กลุ่มเครื่องจักรกล " & .txtEqGroupCode(51).Text & " "
         mReportCondition = mReportCondition & .txtEqGroupName(51).Text & " "
      End If
      
      If .txtEqNum(1).Text <> "" And .txtEqNum(2).Text <> "" And .txtEqNum(1).Text <> .txtEqNum(2).Text Then
         mReportCondition = mReportCondition & " ,Running Number จาก " & .txtEqNum(1).Text & " "
         mReportCondition = mReportCondition & " ถึง " & .txtEqNum(2).Text & " "
      ElseIf .txtEqNum(1).Text <> "" Then
         mReportCondition = mReportCondition & " ,Running Number  " & .txtEqNum(1).Text & " "
      End If
      
      If .mskDohNo(0).Text <> ClearMskEd(.mskDohNo(0)) Then
         mReportCondition = mReportCondition & " ,หมายเลขเครื่องจักรกล " & .mskDohNo(0).Text
      End If
      
      If .txtYearR211.Text <> "" Then
         mReportCondition = mReportCondition & " ,ปี ค.ศ. ที่ผลิต " & .txtYearR211.Text
      End If
      
   End With

   pSASDIN = gSASc.SASDAlloc

   If Not SASDClear(gSASc, pSASDIN) Then GoTo BEFORE_EXIT
   
   ' *** input Data ***
   If Not SASDAddVar(gSASc, pSASDIN, "BUDGET_YEAR", mBUDGET_YEAR) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASDIN, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   
   If mORG_CODE_FROM <> gConstOrgFormat Then
      If Not SASDAddVar(gSASc, pSASDIN, "ORG_CODE_FROM", Format_Org(mORG_CODE_FROM, False)) Then GoTo BEFORE_EXIT
   End If

   If mORG_CODE_TO <> gConstOrgFormat Then
      If Not SASDAddVar(gSASc, pSASDIN, "ORG_CODE_TO", Format_Org(mORG_CODE_TO, False)) Then GoTo BEFORE_EXIT
   End If

   If mYEAR_MONTH_FR <> "" Then
      Dim pMonthFr As Long
      Dim pBudgetYearFr As Long
      pMonthFr = val(mYEAR_MONTH_FR)
      If pMonthFr > 9 Then
         pBudgetYearFr = val(mBUDGET_YEAR) - 1
      Else
         pBudgetYearFr = mBUDGET_YEAR
      End If
      pYearMonthFr = pBudgetYearFr & mYEAR_MONTH_FR
      If Not SASDAddVar(gSASc, pSASDIN, "YEAR_MONTH_FR", pYearMonthFr) Then GoTo BEFORE_EXIT
   End If
   
   If mYEAR_MONTH_TO <> "" Then
      Dim pMonthTo As Long
      Dim pBudgetYearTo As Long
      pMonthTo = val(mYEAR_MONTH_TO)
      If pMonthTo > 9 Then
         pBudgetYearTo = val(mBUDGET_YEAR) - 1
      Else
         pBudgetYearTo = mBUDGET_YEAR
      End If
      pYearMonthTo = pBudgetYearTo & mYEAR_MONTH_TO
      If Not SASDAddVar(gSASc, pSASDIN, "YEAR_MONTH_TO", pYearMonthTo) Then GoTo BEFORE_EXIT
   End If

   If mEQ_TYPE_CODE_FR <> "" Then
      If Not SASDAddVar(gSASc, pSASDIN, "EQ_TYPE_CODE_FR", mEQ_TYPE_CODE_FR) Then GoTo BEFORE_EXIT
   End If

   If mEQ_TYPE_CODE_TO <> "" Then
      If Not SASDAddVar(gSASc, pSASDIN, "EQ_TYPE_CODE_TO", mEQ_TYPE_CODE_TO) Then GoTo BEFORE_EXIT
   End If

   If mRENT_GROUP_CODE_FR <> "" Then
      If Not SASDAddVar(gSASc, pSASDIN, "RENT_GROUP_CODE_FR", mRENT_GROUP_CODE_FR) Then GoTo BEFORE_EXIT
   End If

   If mRENT_GROUP_CODE_TO <> "" Then
      If Not SASDAddVar(gSASc, pSASDIN, "RENT_GROUP_CODE_TO", mRENT_GROUP_CODE_TO) Then GoTo BEFORE_EXIT
   End If

   If mEQ_NUM_FR <> "" Then
      If Not SASDAddVar(gSASc, pSASDIN, "EQ_NUM_FR", mEQ_NUM_FR) Then GoTo BEFORE_EXIT
   End If

   If mEQ_NUM_TO <> "" Then
      If Not SASDAddVar(gSASc, pSASDIN, "EQ_NUM_TO", mEQ_NUM_TO) Then GoTo BEFORE_EXIT
   End If
   
   If mDOH_NO <> "" Then
      If Not SASDAddVar(gSASc, pSASDIN, "DOH_NO", Format_Machine(mDOH_NO, False)) Then GoTo BEFORE_EXIT
   End If
   
   If mEQ_YYYY <> "" Then
      If Not SASDAddVar(gSASc, pSASDIN, "EQ_YYYY", mEQ_YYYY) Then GoTo BEFORE_EXIT
   End If

   ' *** Call Service ***
   If Not CallService(gSASc, "E2_RepEMSR211", pSASDIN, pSASDOUT, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   sData = gSASc.SASDGetValue(pSASDOUT, "RET_CODE")
   pMsg = gSASc.SASDGetValue(pSASDOUT, "RET_MSG")
   
   
'   mParam.ClearParameter
   
   If Not SASDShow_Return_Get(gSASc, pSASDOUT) Then GoTo BEFORE_EXIT
   sRow = val(gSASc.SASDGetValue(pSASDOUT, "ROW_COUNT_2"))
   
   If sRow = 0 Then
      Call MsgBox(GetMsg(No_Data_Found), vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   
   For i = 1 To sRow
      pData = Split(SASDGetValue_Array(gSASc, pSASDOUT, "RECORD_2", i - 1), "|")
      Call mParam.AddParameter(pData(C2_ORG_ID), "ORG_ID[" & i - 1 & "]")
      Call mParam.AddParameter(pData(C2_ORG_CODE), "ORG_CODE[" & i - 1 & "]")
      Call mParam.AddParameter(pData(C2_ORG_NAME), "ORG_NAME[" & i - 1 & "]")
   Next i
   Call mParam.AddParameter(CStr(sRow), "ORG_COUNT")
   
   sRow = val(gSASc.SASDGetValue(pSASDOUT, "ROW_COUNT"))
   For i = 1 To sRow
      pData = Split(SASDGetValue_Array(gSASc, pSASDOUT, "RECORD", i - 1), "|")
      If i = 1 Then
         oldOrg = pData(C_ORG_ID)
      Else
         If oldOrg <> pData(C_ORG_ID) Then
            Call mParam.AddParameter(CStr(count), "DOH_COUNT[" & oldOrg & "]")
            oldOrg = pData(C_ORG_ID)
            oldDOH = ""
            count = 0
         End If
      End If
      If oldDOH <> pData(C_DOH_NO) Then
         oldDOH = pData(C_DOH_NO)
         Call mParam.AddParameter(pData(C_DOH_NO), "DOH_NO[" & pData(C_ORG_ID) & "," & count & "]")
         count = count + 1
      End If
      Call mParam.AddParameter(pData(C_TOT_OIL_AMOUNT), "TOT_OIL_AMOUNT[" & pData(C_ORG_ID) & "," & count & "," & val(Right$(pData(C_YEAR_MONTH), 2)) & "]")
   Next i
   Call mParam.AddParameter(CStr(count), "DOH_COUNT[" & pData(C_ORG_ID) & "]")
   Call mParam.AddParameter(pData(C_TOT_OIL_AMOUNT), "TOT_OIL_AMOUNT[" & pData(C_ORG_ID) & "," & count & "," & val(Right$(pData(C_YEAR_MONTH), 2)) & "]")
   
   E2_RepEMSR211 = True
   Call gSASc.SASDFree(pSASDIN)

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "E2_RepEMSR211")
   Err.Raise gErrhandler.LastErrNo, "E2_RepEMSR211", gErrhandler.LastErrMsg
   Resume
End Function

Public Function PrintReport() As Boolean
On Error GoTo ErrHandle
   Dim i As Long
   Dim j As Long
   Dim k As Long
   Dim pCurY As Long
   Dim pformat As String
   Dim pData As String
   Dim pCol() As Long
   Dim recordCount As Long
   Dim dohCount As Long
   Dim pOrgID As Long
   Dim pSumData As Double
   Dim pSumperOrg As Double
   PrintReport = False
   Call E2_RepEMSR211
   
   With mVSP
'   .Orientation = C_ORIENTATION
   .Orientation = orLandscape
   .MarginLeft = G_MARGINLEFT
   .MarginRight = G_MARGINRIGHT
   .MarginBottom = G_MARGINBOTTOM
   .MarginTop = G_MARGINTOP
   flaglastrec = False
   flgsave_pr_Head = True
   mCurrentOrg = 1
   
   .StartDoc
   flgsave_pr_Head = False
'    If Not E2_RepEMSR211 Then GoTo BEFORE_EXIT
   If val(mParam.GetValuesByName("ORG_COUNT")) <> 0 Then
      recordCount = mParam.GetValuesByName("ORG_COUNT")
      .TableBorder = tbAll
      For i = 1 To recordCount
         If i <> 1 Then
            mVSP.NewPage
         End If
         mCurrentOrg = i
         pOrgID = mParam.GetValuesByName("ORG_ID[" & i - 1 & "]")
         dohCount = val(mParam.GetValuesByName("DOH_COUNT[" & pOrgID & "]"))
         For k = 1 To dohCount
            pData = Format_Machine(mParam.GetValuesByName("DOH_NO[" & pOrgID & "," & k - 1 & "]"))
            For j = 10 To 12
               pData = pData & "|" & N02Dash(val(mParam.GetValuesByName("TOT_OIL_AMOUNT[" & pOrgID & "," & k & "," & j & "]")), "#,##0")
               pSumData = pSumData + val(mParam.GetValuesByName("TOT_OIL_AMOUNT[" & pOrgID & "," & k & "," & j & "]"))
            Next j
            For j = 1 To 9
               pData = pData & "|" & N02Dash(val(mParam.GetValuesByName("TOT_OIL_AMOUNT[" & pOrgID & "," & k & "," & j & "]")), "#,##0")
               pSumData = pSumData + val(mParam.GetValuesByName("TOT_OIL_AMOUNT[" & pOrgID & "," & k & "," & j & "]"))
            Next j
            pData = pData & "|" & N02Dash(pSumData, "#,##0") & ";"
            pCurY = .currentY
            
            pformat = "^18|>6|>7|>6|>6|>6|>6|>6|>7|>6|>6|>6|>6|>8;"
            Call .AddExportCol("[" & Format_Org(mParam.GetValuesByName("ORG_CODE[" & mCurrentOrg - 1 & "]")) & "]  " & mParam.GetValuesByName("ORG_NAME[" & mCurrentOrg - 1 & "]"))
            Call .AddTable(pformat, "", pData, pCol())
            
            flgsave_pr_Head = True
            
            pSumperOrg = pSumperOrg + pSumData
            pSumData = 0
         Next k
      Next i
   End If
      
      .TableBorder = tbAll
      pformat = ">92|>8;"
      pData = "รวมจำนวนลิตรที่ใช้ไปทั้งหมดในขณะนี้|" & Format$(pSumperOrg, "#,##0") & ";"
      pCurY = .currentY
      mVSP.AddTable pformat, "", pData, pCol()
      .DrawLine .MarginLeft + pCol(0), pCurY, .MarginLeft + pCol(1), pCurY
      .DrawLine .MarginLeft + pCol(0), .currentY, .MarginLeft + pCol(1), .currentY
      .DrawLine .PageWidth - .MarginRight, pCurY, .PageWidth - .MarginRight, .currentY
      .DrawLine .MarginLeft + pCol(0), pCurY, .MarginLeft + pCol(0), .currentY
            
      flaglastrec = True
   
   .EndDoc
   Call modUtil.PrintOverlayPageNo(mVSP, , mOverleyY)
   End With
   PrintReport = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintReport")
   Err.Raise gErrhandler.LastErrNo, "PrintReport", gErrhandler.LastErrMsg
   Resume
End Function


Private Function N02Dash(pString As Variant, Optional pformat As String, Optional ReplaceStr As String = "-") As String
On Error GoTo ErrHandle
   If val(Replace(pString, ",", "")) = 0 Then
      N02Dash = ReplaceStr
   Else
      If Len(pformat) > 0 Then
         N02Dash = Format$(pString, pformat)
      Else
         N02Dash = pString
      End If
   End If
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "N02Dash")
   Err.Raise gErrhandler.LastErrNo, "N02Dash", gErrhandler.LastErrMsg
End Function
