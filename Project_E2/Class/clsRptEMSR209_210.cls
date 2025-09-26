VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSR209_210"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME As String = "clsRptEMSR209_210"
Private WithEvents mVSP  As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mAgrd As CgrdArray
Private mReportCondition As String

'Col Out
Private Enum COL_OUT
   OWNER_ORG_ID = 0
   Org_Code
   ORG_NAME
   EQ_TYPE_CODE
   RENT_GROUP_CODE
   RENT_GROUP_NAME
   DOH_ID
   DOH_NO
   STD_TIME
   DISP_1
   DISP_2
   DISP_3
   DISP_4
   DISP_5
   TOTAL_UTILIZ_1
   TOTAL_UTILIZ_2
   TOTAL_UTILIZ_3
   TOTAL_UTILIZ_4
   TOTAL_UTILIZ_5
   TOTAL_UTILIZ_STD_DAY_1
   TOTAL_UTILIZ_STD_DAY_2
   TOTAL_UTILIZ_STD_DAY_3
   TOTAL_UTILIZ_STD_DAY_4
   TOTAL_UTILIZ_STD_DAY_5
   COL_COUNT
End Enum

Private mCurrentIndex As Long

'Input Service
Private mReportCode As String
Private mYEAR_FROM As Long
Private mYEAR_TO As Long
Private mORG_CODE_FROM As String
Private mORG_CODE_TO As String
Private mEQ_TYPE_CODE_FROM As String
Private mEQ_TYPE_CODE_TO As String
Private mEQ_RENT_GROUP_CODE_FROM As String
Private mEQ_RENT_GROUP_CODE_TO As String

Private REPORT_NAME As String

Dim flaglastrec As Boolean
Dim flgsave_pr_Head As Boolean

Private Const mFormatPrintOrg As String = "1|99;"
Private mDataPrintOrg As String
Private Const mFormatHeader As String = "^28|^12|^12|^12|^12|^12|^12;"
Private mDataHeader As String
Private mDataGroupEq As String
Private Const mFormatSumRow As String = "<28|<12|>12|>24|>12|>12;"
Private Const mFormatSumGrpRow As String = "<28|<12|>12|>36|>12;"
Private Const mFormatDataRow As String = "<28|>12|>12|>12|>12|>12|>12;"

Private mShowCol_1 As Boolean
Private mShowCol_2 As Boolean
Private mShowCol_3 As Boolean
Private mShowCol_4 As Boolean
Private mShowCol_5 As Boolean
Private mOverleyY As Double

Public Property Let LET_VSP(pValue As SVSP)
   Set mVSP = pValue
End Property

Public Property Let LET_REPORT_NAME(pValue As String)
   REPORT_NAME = pValue
End Property

Public Property Let REPORT_CODE(pValue As String)
   mReportCode = pValue
End Property
Public Property Let YEAR_FROM(pValue As Long)
   mYEAR_FROM = pValue
End Property

Public Property Let YEAR_TO(pValue As Long)
   mYEAR_TO = pValue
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
Public Property Let EQ_RENT_GROUP_CODE_FROM(pValue As String)
   mEQ_RENT_GROUP_CODE_FROM = pValue
End Property
Public Property Let EQ_RENT_GROUP_CODE_TO(pValue As String)
   mEQ_RENT_GROUP_CODE_TO = pValue
End Property

Private Sub Class_Initialize()
   Set mAgrd = New CgrdArray
   Call mAgrd.init(COL_OUT.COL_COUNT)
End Sub

Private Function E2_RepEMSR209_210() As Boolean
On Error GoTo ErrHandle
   Dim pSASDIN As Long
   Dim pSASDOUT As Long
   Dim sData As String
   Dim sOutput As String
   Dim sRow As Long
   Dim i As Long
   
   Dim pMsg As String
   Dim pOldOrg As Long
      
   Dim cls As clsPipeData
   Dim pData() As String
   
   Dim blnHaveData As Boolean
   
   E2_RepEMSR209_210 = False
   pSASDIN = gSASc.SASDAlloc
   
   
   With frmEMSS225
      mReportCondition = "เงื่อนไข : "  'ปีงบประมาณ " & mYEAR_FROM & IIf(mYEAR_TO <> mYEAR_FROM, " ถึง " & mYEAR_TO, "")
      blnHaveData = False
      '6 7 2 3
      If mReportCode = "EMSR209" Then
         If .mskOrgCode(4).Text <> ClearMskEd(.mskOrgCode(4)) And .mskOrgCode(5).Text <> ClearMskEd(.mskOrgCode(4)) And .mskOrgCode(4).Text <> .mskOrgCode(5).Text Then
            blnHaveData = True
            mReportCondition = mReportCondition & "ศูนย์เครื่องจักรกล จาก " & .mskOrgCode(4).Text & " "
            mReportCondition = mReportCondition & .txtOrgName(4).Text & " "
            mReportCondition = mReportCondition & " ถึง " & .mskOrgCode(5).Text & " "
            mReportCondition = mReportCondition & .txtOrgName(5).Text
         ElseIf .mskOrgCode(4).Text <> ClearMskEd(.mskOrgCode(4)) Then
            blnHaveData = True
            mReportCondition = mReportCondition & "ศูนย์เครื่องจักรกล " & .mskOrgCode(4).Text & " "
            mReportCondition = mReportCondition & .txtOrgName(4).Text
         End If
         
         If .txtEqTypeCode(10).Text <> "" And .txtEqTypeCode(11).Text <> "" And .txtEqTypeCode(11).Text <> .txtEqTypeCode(10).Text Then
            mReportCondition = mReportCondition & IIf(blnHaveData, ", ", "")
            mReportCondition = mReportCondition & "รหัสเครื่องจักรกล จาก " & .txtEqTypeCode(10).Text & " "
            mReportCondition = mReportCondition & .txtEqTypeName(10).Text & " "
            mReportCondition = mReportCondition & " ถึง " & .txtEqTypeCode(11).Text & " "
            mReportCondition = mReportCondition & .txtEqTypeName(11).Text
            blnHaveData = True
         ElseIf .txtEqTypeCode(10).Text <> "" Then
            mReportCondition = mReportCondition & IIf(blnHaveData, ", ", "")
            mReportCondition = mReportCondition & "รหัสเครื่องจักรกล " & .txtEqTypeCode(10).Text & " "
            mReportCondition = mReportCondition & .txtEqTypeName(10).Text & ", "
            blnHaveData = True
         End If
         
         If .txtEqGroupCode(0).Text <> "" And .txtEqGroupCode(1).Text <> "" And .txtEqGroupCode(0).Text <> .txtEqGroupCode(1).Text Then
            mReportCondition = mReportCondition & IIf(blnHaveData, ", ", "")
            mReportCondition = mReportCondition & "กลุ่มเครื่องจักรกล จาก " & .txtEqGroupCode(0).Text & " "
            mReportCondition = mReportCondition & .txtEqGroupName(0).Text & " "
            mReportCondition = mReportCondition & " ถึง " & .txtEqGroupCode(1).Text & " "
            mReportCondition = mReportCondition & .txtEqGroupName(1).Text
            blnHaveData = True
         ElseIf .txtEqTypeCode(0).Text <> "" Then
            mReportCondition = mReportCondition & IIf(blnHaveData, ", ", "")
            mReportCondition = mReportCondition & "กลุ่มเครื่องจักรกล " & .txtEqGroupCode(0).Text & " "
            mReportCondition = mReportCondition & .txtEqGroupName(0).Text
            blnHaveData = True
         End If
      Else
         If .txtEqTypeCode(6).Text <> "" And .txtEqTypeCode(7).Text <> "" And .txtEqTypeCode(6).Text <> .txtEqTypeCode(7).Text Then
            blnHaveData = True
            mReportCondition = mReportCondition & "รหัสเครื่องจักรกล จาก " & .txtEqTypeCode(6).Text & " "
            mReportCondition = mReportCondition & .txtEqTypeName(6).Text & " "
            mReportCondition = mReportCondition & " ถึง " & .txtEqTypeCode(7).Text & " "
            mReportCondition = mReportCondition & .txtEqTypeName(7).Text
         ElseIf .txtEqTypeCode(6).Text <> "" Then
            blnHaveData = True
            mReportCondition = mReportCondition & "รหัสเครื่องจักรกล " & .txtEqTypeCode(6).Text & " "
            mReportCondition = mReportCondition & .txtEqTypeName(6).Text
         End If
         
         If .txtEqGroupCode(2).Text <> "" And .txtEqGroupCode(3).Text <> "" And .txtEqGroupCode(2).Text <> .txtEqGroupCode(3).Text Then
            mReportCondition = mReportCondition & IIf(blnHaveData, ", ", "")
            mReportCondition = mReportCondition & "กลุ่มเครื่องจักรกล จาก " & .txtEqGroupCode(2).Text & " "
            mReportCondition = mReportCondition & .txtEqGroupName(2).Text & " "
            mReportCondition = mReportCondition & " ถึง " & .txtEqGroupCode(3).Text & " "
            mReportCondition = mReportCondition & .txtEqGroupName(3).Text & ", "
         ElseIf .txtEqTypeCode(2).Text <> "" Then
            mReportCondition = mReportCondition & IIf(blnHaveData, ", ", "")
            mReportCondition = mReportCondition & "กลุ่มเครื่องจักรกล " & .txtEqGroupCode(2).Text & " "
            mReportCondition = mReportCondition & .txtEqGroupName(2).Text & " "
         End If
      End If

      
   End With
   
   If Not SASDClear(gSASc, pSASDIN) Then GoTo BEFORE_EXIT
   'input Data
   If Not SASDAddVar(gSASc, pSASDIN, "REPORT_CODE", mReportCode) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASDIN, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASDIN, "BUDGET_YEAR_FR", mYEAR_FROM) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASDIN, "BUDGET_YEAR_TO", mYEAR_TO) Then GoTo BEFORE_EXIT
   
   If Len(Trim$(mORG_CODE_FROM)) > 0 Then
      If Not SASDAddVar(gSASc, pSASDIN, "ORG_CODE_FR", mORG_CODE_FROM) Then GoTo BEFORE_EXIT
   End If
   If Len(Trim$(mORG_CODE_TO)) > 0 Then
      If Not SASDAddVar(gSASc, pSASDIN, "ORG_CODE_TO", mORG_CODE_TO) Then GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(mEQ_TYPE_CODE_FROM)) > 0 Then
      If Not SASDAddVar(gSASc, pSASDIN, "EQ_TYPE_CODE_FR", mEQ_TYPE_CODE_FROM) Then GoTo BEFORE_EXIT
   End If
   If Len(Trim$(mEQ_TYPE_CODE_TO)) > 0 Then
      If Not SASDAddVar(gSASc, pSASDIN, "EQ_TYPE_CODE_TO", mEQ_TYPE_CODE_TO) Then GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(mEQ_RENT_GROUP_CODE_FROM)) > 0 Then
      If Not SASDAddVar(gSASc, pSASDIN, "RENT_GROUP_CODE_FR", mEQ_RENT_GROUP_CODE_FROM) Then GoTo BEFORE_EXIT
   End If
   If Len(Trim$(mEQ_RENT_GROUP_CODE_TO)) > 0 Then
      If Not SASDAddVar(gSASc, pSASDIN, "RENT_GROUP_CODE_TO", mEQ_RENT_GROUP_CODE_TO) Then GoTo BEFORE_EXIT
   End If
   
   If Not modUtil.CallService(gSASc, "E2_RepEMSR209_210", pSASDIN, pSASDOUT, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   sData = gSASc.SASDGetValue(pSASDOUT, "RET_CODE")
   pMsg = gSASc.SASDGetValue(pSASDOUT, "RET_MSG")
   sRow = val(gSASc.SASDGetValue(pSASDOUT, "ROW_COUNT"))
   If Not SASDShow_Return_Get(gSASc, pSASDOUT) Then GoTo BEFORE_EXIT
      
   If sRow = 0 Then
      Call MsgBox(GetMsg(No_Data_Found), vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   mAgrd.Clear
   
   ReDim pData(COL_OUT.COL_COUNT - 1) As String
   Set cls = New clsPipeData
   If Not cls.init(gSASc, ColumnPipe, sRow, COL_OUT.COL_COUNT, pSASDOUT) Then GoTo BEFORE_EXIT
   
   Call cls.SetValue(COL_OUT.OWNER_ORG_ID, "OWNER_ORG_ID")
   Call cls.SetValue(COL_OUT.Org_Code, "ORG_CODE")
   Call cls.SetValue(COL_OUT.ORG_NAME, "ORG_NAME")
   Call cls.SetValue(COL_OUT.EQ_TYPE_CODE, "EQ_TYPE_CODE")
   Call cls.SetValue(COL_OUT.RENT_GROUP_CODE, "RENT_GROUP_CODE")
   Call cls.SetValue(COL_OUT.RENT_GROUP_NAME, "RENT_GROUP_NAME")
   Call cls.SetValue(COL_OUT.DOH_ID, "DOH_ID")
   Call cls.SetValue(COL_OUT.DOH_NO, "DOH_NO")
   Call cls.SetValue(COL_OUT.STD_TIME, "STD_TIME")
   Call cls.SetValue(COL_OUT.DISP_1, "DISP_1")
   Call cls.SetValue(COL_OUT.DISP_2, "DISP_2")
   Call cls.SetValue(COL_OUT.DISP_3, "DISP_3")
   Call cls.SetValue(COL_OUT.DISP_4, "DISP_4")
   Call cls.SetValue(COL_OUT.DISP_5, "DISP_5")
   Call cls.SetValue(COL_OUT.TOTAL_UTILIZ_1, "TOTAL_UTILIZ_1")
   Call cls.SetValue(COL_OUT.TOTAL_UTILIZ_2, "TOTAL_UTILIZ_2")
   Call cls.SetValue(COL_OUT.TOTAL_UTILIZ_3, "TOTAL_UTILIZ_3")
   Call cls.SetValue(COL_OUT.TOTAL_UTILIZ_4, "TOTAL_UTILIZ_4")
   Call cls.SetValue(COL_OUT.TOTAL_UTILIZ_5, "TOTAL_UTILIZ_5")
   Call cls.SetValue(COL_OUT.TOTAL_UTILIZ_STD_DAY_1, "TOTAL_UTILIZ_STD_DAY_1")
   Call cls.SetValue(COL_OUT.TOTAL_UTILIZ_STD_DAY_2, "TOTAL_UTILIZ_STD_DAY_2")
   Call cls.SetValue(COL_OUT.TOTAL_UTILIZ_STD_DAY_3, "TOTAL_UTILIZ_STD_DAY_3")
   Call cls.SetValue(COL_OUT.TOTAL_UTILIZ_STD_DAY_4, "TOTAL_UTILIZ_STD_DAY_4")
   Call cls.SetValue(COL_OUT.TOTAL_UTILIZ_STD_DAY_5, "TOTAL_UTILIZ_STD_DAY_5")
   
   For i = 0 To sRow - 1
      pData(COL_OUT.OWNER_ORG_ID) = cls.GetValue(COL_OUT.OWNER_ORG_ID)
      pData(COL_OUT.Org_Code) = cls.GetValue(COL_OUT.Org_Code)
      pData(COL_OUT.ORG_NAME) = cls.GetValue(COL_OUT.ORG_NAME)
      pData(COL_OUT.EQ_TYPE_CODE) = cls.GetValue(COL_OUT.EQ_TYPE_CODE)
      pData(COL_OUT.RENT_GROUP_CODE) = cls.GetValue(COL_OUT.RENT_GROUP_CODE)
      pData(COL_OUT.RENT_GROUP_NAME) = cls.GetValue(COL_OUT.RENT_GROUP_NAME)
      pData(COL_OUT.DOH_ID) = cls.GetValue(COL_OUT.DOH_ID)
      pData(COL_OUT.DOH_NO) = cls.GetValue(COL_OUT.DOH_NO)
      pData(COL_OUT.STD_TIME) = cls.GetValue(COL_OUT.STD_TIME)
      pData(COL_OUT.DISP_1) = cls.GetValue(COL_OUT.DISP_1)
      pData(COL_OUT.DISP_2) = cls.GetValue(COL_OUT.DISP_2)
      pData(COL_OUT.DISP_3) = cls.GetValue(COL_OUT.DISP_3)
      pData(COL_OUT.DISP_4) = cls.GetValue(COL_OUT.DISP_4)
      pData(COL_OUT.DISP_5) = cls.GetValue(COL_OUT.DISP_5)
      pData(COL_OUT.TOTAL_UTILIZ_1) = cls.GetValue(COL_OUT.TOTAL_UTILIZ_1)
      pData(COL_OUT.TOTAL_UTILIZ_2) = cls.GetValue(COL_OUT.TOTAL_UTILIZ_2)
      pData(COL_OUT.TOTAL_UTILIZ_3) = cls.GetValue(COL_OUT.TOTAL_UTILIZ_3)
      pData(COL_OUT.TOTAL_UTILIZ_4) = cls.GetValue(COL_OUT.TOTAL_UTILIZ_4)
      pData(COL_OUT.TOTAL_UTILIZ_5) = cls.GetValue(COL_OUT.TOTAL_UTILIZ_5)
      pData(COL_OUT.TOTAL_UTILIZ_STD_DAY_1) = cls.GetValue(COL_OUT.TOTAL_UTILIZ_STD_DAY_1)
      pData(COL_OUT.TOTAL_UTILIZ_STD_DAY_2) = cls.GetValue(COL_OUT.TOTAL_UTILIZ_STD_DAY_2)
      pData(COL_OUT.TOTAL_UTILIZ_STD_DAY_3) = cls.GetValue(COL_OUT.TOTAL_UTILIZ_STD_DAY_3)
      pData(COL_OUT.TOTAL_UTILIZ_STD_DAY_4) = cls.GetValue(COL_OUT.TOTAL_UTILIZ_STD_DAY_4)
      pData(COL_OUT.TOTAL_UTILIZ_STD_DAY_5) = cls.GetValue(COL_OUT.TOTAL_UTILIZ_STD_DAY_5)

      Call mAgrd.Add(pData())
   Next i
   E2_RepEMSR209_210 = True
   Call gSASc.SASDFree(pSASDIN)

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "E2_RepEMSR209_210")
   Err.Raise gErrhandler.LastErrNo, "E2_RepEMSR209_210", gErrhandler.LastErrMsg
End Function

Private Sub PrintHeaderTable_209()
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
   
   .FontBold = G_SRH_FONTBOLDHEADER
   .FontName = G_SRH_FONTNAMEHEADER
   .FontSize = G_SRH_FONTSIZEHEADER
       
   .TableBorder = tbNone
   
   .Text = vbCrLf
     
   .ForceExportData = False
   Call .AddTable(mFormatPrintOrg, "", mDataPrintOrg, pCol)
   .ForceExportData = True
   
   .TableBorder = tbAll
   Call .AddExportCol("รหัส-กลุ่ม เครื่องจักรกล|")
   Call .AddTable(mFormatHeader, "", mDataHeader, pCol)
   
   .TableBorder = tblBorder
   .FontSize = lngFSize
End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeaderTable")
   Err.Raise gErrhandler.LastErrNo, "PrintHeaderTable", gErrhandler.LastErrMsg
End Sub

Private Sub PrintHeaderTable_210()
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
   
   .FontBold = G_SRH_FONTBOLDHEADER
   .FontName = G_SRH_FONTNAMEHEADER
   .FontSize = G_SRH_FONTSIZEHEADER
       
   .TableBorder = tbNone
   
   .Text = vbCrLf
   
   .ForceExportData = False
   Call .AddTable(mFormatPrintOrg, "", mDataGroupEq, pCol)
   .ForceExportData = True
   
   .TableBorder = tbAll
   Call .AddExportCol("ศูนย์เครื่องจักรกล|")
   Call .AddTable(mFormatHeader, "", mDataHeader, pCol)
   
   .TableBorder = tblBorder
   .FontSize = lngFSize
End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeaderTable")
   Err.Raise gErrhandler.LastErrNo, "PrintHeaderTable", gErrhandler.LastErrMsg
End Sub

Public Function PrintReport() As Boolean
On Error GoTo ErrHandle

   If mReportCode = "EMSR209" Then
      If Not PrintReport_209 Then
         GoTo BEFORE_EXIT
      End If
   ElseIf mReportCode = "EMSR210" Then
      If Not PrintReport_210 Then
         GoTo BEFORE_EXIT
      End If
   End If

   PrintReport = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintReport")
   Err.Raise gErrhandler.LastErrNo, "PrintReport", gErrhandler.LastErrMsg
End Function

Public Function PrintReport_209() As Boolean
On Error GoTo ErrHandle
   Dim i As Long
   Dim j As Long
   Dim k As Long
   Dim pCurY As Long
   Dim pCol() As Long
   
   Dim tmpOrgCode As String
   Dim tmpEqTypCodeAndRentGrpCode As String
   
   'สำหรับค่า Utilz
   Dim tmpSumUtil1 As Double
   Dim tmpSumUtil2 As Double
   Dim tmpSumUtil3 As Double
   Dim tmpSumUtil4 As Double
   Dim tmpSumUtil5 As Double
   Dim tmpAvgUtilRow As Double
   '-----------------------------------
   
   'สำหรับค่า STD_DAY
   Dim tmpSumStdDay_1 As Double
   Dim tmpSumStdDay_2 As Double
   Dim tmpSumStdDay_3 As Double
   Dim tmpSumStdDay_4 As Double
   Dim tmpSumStdDay_5 As Double
   Dim tmpAvgStdDay_Row As Double
   Dim tmpSumAvgPerGrp As Double
   Dim tmpTotalAvgStdDayPerGrp As Double
   Dim tmpSumAvgStdDay As Double
   
   Dim tmpSumAvgStdDayPer_ORG As Double
   Dim tmpTotalAvgStdDayPer_ORG As Double
   
   Dim tmpSumAvgTotal_ALL As Double
   Dim tmpAvgTotal_ALL As Double
   
   Dim cntEqPerOrg As Integer
   
   Dim cntPerGrp As Integer
   
   Dim strData As String
   
   Dim pFirstGrp As String
   
   PrintReport_209 = False
   flgsave_pr_Head = True
   
   Call E2_RepEMSR209_210
   
   Call SetHearder(mAgrd, 1)
   Call SetGroupEq(mAgrd, 1)
   Call SetMustShowColumn

     
   With mVSP
      .Orientation = orPortrait
      .MarginLeft = G_MARGINLEFT
      .MarginRight = G_MARGINRIGHT
      .MarginBottom = G_MARGINBOTTOM
      .MarginTop = G_MARGINTOP
      .FontSize = G_FONTSIZEDETAIL
      .TableBorder = tbAll
      .StartDoc
      flgsave_pr_Head = False
      tmpSumAvgStdDay = 0
      tmpSumAvgPerGrp = 0
      For i = 1 To mAgrd.ItemCount
         'Utiliz
         
         If mShowCol_1 Then
            tmpSumUtil1 = ConvertDouble(mAgrd(i, COL_OUT.TOTAL_UTILIZ_1))
         Else
            tmpSumUtil1 = 0
         End If
         If mShowCol_2 Then
            tmpSumUtil2 = ConvertDouble(mAgrd(i, COL_OUT.TOTAL_UTILIZ_2))
         Else
            tmpSumUtil2 = 0
         End If
         If mShowCol_3 Then
            tmpSumUtil3 = ConvertDouble(mAgrd(i, COL_OUT.TOTAL_UTILIZ_3))
         Else
            tmpSumUtil3 = 0
         End If
         If mShowCol_4 Then
            tmpSumUtil4 = ConvertDouble(mAgrd(i, COL_OUT.TOTAL_UTILIZ_4))
         Else
            tmpSumUtil4 = 0
         End If
         If mShowCol_5 Then
            tmpSumUtil5 = ConvertDouble(mAgrd(i, COL_OUT.TOTAL_UTILIZ_5))
         Else
            tmpSumUtil5 = 0
         End If
         
         If i <> 1 Then
            If tmpOrgCode <> mAgrd(i, COL_OUT.Org_Code) Then
               Call SetHearder(mAgrd, i)
               tmpTotalAvgStdDayPerGrp = (tmpSumAvgPerGrp / cntPerGrp)
                              
               .TableBorder = tbNone
               
               .ForceExportData = False
               
               strData = "|รวม " & mAgrd(i - 1, COL_OUT.EQ_TYPE_CODE) & "-" & mAgrd(i - 1, COL_OUT.RENT_GROUP_CODE) & "|" & N02Dash(cntPerGrp, "#,###") & " รายการ||เฉลี่ย|" & N02Dash(CStr(tmpTotalAvgStdDayPerGrp), "#,##0.00")
               Call .AddTable(mFormatSumRow, "", strData, pCol)
               
'               "<40|<10|10>|20>|10|>10;"
               tmpTotalAvgStdDayPer_ORG = (tmpSumAvgStdDayPer_ORG / cntEqPerOrg)
               strData = "รวมเครื่องจักรกลศูนย์เครื่องจักรกล " & Format_Org(mAgrd(i - 1, COL_OUT.Org_Code), True) & "||" & N02Dash(cntEqPerOrg, "#,###") & " รายการ|[กลุ่มเครื่องจักรกล " & pFirstGrp & " ถึง " & mAgrd(i - 1, COL_OUT.EQ_TYPE_CODE) & "-" & mAgrd(i - 1, COL_OUT.RENT_GROUP_CODE) & "] โดยรวม|" & N02Dash(CStr(tmpSumAvgPerGrp / cntPerGrp), "#,##0.00")
               Call .AddTable(mFormatSumGrpRow, "", strData, pCol)
               cntEqPerOrg = 0
               
               .ForceExportData = True
               
               .NewPage
               .TableBorder = tbAll
               
               .TableBorder = tbNone
               Call SetGroupEq(mAgrd, i)
               strData = mDataGroupEq
               
               .ForceExportData = False
               Call .AddTable(mFormatPrintOrg, "", strData, pCol)
               .ForceExportData = True
               
               .TableBorder = tbAll
               cntPerGrp = 0
               tmpSumAvgPerGrp = 0
               pFirstGrp = mAgrd(i, COL_OUT.EQ_TYPE_CODE) & "-" & mAgrd(i, COL_OUT.RENT_GROUP_CODE)
            Else
               If tmpEqTypCodeAndRentGrpCode <> (mAgrd(i, COL_OUT.EQ_TYPE_CODE) & mAgrd(i, COL_OUT.RENT_GROUP_CODE)) Then
                  tmpTotalAvgStdDayPerGrp = (tmpSumAvgPerGrp / cntPerGrp)
                              
                  .TableBorder = tbNone
                  
                  .ForceExportData = False
                  
                  strData = "|รวม " & mAgrd(i - 1, COL_OUT.EQ_TYPE_CODE) & "-" & mAgrd(i - 1, COL_OUT.RENT_GROUP_CODE) & "|" & N02Dash(cntPerGrp, "#,###") & " รายการ||" & "เฉลี่ย|" & N02Dash(CStr(tmpSumAvgPerGrp / cntPerGrp), "#,##0.00")
                  Call .AddTable(mFormatSumRow, "", strData, pCol)
                  
                  Call SetGroupEq(mAgrd, i)
                  
                  .ForceExportData = True
                  
                  strData = mDataGroupEq
                  
                  .ForceExportData = False
                  Call .AddTable(mFormatPrintOrg, "", strData, pCol)
                  .ForceExportData = True
                  
                  cntPerGrp = 0
                  tmpSumAvgPerGrp = 0
                  .TableBorder = tbAll
               End If
            End If
         Else
            pFirstGrp = mAgrd(i, COL_OUT.EQ_TYPE_CODE) & "-" & mAgrd(i, COL_OUT.RENT_GROUP_CODE)
            .TableBorder = tbNone
            Call SetGroupEq(mAgrd, i)
            strData = mDataGroupEq
            
            .ForceExportData = False
            
            Call .AddTable(mFormatPrintOrg, "", strData, pCol)
            
            .ForceExportData = True
            
            cntPerGrp = 0

            .TableBorder = tbAll
         End If
         
         tmpAvgUtilRow = GetAvgRow(tmpSumUtil1, tmpSumUtil2, tmpSumUtil3, tmpSumUtil4, tmpSumUtil5)
         tmpSumAvgPerGrp = tmpSumAvgPerGrp + tmpAvgUtilRow
         strData = Format_Machine(mAgrd.data(i, COL_OUT.DOH_NO)) & "|" & _
                   N02Dash(CStr(tmpSumUtil1), "#,##0.00") & "|" & _
                   N02Dash(CStr(tmpSumUtil2), "#,##0.00") & "|" & _
                   N02Dash(CStr(tmpSumUtil3), "#,##0.00") & "|" & _
                   N02Dash(CStr(tmpSumUtil4), "#,##0.00") & "|" & _
                   N02Dash(CStr(tmpSumUtil5), "#,##0.00") & "|" & _
                   N02Dash(CStr(tmpAvgUtilRow), "#,##0.00")
         Call .AddExportCol("[" & Format_Org(mAgrd(i, COL_OUT.Org_Code)) & "] " & mAgrd(i, COL_OUT.ORG_NAME))
         Call .AddTable(mFormatDataRow, "", strData, pCol)
                 
         tmpOrgCode = mAgrd(i, COL_OUT.Org_Code)
         tmpEqTypCodeAndRentGrpCode = (mAgrd(i, COL_OUT.EQ_TYPE_CODE) & mAgrd(i, COL_OUT.RENT_GROUP_CODE))
                  
         'STD_DAY
         If mShowCol_1 Then
            tmpSumStdDay_1 = ConvertDouble(mAgrd(i, COL_OUT.TOTAL_UTILIZ_STD_DAY_1))
         Else
            tmpSumStdDay_1 = 0
         End If
         If mShowCol_2 Then
            tmpSumStdDay_2 = ConvertDouble(mAgrd(i, COL_OUT.TOTAL_UTILIZ_STD_DAY_2))
         Else
            tmpSumStdDay_2 = 0
         End If
         If mShowCol_3 Then
            tmpSumStdDay_3 = ConvertDouble(mAgrd(i, COL_OUT.TOTAL_UTILIZ_STD_DAY_3))
         Else
            tmpSumStdDay_3 = 0
         End If
         If mShowCol_4 Then
            tmpSumStdDay_4 = ConvertDouble(mAgrd(i, COL_OUT.TOTAL_UTILIZ_STD_DAY_4))
         Else
            tmpSumStdDay_4 = 0
         End If
         If mShowCol_5 Then
            tmpSumStdDay_5 = ConvertDouble(mAgrd(i, COL_OUT.TOTAL_UTILIZ_STD_DAY_5))
         Else
            tmpSumStdDay_5 = 0
         End If
         tmpAvgStdDay_Row = GetAvgRow(tmpSumStdDay_1, tmpSumStdDay_2, tmpSumStdDay_3, tmpSumStdDay_4, tmpSumStdDay_5)
         tmpSumAvgStdDay = tmpAvgStdDay_Row
         
         'ค่า Std ตาม ORG
         tmpSumAvgStdDayPer_ORG = tmpSumAvgStdDayPer_ORG + tmpSumAvgStdDay
         
         'ค่า Std ทั้งหมด
         tmpSumAvgTotal_ALL = tmpSumAvgTotal_ALL + tmpSumAvgStdDayPer_ORG
         
         cntPerGrp = cntPerGrp + 1
         cntEqPerOrg = cntEqPerOrg + 1
         
         .ForceExportData = False
         
         If i = mAgrd.ItemCount Then
            tmpTotalAvgStdDayPerGrp = (tmpSumAvgPerGrp / cntPerGrp)
                              
            .TableBorder = tbNone
            strData = "|รวม " & mAgrd(i, COL_OUT.EQ_TYPE_CODE) & "-" & mAgrd(i, COL_OUT.RENT_GROUP_CODE) & "|" & N02Dash(cntPerGrp, "#,###") & " รายการ||" & "เฉลี่ย|" & N02Dash(CStr(tmpTotalAvgStdDayPerGrp), "#,##0.00")
            Call .AddTable(mFormatSumRow, "", strData, pCol)
            
            tmpTotalAvgStdDayPer_ORG = (tmpSumAvgStdDayPer_ORG / cntEqPerOrg)
            strData = "รวมเครื่องจักรกลศูนย์เครื่องจักรกล " & Format_Org(mAgrd(i, COL_OUT.Org_Code), True) & "||" & N02Dash(cntEqPerOrg, "#,###") & " รายการ|[กลุ่มเครื่องจักรกล " & pFirstGrp & " ถึง " & mAgrd(i, COL_OUT.EQ_TYPE_CODE) & "-" & mAgrd(i, COL_OUT.RENT_GROUP_CODE) & "] โดยรวม|" & N02Dash(CStr(tmpTotalAvgStdDayPer_ORG), "#,##0.00")
            Call .AddTable(mFormatSumGrpRow, "", strData, pCol)
            
            cntEqPerOrg = 0
            .TableBorder = tbAll
         End If
         
         .ForceExportData = True
      Next i
      
      If mAgrd.ItemCount > 0 Then
         tmpAvgTotal_ALL = (tmpSumAvgTotal_ALL / mAgrd.ItemCount)
         .TableBorder = tbNone
         strData = "รวมเครื่องจักรกลทั้งหมด||" & N02Dash(CStr(mAgrd.ItemCount), "#,###") & " รายการ||โดยรวม|" & N02Dash(CStr(tmpAvgTotal_ALL), "#,##0.00")
         Call .AddTable(mFormatSumRow, "", strData, pCol)
      End If
      
      flaglastrec = True
      
      .EndDoc
      Call modUtil.PrintOverlayPageNo(mVSP, , mOverleyY)
   End With
   PrintReport_209 = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintReport_209")
   Err.Raise gErrhandler.LastErrNo, "PrintReport_209", gErrhandler.LastErrMsg
End Function

Public Function PrintReport_210() As Boolean
On Error GoTo ErrHandle
   Dim i As Long
   Dim j As Long
   Dim k As Long
   Dim pCurY As Long
   Dim pCol() As Long
   
   Dim tmpOrgCode As String
   Dim tmpEqTypCodeAndRentGrpCode As String
   
   'สำหรับค่า Utilz
   Dim tmpSumUtil1 As Double
   Dim tmpSumUtil2 As Double
   Dim tmpSumUtil3 As Double
   Dim tmpSumUtil4 As Double
   Dim tmpSumUtil5 As Double
   Dim tmpAvgUtilRow As Double
   '-----------------------------------
   
   'สำหรับค่า STD_DAY
   Dim tmpSumStdDay_1 As Double
   Dim tmpSumStdDay_2 As Double
   Dim tmpSumStdDay_3 As Double
   Dim tmpSumStdDay_4 As Double
   Dim tmpSumStdDay_5 As Double
   Dim tmpAvgStdDay_Row As Double
   Dim tmpSumAvgPerGrp As Double
   Dim tmpTotalAvgStdDayPerGrp As Double
   
   Dim tmpSumAvgStdDayPer_ORG As Double
   Dim tmpTotalAvgStdDayPer_ORG As Double
   
   Dim tmpSumAvgTotal_ALL As Double
   Dim tmpAvgTotal_ALL As Double
   Dim cntEqPerOrg As Integer
   Dim cntPerGrp As Integer
   
   Dim strData As String
   Dim orgCodeFromTo(2) As String
   
   Dim pFirstGrp As String
      
   PrintReport_210 = False
   flgsave_pr_Head = True
   
   Call E2_RepEMSR209_210
   
   
   Call SetHearder(mAgrd, 1)
   Call SetGroupEq(mAgrd, 1)
   Call SetMustShowColumn

     
   With mVSP
      .Orientation = orPortrait
      .MarginLeft = G_MARGINLEFT
      .MarginRight = G_MARGINRIGHT
      .MarginBottom = G_MARGINBOTTOM
      .MarginTop = G_MARGINTOP
      .FontSize = G_FONTSIZEDETAIL
      .TableBorder = tbAll
      .StartDoc
      flgsave_pr_Head = False
      tmpSumAvgPerGrp = 0
      For i = 1 To mAgrd.ItemCount
         'Utiliz
         
         If mShowCol_1 Then
            tmpSumUtil1 = ConvertDouble(mAgrd(i, COL_OUT.TOTAL_UTILIZ_1))
         Else
            tmpSumUtil1 = 0
         End If
         If mShowCol_2 Then
            tmpSumUtil2 = ConvertDouble(mAgrd(i, COL_OUT.TOTAL_UTILIZ_2))
         Else
            tmpSumUtil2 = 0
         End If
         If mShowCol_3 Then
            tmpSumUtil3 = ConvertDouble(mAgrd(i, COL_OUT.TOTAL_UTILIZ_3))
         Else
            tmpSumUtil3 = 0
         End If
         If mShowCol_4 Then
            tmpSumUtil4 = ConvertDouble(mAgrd(i, COL_OUT.TOTAL_UTILIZ_4))
         Else
            tmpSumUtil4 = 0
         End If
         If mShowCol_5 Then
            tmpSumUtil5 = ConvertDouble(mAgrd(i, COL_OUT.TOTAL_UTILIZ_5))
         Else
            tmpSumUtil5 = 0
         End If
         If i <> 1 Then
            If tmpEqTypCodeAndRentGrpCode <> (mAgrd(i, COL_OUT.EQ_TYPE_CODE) & mAgrd(i, COL_OUT.RENT_GROUP_CODE)) Then
               Call SetGroupEq(mAgrd, i)
               tmpTotalAvgStdDayPerGrp = (tmpSumAvgPerGrp / cntPerGrp)
               
               .ForceExportData = False
               
               .TableBorder = tbNone
               strData = "|รวม " & Format_Org(mAgrd(i - 1, COL_OUT.Org_Code)) & "|" & N02Dash(cntPerGrp, "#,###") & " รายการ||เฉลี่ย|" & N02Dash(CStr(tmpSumAvgPerGrp / cntPerGrp), "#,##0.00")
               Call .AddTable(mFormatSumRow, "", strData, pCol)
               
               tmpTotalAvgStdDayPer_ORG = (tmpSumAvgStdDayPer_ORG / cntEqPerOrg)
               strData = "รวมกลุ่มเครื่องจักรกล " & mAgrd(i - 1, COL_OUT.EQ_TYPE_CODE) & "-" & mAgrd(i - 1, COL_OUT.RENT_GROUP_CODE) & "||" & N02Dash(cntEqPerOrg, "#,###") & " รายการ|[ศูนย์เครื่องจักรกล " & Format_Org(pFirstGrp) & IIf(mAgrd(i - 1, COL_OUT.Org_Code) <> "", " ถึง " & Format_Org(mAgrd(i - 1, COL_OUT.Org_Code)), "") & "] โดยรวม|" & N02Dash(CStr(tmpTotalAvgStdDayPer_ORG), "#,##0.00")
               Call .AddTable(mFormatSumGrpRow, "", strData, pCol)
               cntEqPerOrg = 0
               
               .ForceExportData = True
               
               .NewPage
               .TableBorder = tbAll
               
               .TableBorder = tbNone
               Call SetHearder(mAgrd, i)
               strData = mDataPrintOrg
               
               .ForceExportData = False
               Call .AddTable(mFormatPrintOrg, "", strData, pCol)
               .ForceExportData = True
               
               .TableBorder = tbAll
               cntPerGrp = 0
               tmpSumAvgPerGrp = 0
               pFirstGrp = mAgrd(i, COL_OUT.Org_Code)
               
            Else
               If tmpOrgCode <> mAgrd(i, COL_OUT.Org_Code) Then
                  tmpTotalAvgStdDayPerGrp = (tmpSumAvgPerGrp / cntPerGrp)
                              
                  '"<40|<10|<23|>10|>10;"
                  .TableBorder = tbNone
                  
                  .ForceExportData = False
                  
                  strData = "|รวม " & Format_Org(mAgrd(i - 1, COL_OUT.Org_Code)) & "|" & N02Dash(cntPerGrp, "#,###") & " รายการ||เฉลี่ย|" & N02Dash(CStr(tmpSumAvgPerGrp / cntPerGrp), "#,##0.00")
                  Call .AddTable(mFormatSumRow, "", strData, pCol)
                                    
                  Call SetHearder(mAgrd, i)
                  
                  strData = mDataPrintOrg
                  
                  .ForceExportData = False
                  Call .AddTable(mFormatPrintOrg, "", strData, pCol)
                  .ForceExportData = True
                  
                  .ForceExportData = True
                  
                  cntPerGrp = 0
                  tmpSumAvgPerGrp = 0
                  .TableBorder = tbAll
               End If
            End If
         Else
            pFirstGrp = mAgrd(i, COL_OUT.Org_Code)
            .TableBorder = tbNone
            Call SetGroupEq(mAgrd, i)
            strData = mDataPrintOrg
            
            .ForceExportData = False
            Call .AddTable(mFormatPrintOrg, "", strData, pCol)
            .ForceExportData = True
            
            cntPerGrp = 0
            tmpSumAvgPerGrp = 0
            .TableBorder = tbAll
         End If
         
         
         tmpAvgUtilRow = GetAvgRow(tmpSumUtil1, tmpSumUtil2, tmpSumUtil3, tmpSumUtil4, tmpSumUtil5)
         tmpSumAvgPerGrp = tmpSumAvgPerGrp + tmpAvgUtilRow
         strData = Format_Machine(mAgrd.data(i, COL_OUT.DOH_NO)) & "|" & _
                   N02Dash(CStr(tmpSumUtil1), "#,##0.00") & "|" & _
                   N02Dash(CStr(tmpSumUtil2), "#,##0.00") & "|" & _
                   N02Dash(CStr(tmpSumUtil3), "#,##0.00") & "|" & _
                   N02Dash(CStr(tmpSumUtil4), "#,##0.00") & "|" & _
                   N02Dash(CStr(tmpSumUtil5), "#,##0.00") & "|" & _
                   N02Dash(CStr(tmpAvgUtilRow), "#,##0.00")
         Call .AddExportCol(mAgrd(i, COL_OUT.EQ_TYPE_CODE) & "-" & mAgrd(i, COL_OUT.RENT_GROUP_CODE) & " [" & mAgrd(i, COL_OUT.RENT_GROUP_NAME) & "]")
         Call .AddTable(mFormatDataRow, "", strData, pCol)
                 
         tmpOrgCode = mAgrd(i, COL_OUT.Org_Code)
         tmpEqTypCodeAndRentGrpCode = (mAgrd(i, COL_OUT.EQ_TYPE_CODE) & mAgrd(i, COL_OUT.RENT_GROUP_CODE))
                  
         'STD_DAY
         If mShowCol_1 Then
            tmpSumStdDay_1 = ConvertDouble(mAgrd(i, COL_OUT.TOTAL_UTILIZ_STD_DAY_1))
         Else
            tmpSumStdDay_1 = 0
         End If
         If mShowCol_2 Then
            tmpSumStdDay_2 = ConvertDouble(mAgrd(i, COL_OUT.TOTAL_UTILIZ_STD_DAY_2))
         Else
            tmpSumStdDay_2 = 0
         End If
         If mShowCol_3 Then
            tmpSumStdDay_3 = ConvertDouble(mAgrd(i, COL_OUT.TOTAL_UTILIZ_STD_DAY_3))
         Else
            tmpSumStdDay_3 = 0
         End If
         If mShowCol_4 Then
            tmpSumStdDay_4 = ConvertDouble(mAgrd(i, COL_OUT.TOTAL_UTILIZ_STD_DAY_4))
         Else
            tmpSumStdDay_4 = 0
         End If
         If mShowCol_5 Then
            tmpSumStdDay_5 = ConvertDouble(mAgrd(i, COL_OUT.TOTAL_UTILIZ_STD_DAY_5))
         Else
            tmpSumStdDay_5 = 0
         End If
         tmpAvgStdDay_Row = GetAvgRow(tmpSumStdDay_1, tmpSumStdDay_2, tmpSumStdDay_3, tmpSumStdDay_4, tmpSumStdDay_5)
         tmpTotalAvgStdDayPerGrp = tmpAvgStdDay_Row
         
         'ค่า Std ตาม ORG
         tmpSumAvgStdDayPer_ORG = tmpSumAvgStdDayPer_ORG + tmpTotalAvgStdDayPerGrp
         
         'ค่า Std ทั้งหมด
         tmpSumAvgTotal_ALL = tmpSumAvgTotal_ALL + tmpSumAvgStdDayPer_ORG
         
         cntPerGrp = cntPerGrp + 1
         cntEqPerOrg = cntEqPerOrg + 1
         
         .ForceExportData = False
         
         If i = mAgrd.ItemCount Then
            tmpTotalAvgStdDayPerGrp = (tmpSumAvgPerGrp / cntPerGrp)
                              
            .TableBorder = tbNone
            strData = "|รวม " & Format_Org(mAgrd(i, COL_OUT.Org_Code)) & "|" & N02Dash(cntPerGrp, "#,###") & " รายการ||เฉลี่ย|" & N02Dash(CStr(tmpTotalAvgStdDayPerGrp), "#,##0.00")
            Call .AddTable(mFormatSumRow, "", strData, pCol)
            
            '"<40|<10|10>|20|>10|>10;"
            tmpTotalAvgStdDayPer_ORG = (tmpSumAvgStdDayPer_ORG / cntEqPerOrg)
            
             
            
            strData = "รวมกลุ่มเครื่องจักรกล " & mAgrd(i, COL_OUT.EQ_TYPE_CODE) & "-" & mAgrd(i, COL_OUT.RENT_GROUP_CODE) & "||" & N02Dash(cntEqPerOrg, "#,###") & " รายการ|[ศูนย์เครื่องจักรกล " & Format_Org(pFirstGrp) & IIf(mAgrd(i - 1, COL_OUT.Org_Code) <> "", " ถึง " & Format_Org(mAgrd(i - 1, COL_OUT.Org_Code)), "") & "] โดยรวม|" & N02Dash(CStr(tmpTotalAvgStdDayPer_ORG), "#,##0.00")
            Call .AddTable(mFormatSumGrpRow, "", strData, pCol)
            cntEqPerOrg = 0
            .TableBorder = tbAll
         End If
         
         .ForceExportData = True
      Next i
      
      If mAgrd.ItemCount > 0 Then
         tmpAvgTotal_ALL = (tmpSumAvgTotal_ALL / mAgrd.ItemCount)
         .TableBorder = tbNone
         strData = "รวมเครื่องจักรกลทั้งหมด||" & N02Dash(CStr(mAgrd.ItemCount), "#,###") & " รายการ||โดยรวม|" & N02Dash(CStr(tmpAvgTotal_ALL), "#,##0.00")
         Call .AddTable(mFormatSumRow, "", strData, pCol)
      End If
      
      .EndDoc
      Call modUtil.PrintOverlayPageNo(mVSP, , mOverleyY)
   End With
   PrintReport_210 = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintReport_210")
   Err.Raise gErrhandler.LastErrNo, "PrintReport_210", gErrhandler.LastErrMsg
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

Private Sub mVSP_NewPage()
On Error GoTo ErrHandle
Dim pCol() As Long
   
   mVSP.CancelPrintFile = mVSP.SaveFile And IIf(mVSP.CurrentPage > 1, True, False)
   
   mOverleyY = mVSP.currentY
   If mYEAR_FROM <> mYEAR_TO Then
      Call PrintHeaderGlobal(mVSP, REPORT_NAME, gCurrBudgetEquipDesc & " ปีงบประมาณ " & mYEAR_FROM & " ถึง " & mYEAR_TO, GetServerUserDate(True), , , "<10|^80|>10;", "<25|^50|>25;")
   Else
      Call PrintHeaderGlobal(mVSP, REPORT_NAME, gCurrBudgetEquipDesc & " ประจำปีงบประมาณ " & mYEAR_FROM, GetServerUserDate(True), , , "<10|^80|>10;", "<25|^50|>25;")
   End If
   
   mVSP.TableBorder = tbNone
   Call mVSP.AddTable_MAdj("100|;", mReportCondition & "|;", pCol, "")
   mVSP.TableBorder = tbAll
   
   If mReportCode = "EMSR209" Then
      Call PrintHeaderTable_209
   ElseIf mReportCode = "EMSR210" Then
      Call PrintHeaderTable_210
   End If
   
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

Private Sub mVSP_EndPage()
On Error GoTo ErrHandle

   mVSP.CancelPrintFile = mVSP.SaveFile And Not flaglastrec
   
   Call PrintFooterGlobal(mVSP, mReportCode)
   
   mVSP.CancelPrintFile = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_EndPage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_EndPage", gErrhandler.LastErrMsg
End Sub

Private Sub SetGroupEq(g As CgrdArray, Index As Long)
On Error GoTo ErrHandle
   mDataGroupEq = "|กลุ่มเครื่องจักรกล : " & g(Index, COL_OUT.EQ_TYPE_CODE) & "-" & g(Index, COL_OUT.RENT_GROUP_CODE) & " [" & g(Index, COL_OUT.RENT_GROUP_NAME) & "]"
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "N02Dash")
   Err.Raise gErrhandler.LastErrNo, "N02Dash", gErrhandler.LastErrMsg
End Sub

Private Sub SetHearder(g As CgrdArray, Index As Long)
On Error GoTo ErrHandle
   mDataPrintOrg = "|ศูนย์เครื่องจักรกล " & ": " & Format_Org(g(Index, COL_OUT.Org_Code), True) & " [" & g(Index, COL_OUT.ORG_NAME) & "]"
   mDataHeader = "หมายเลขเครื่องจักรกล|" & mYEAR_FROM & "|" & CInt(mYEAR_FROM) + 1 & "|" & CInt(mYEAR_FROM) + 2 & "|" & CInt(mYEAR_FROM) + 3 & "|" & CInt(mYEAR_FROM) + 4 & "|เฉลี่ย"
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "N02Dash")
   Err.Raise gErrhandler.LastErrNo, "N02Dash", gErrhandler.LastErrMsg
End Sub

Private Function GetAvgRow(d1 As Double, d2 As Double, d3 As Double, d4 As Double, d5 As Double) As Double
On Error GoTo ErrHandle
   
   Dim i As Integer
   If d1 > 0 Then
      i = i + 1
   End If
   If d2 > 0 Then
      i = i + 1
   End If
   If d3 > 0 Then
      i = i + 1
   End If
   If d4 > 0 Then
      i = i + 1
   End If
   If d5 > 0 Then
      i = i + 1
   End If
   
   If i = 0 Then
      GetAvgRow = 0
   Else
      GetAvgRow = (d1 + d2 + d3 + d4 + d5) / i
   End If
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetAvgRow")
   Err.Raise gErrhandler.LastErrNo, "GetAvgRow", gErrhandler.LastErrMsg
End Function

Private Function ConvertDouble(value As String) As Double
On Error GoTo ErrHandle
   If value = "" Then
      ConvertDouble = 0
   Else
      ConvertDouble = CDbl(value)
   End If
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ConvertDouble")
   Err.Raise gErrhandler.LastErrNo, "ConvertDouble", gErrhandler.LastErrMsg
End Function

Private Sub SetMustShowColumn()
   mShowCol_1 = (mYEAR_TO >= mYEAR_FROM)
   mShowCol_2 = (mYEAR_TO >= mYEAR_FROM + 1)
   mShowCol_3 = (mYEAR_TO >= mYEAR_FROM + 1)
   mShowCol_4 = (mYEAR_TO >= mYEAR_FROM + 1)
   mShowCol_5 = (mYEAR_TO >= mYEAR_FROM + 1)
End Sub
