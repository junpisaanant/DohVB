VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSR203"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME As String = "clsRptEMSR203"
Private Const C_REPORT_NO As String = "EMSR203"
Private WithEvents mVSP  As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mAgrd As CgrdArray


'##### Return column from Service #####'
Private Const C_DOH_ID = 0
Private Const C_DOH_NO = 1
Private Const C_EQ_TYPE_CODE = 2
Private Const C_EQ_TYPE_NAME = 3
Private Const C_STD_TIME = 4
Private Const C_ORG_ID = 5
Private Const C_ORG_CODE = 6
Private Const C_ORG_NAME = 7
Private Const C_DISPOSAL_STATUS = 8
Private Const C_TOTAL_W = 9
Private Const C_TOTAL_M = 10
Private Const C_TOTAL_C = 11
Private Const C_TOTAL_V = 12
Private Const C_TOTAL_O = 13
Private Const C_TOTAL_F = 14
Private Const C_TOTAL_R = 15
Private Const C_TOTAL_S = 16
Private Const C_TOTAL_N = 17
Private Const C_TOTAL_U = 18
Private Const C_UTILIZATION = 19
'##### Additional column (use/calculate in VB) #####'
Private Const C_TOTAL_HOUR = 20
Private Const C_PERCENT_F = 21
Private Const C_PERCENT_R = 22
Private Const C_PERCENT_S = 23
Private Const C_PERCENT_N = 24
Private Const C_PERCENT_U = 25
Private Const C_PERCENT_W = 26
Private Const C_UTILIZATION_STD_DAY = 27
Private Const C_TOTAL_Y = 28
Private Const C_PERCENT_Y = 29
Private Const C_COLUMN_COUNT = 30

Private mCurrentIndex As Long

Private mBUDGET_YEAR As Long
Private mORG_CODE_FROM As String
Private mORG_CODE_TO As String
Private mEQ_TYPE_CODE_FROM As String
Private mEQ_TYPE_CODE_TO As String
Private mMONTH_FROM As Long
Private mYEAR_FROM As Long
Private mMONTH_TO As Long
Private mYEAR_TO As Long
Private mDOH_NO As String
Private mEQ_YYYY As String
Private REPORT_NAME As String
Private mReportCondition As String

Dim flaglastrec As Boolean
Dim flgsave_pr_Head As Boolean
Private mOverleyY As Double

Public Property Let LET_REPORT_NAME(pValue As String)
   REPORT_NAME = pValue
End Property

Public Property Let BUDGET_YEAR(pValue As Long)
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

Public Property Let MONTH_FROM(pValue As Long)
   mMONTH_FROM = pValue
End Property

Public Property Let YEAR_FROM(pValue As Long)
   mYEAR_FROM = pValue
End Property

Public Property Let MONTH_TO(pValue As Long)
   mMONTH_TO = pValue
End Property

Public Property Let YEAR_TO(pValue As Long)
   mYEAR_TO = pValue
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
   Dim pcol() As Long
   Dim pformat As String
   Dim pData As String
   Dim pCurY As Long
   Dim i As Long
   Dim sExportData As String
   
   
   With mVSP
      
      lngFSize = .FontSize
      blnFBold = .FontBold
      tblBorder = .TableBorder
      lngstartY = .currentY
      
      .FontBold = G_FONTBOLDHEADER
      .FontName = G_FONTNAMEHEADER
      .FontBold = True
          
      .TableBorder = tbNone
      
      .FontSize = 10
      
      .ForceExportData = False
      
      Call .AddTable("<100|;", "", "รหัสเครื่องจักรกล: " & mAgrd.data(mCurrentIndex, C_EQ_TYPE_CODE) & " [" & mAgrd.data(mCurrentIndex, C_EQ_TYPE_NAME) & "]|;", pcol)
        
      .ForceExportData = True
        
      .TableBorder = tbColumns
      .DrawLine .MarginLeft, .currentY, .PageWidth - .MarginRight, .currentY
      pCurY = mVSP.currentY
      
      .FontSize = 10
      
      pformat = "^10|^6|^7|^6|^7|^7|^6|^7|^7|^7|^6|^7|^6|^5|^6|^5|^6|^6|^7|^6|^7|^6;"
      
      
'      pData = "รหัสหมายเลขกรม|ศูนย์เครื่องจักรกล|งานตามหน้าที่ปกติW |งานของผู้ให้เช่าM|ฉุกเฉิน/สาธารณะ C|งานอื่น ๆของกรมฯ V|งานนอกกรมฯ O|อุปสรรคธรรมชาติ F|ชำรุด/บริการหล่อลื่น R|รองานทุกกรณี S|รอสนับสนุนงาน N|ความผิดของผู้ให้เช่า U|% ใช้งาน|% อุปสรรค|% จอดเสีย|% รองานสนุนงาน|% รอสนับ|% ความผิดของผู้ให้เช่า|เวลามาตรฐานต่อปี|UTILIZATION (%)"
'      Call .AddTable(pformat, "", pData, pCol, , , , , , , True)
'

      
      

      pData = "รหัสหมายเลข|ศูนย์|งานตาม|งาน|ฉุกเฉิน /|งานอื่น ๆ|งาน|อุปสรรค|ชำรุด/|รองาน|รอสนับ|ความผิด|รอ|%|%|%|%|%|%|%|เวลา|UTILIZ"
      sExportData = "รหัส-กลุ่ม|รหัสหมายเลข|ศูนย์|งานตาม|งาน|ฉุกเฉิน /|งานอื่น ๆ|งาน|อุปสรรค|ชำรุด/|รองาน|รอสนับ|ความผิด|รอ|%|%|%|%|%|%|%|เวลา|UTILIZ"
      'Call .AddExportCol("รหัส-กลุ่ม")
      Call .AddTable(pformat, "", pData, pcol, , , , , , , True, , , , , , sExportData)

      pData = "กรม|เครื่อง|หน้าที่|ของผู้|สาธารณะ|ของกรมฯ|นอก|ธรรมชาติ|บริการ|ระหว่างเช่า|สนุน|ของผู้ให้|เช่าใช้|ใช้งาน|อุป|จอด|รองาน|รอสนับ|ความผิด|รอ|มาตร|ATION"
      sExportData = "เครื่อง|กรม|เครื่อง|หน้าที่|ของผู้|สาธารณะ|ของกรมฯ|นอก|ธรรมชาติ|บริการ|ระหว่างเช่า|สนุน|ของผู้ให้|เช่าใช้|ใช้งาน|อุป|จอด|รองาน|รอสนับ|ความผิด|รอ|มาตร|ATION"
      'Call .AddExportCol("เครื่อง")
      Call .AddTable(pformat, "", pData, pcol, , , , , , , True, , , , , , sExportData)

      pData = "|จักรกล|ปกติ W|ให้เช่า M|C|V|กรมฯ O|F|หล่อลื่น R|S|งาน N|เช่า U|Y||สรรค|เสีย|ระหว่างเช่า|สนุนงาน|ของผู้ให้เช่า|เช่าใช้|ฐานต่อปี|(%)"
      sExportData = "จักรกล||จักรกล|ปกติ W|ให้เช่า M|C|V|กรมฯ O|F|หล่อลื่น R|S|งาน N|เช่า U|Y||สรรค|เสีย|ระหว่างเช่า|สนุนงาน|ของผู้ให้เช่า|เช่าใช้|ฐานต่อปี|(%)"
      'Call .AddExportCol("จักรกล")
      Call .AddTable(pformat, "", pData, pcol, , , , , , , True, , , , , , sExportData)

      .DrawLine .MarginLeft, pCurY, .MarginLeft, .currentY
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
On Error GoTo ErrHandle
   Set mAgrd = New CgrdArray
   Call mAgrd.init(C_COLUMN_COUNT)
   
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Class_Initialize")
   Err.Raise gErrhandler.LastErrNo, "Class_Initialize", gErrhandler.LastErrMsg
End Sub

Private Sub Class_Terminate()
On Error GoTo ErrHandle

   Set mAgrd = Nothing
   Exit Sub
   
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "Class_Terminate")
    Err.Raise gErrhandler.LastErrNo, "Class_Terminate", gErrhandler.LastErrMsg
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

With mVSP
   
   .CancelPrintFile = .SaveFile And IIf(.CurrentPage > 1, True, False)
   
   Dim pcol() As Long
   
   mOverleyY = .currentY
   If mYEAR_FROM & Format$(mMONTH_FROM, "00") <> mYEAR_TO & Format$(mMONTH_TO, "00") Then
      Call modUtil.PrintHeaderGlobal(mVSP, REPORT_NAME, gCurrBudgetEquipDesc & " ปีงบประมาณ " & mBUDGET_YEAR & " (" & LongMonthTH(mMONTH_FROM) & " " & mYEAR_FROM & "-" & LongMonthTH(mMONTH_TO) & " " & mYEAR_TO & ")", GetServerUserDate(True), , , "<10|^80|>10;", "<20|^60|>20;")
   Else
      Call modUtil.PrintHeaderGlobal(mVSP, REPORT_NAME, gCurrBudgetEquipDesc & " ปีงบประมาณ " & mBUDGET_YEAR & " (" & LongMonthTH(mMONTH_FROM) & " " & mYEAR_FROM & ")", GetServerUserDate(True), , , "<10|^80|>10;", "<20|^60|>20;")
   End If
   
   .TableBorder = tbNone
   
   Call .AddTable_MAdj("100|;", mReportCondition & "|;", pcol(), "")
   .TableBorder = tbAll
   
   Call PrintHeaderTable
   
   .CancelPrintFile = False
   
End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_NewPage")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function E2_RepEMSR203() As Boolean
On Error GoTo ErrHandle
   E2_RepEMSR203 = False
   
   Dim pSASDIN As Long
   Dim pSASDOUT As Long
   Dim sData As String
   Dim sOutput As String
   Dim i As Long
   Dim pData() As String
   Dim pMsg As String
   Dim pOldOrg As Long
   Dim pOrgCount As Long
   Dim pNumMonth As Long
   Dim lngRowCount As Long
   Dim lngColCount As Long
   
   Dim blnHaveData As Boolean
   
   pSASDIN = gSASc.SASDAlloc
   
   With frmEMSS225
   
      mReportCondition = "เงื่อนไข : " 'ปีงบประมาณ " & mBUDGET_YEAR
      
'      If .cboMonth(4).Text <> "" And .cboMonth(10).Text <> "10" Then
'         mReportCondition = mReportCondition & " ,เดือน จาก " & .cboMonth(4).Text & " ปี " & .txtYear(8).Text
'         mReportCondition = mReportCondition & " ถึง " & .cboMonth(10).Text & " ปี " & .txtYear(9).Text
'      ElseIf frmEMSS225.cboMonth(4).Text <> "" Then
'         mReportCondition = mReportCondition & " ,เดือน  " & .cboMonth(4).Text & " ปี " & .txtYear(8).Text
'      End If
      
      If Trim$(mORG_CODE_FROM) <> "" And Trim$(mORG_CODE_TO) <> "" Then
         blnHaveData = True
         mReportCondition = mReportCondition & "ศูนย์เครื่องจักรกล จาก " & .mskOrgCode(12).Text & " "
         mReportCondition = mReportCondition & .txtOrgName(12).Text & " "
         mReportCondition = mReportCondition & " ถึง " & .mskOrgCode(13).Text & " "
         mReportCondition = mReportCondition & .txtOrgName(13).Text & " "
      ElseIf Trim$(mORG_CODE_FROM) <> "" Then
         blnHaveData = True
         mReportCondition = mReportCondition & "ศูนย์เครื่องจักรกล " & .mskOrgCode(12).Text & " "
         mReportCondition = mReportCondition & .txtOrgName(12).Text & " "
      End If
      
      If .txtEqTypeCode(2).Text <> "" And .txtEqTypeCode(3).Text <> "" Then
         mReportCondition = mReportCondition & IIf(blnHaveData, ", ", "") & "รหัสเครื่องจักรกล จาก " & .txtEqTypeCode(2).Text & " "
         mReportCondition = mReportCondition & .txtEqTypeName(2).Text & " "
         mReportCondition = mReportCondition & " ถึง " & .txtEqTypeCode(3).Text & " "
         mReportCondition = mReportCondition & .txtEqTypeName(3).Text & " "
         blnHaveData = True
      ElseIf .txtEqTypeCode(2).Text <> "" Then
         mReportCondition = mReportCondition & IIf(blnHaveData, ", ", "") & "รหัสเครื่องจักรกล " & .txtEqTypeCode(2).Text & " "
         mReportCondition = mReportCondition & .txtEqTypeName(2).Text & " "
         blnHaveData = True
      End If
      
      If .mskDohNo(1).Text <> ClearMskEd(.mskDohNo(1)) Then
         mReportCondition = mReportCondition & IIf(blnHaveData, ", ", "") & "หมายเลขเครื่องจักรกล " & .mskDohNo(1).Text
         blnHaveData = True
      End If
      
      If .txtEqYYYY(0).Text <> "" Then
         mReportCondition = mReportCondition & IIf(blnHaveData, ", ", "") & "ปี ค.ศ. ที่ผลิต " & .txtEqYYYY(0).Text
         blnHaveData = True
      End If
      
   End With
   
   If Not SASDClear(gSASc, pSASDIN) Then GoTo BEFORE_EXIT
   
   '##### input Data #####'
   If Not SASDAddVar(gSASc, pSASDIN, "BUDGET_YEAR", mBUDGET_YEAR) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASDIN, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   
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
   
   If Not SASDAddVar(gSASc, pSASDIN, "YEAR_MONTH_FR", mYEAR_FROM & Format$(mMONTH_FROM, "00")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASDIN, "YEAR_MONTH_TO", mYEAR_TO & Format$(mMONTH_TO, "00")) Then GoTo BEFORE_EXIT
   
   If Len(Trim$(mDOH_NO)) > 0 Then
      If Not SASDAddVar(gSASc, pSASDIN, "DOH_NO", mDOH_NO) Then GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(mEQ_YYYY)) > 0 Then
      If Not SASDAddVar(gSASc, pSASDIN, "EQ_YYYY", mEQ_YYYY) Then GoTo BEFORE_EXIT
   End If

   If Not CallService(gSASc, "E2_RepEMSR203", pSASDIN, pSASDOUT, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT


   '##### Check Data #####'
   sData = gSASc.SASDGetValue(pSASDOUT, "RET_CODE")
   pMsg = gSASc.SASDGetValue(pSASDOUT, "RET_MSG")
   If Not SASDShow_Return_Get(gSASc, pSASDOUT) Then GoTo BEFORE_EXIT
   
   lngRowCount = val(SASDGetValue(gSASc, pSASDOUT, "ROW_COUNT"))
   lngColCount = val(SASDGetValue(gSASc, pSASDOUT, "COL_COUNT"))
   ReDim pData(C_COLUMN_COUNT - 1) As String

   Dim cls As clsPipeData
   Set cls = New clsPipeData

   If Not cls.init(gSASc, Enum_PipeType.ColumnPipe, lngRowCount, C_COLUMN_COUNT, pSASDOUT) Then
      GoTo BEFORE_EXIT
   End If

   Call cls.SetValue(C_DOH_ID, "DOH_ID")
   Call cls.SetValue(C_DOH_NO, "DOH_NO")
   Call cls.SetValue(C_EQ_TYPE_CODE, "EQ_TYPE_CODE")
   Call cls.SetValue(C_EQ_TYPE_NAME, "EQ_TYPE_NAME")
   Call cls.SetValue(C_STD_TIME, "STD_TIME")
   Call cls.SetValue(C_ORG_ID, "OWNER_ORG_ID")
   Call cls.SetValue(C_ORG_CODE, "ORG_FULLCODE")
   Call cls.SetValue(C_ORG_NAME, "ORG_NAME")
   Call cls.SetValue(C_DISPOSAL_STATUS, "DISPOSAL_STATUS")
   Call cls.SetValue(C_TOTAL_W, "TOT_W")
   Call cls.SetValue(C_TOTAL_M, "TOT_M")
   Call cls.SetValue(C_TOTAL_C, "TOT_C")
   Call cls.SetValue(C_TOTAL_V, "TOT_V")
   Call cls.SetValue(C_TOTAL_O, "TOT_O")
   Call cls.SetValue(C_TOTAL_F, "TOT_F")
   Call cls.SetValue(C_TOTAL_R, "TOT_R")
   Call cls.SetValue(C_TOTAL_S, "TOT_S")
   Call cls.SetValue(C_TOTAL_N, "TOT_N")
   Call cls.SetValue(C_TOTAL_U, "TOT_U")
   Call cls.SetValue(C_TOTAL_Y, "TOT_Y")
   Call cls.SetValue(C_UTILIZATION, "UTILIZATION")
   Call cls.SetValue(C_UTILIZATION_STD_DAY, "UTILIZATION_STD_DAY")

   mAgrd.Clear
   For i = 0 To lngRowCount - 1
      pData(C_DOH_ID) = cls.GetValue(C_DOH_ID)
      pData(C_DOH_NO) = cls.GetValue(C_DOH_NO)
      pData(C_EQ_TYPE_CODE) = cls.GetValue(C_EQ_TYPE_CODE)
      pData(C_EQ_TYPE_NAME) = cls.GetValue(C_EQ_TYPE_NAME)
      pData(C_STD_TIME) = cls.GetValue(C_STD_TIME)
      pData(C_ORG_ID) = cls.GetValue(C_ORG_ID)
      pData(C_ORG_CODE) = cls.GetValue(C_ORG_CODE)
      pData(C_ORG_NAME) = cls.GetValue(C_ORG_NAME)
      pData(C_DISPOSAL_STATUS) = cls.GetValue(C_DISPOSAL_STATUS)
      pData(C_TOTAL_W) = cls.GetValue(C_TOTAL_W)
      pData(C_TOTAL_M) = cls.GetValue(C_TOTAL_M)
      pData(C_TOTAL_C) = cls.GetValue(C_TOTAL_C)
      pData(C_TOTAL_V) = cls.GetValue(C_TOTAL_V)
      pData(C_TOTAL_O) = cls.GetValue(C_TOTAL_O)
      pData(C_TOTAL_F) = cls.GetValue(C_TOTAL_F)
      pData(C_TOTAL_R) = cls.GetValue(C_TOTAL_R)
      pData(C_TOTAL_S) = cls.GetValue(C_TOTAL_S)
      pData(C_TOTAL_N) = cls.GetValue(C_TOTAL_N)
      pData(C_TOTAL_U) = cls.GetValue(C_TOTAL_U)
      pData(C_TOTAL_Y) = cls.GetValue(C_TOTAL_Y)
      pData(C_UTILIZATION) = cls.GetValue(C_UTILIZATION)
      pData(C_UTILIZATION_STD_DAY) = cls.GetValue(C_UTILIZATION_STD_DAY)
      pData(C_TOTAL_HOUR) = val(pData(C_TOTAL_W)) + _
                                     val(pData(C_TOTAL_M)) + _
                                     val(pData(C_TOTAL_C)) + _
                                     val(pData(C_TOTAL_V)) + _
                                     val(pData(C_TOTAL_O)) + _
                                     val(pData(C_TOTAL_F)) + _
                                     val(pData(C_TOTAL_R)) + _
                                     val(pData(C_TOTAL_S)) + _
                                     val(pData(C_TOTAL_N)) + _
                                     val(pData(C_TOTAL_U)) + _
                                     val(pData(C_TOTAL_Y))

      If val(pData(C_TOTAL_HOUR)) > 0 Then
         pData(C_PERCENT_F) = Math.Round((val(pData(C_TOTAL_F)) * 100) / val(pData(C_TOTAL_HOUR)), 2)
         pData(C_PERCENT_R) = Math.Round((val(pData(C_TOTAL_R)) * 100) / val(pData(C_TOTAL_HOUR)), 2)
         pData(C_PERCENT_S) = Math.Round((val(pData(C_TOTAL_S)) * 100) / val(pData(C_TOTAL_HOUR)), 2)
         pData(C_PERCENT_N) = Math.Round((val(pData(C_TOTAL_N)) * 100) / val(pData(C_TOTAL_HOUR)), 2)
         pData(C_PERCENT_U) = Math.Round((val(pData(C_TOTAL_U)) * 100) / val(pData(C_TOTAL_HOUR)), 2)
         pData(C_PERCENT_Y) = Math.Round((val(pData(C_TOTAL_Y)) * 100) / val(pData(C_TOTAL_HOUR)), 2)
      Else
         pData(C_PERCENT_F) = "0"
         pData(C_PERCENT_R) = "0"
         pData(C_PERCENT_S) = "0"
         pData(C_PERCENT_N) = "0"
         pData(C_PERCENT_U) = "0"
         pData(C_PERCENT_Y) = "0"
      End If
      
      pData(C_PERCENT_W) = 100 - val(pData(C_PERCENT_F)) - _
                                 val(pData(C_PERCENT_R)) - _
                                 val(pData(C_PERCENT_S)) - _
                                 val(pData(C_PERCENT_N)) - _
                                 val(pData(C_PERCENT_U)) - _
                                 val(pData(C_PERCENT_Y))

      Call mAgrd.Add(pData())
   Next i
   
   E2_RepEMSR203 = True
   Call gSASc.SASDFree(pSASDIN)

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "E2_RepEMSR203")
   Err.Raise gErrhandler.LastErrNo, "E2_RepEMSR203", gErrhandler.LastErrMsg
End Function

Public Function PrintReport() As Boolean
On Error GoTo ErrHandle
   Dim i As Long
   Dim j As Long
   Dim k As Long
   Dim pCurY As Long
   Dim pformat As String
   Dim pformatSum As String
   
   Dim pData As String
   Dim pcol() As Long
   Dim pDOHCount As Long
   Dim pSumCount As Long
   Dim pOldDoh As String
   Dim pOldOrg As String
   Dim eqTypeCode As String
   
   PrintReport = False
   Call E2_RepEMSR203
   pformatSum = "<16|<55|>54|>6;"
   With mVSP
      .Orientation = orLandscape
      .MarginLeft = G_MARGINLEFT
      .MarginRight = G_MARGINRIGHT
      .MarginBottom = G_MARGINBOTTOM
      .MarginTop = G_MARGINTOP
      .FontSize = 10
      flaglastrec = False
      flgsave_pr_Head = True
      mCurrentIndex = 1
      pOldDoh = mAgrd.data(1, C_EQ_TYPE_CODE)
      
      .StartDoc
      pDOHCount = 0
      flgsave_pr_Head = False
      For i = 1 To mAgrd.ItemCount
         mCurrentIndex = i
         If pOldDoh <> mAgrd.data(i, C_EQ_TYPE_CODE) Then
            mVSP.FontBold = True
            .TableBorder = tbNone
            eqTypeCode = mAgrd.data(mCurrentIndex - 1, C_EQ_TYPE_CODE)
            
            .ForceExportData = False
            Call mVSP.AddTable(pformatSum, "", "รวมเครื่องจักรกลรหัส " & eqTypeCode & ": |" & Format$(pDOHCount, "#,##0") & " รายการ|โดยรวม " & eqTypeCode & " (%)|-;", pcol())
            .ForceExportData = True
            
            pOldDoh = mAgrd.data(i, C_EQ_TYPE_CODE)
            pDOHCount = 0
            pOldOrg = ""
            mVSP.NewPage
         End If
        
         'pformat = "^10|^6|>7|>6|>7|>7|>6|>7|>8|>7|>6|>7|>6|>5|>6|>5|>5|>6|>7|>7|>7|>6;"
         pformat = "^10|^6|>7|>6|>7|>7|>6|>7|>7|>7|>6|>7|>6|>5|>6|>5|>6|>6|>7|>6|>7|>6;"
         pData = Format_Machine(mAgrd.data(i, C_DOH_NO)) & "|" & _
         Format_Org(mAgrd.data(i, C_ORG_CODE)) & "|" & _
         modUtil.FormatNumberEx(mAgrd.data(i, C_TOTAL_W), 0, True, "-") & "|" & _
         modUtil.FormatNumberEx(mAgrd.data(i, C_TOTAL_M), 0, True, "-") & "|" & _
         modUtil.FormatNumberEx(mAgrd.data(i, C_TOTAL_C), 0, True, "-") & "|" & _
         modUtil.FormatNumberEx(mAgrd.data(i, C_TOTAL_V), 0, True, "-") & "|" & _
         modUtil.FormatNumberEx(mAgrd.data(i, C_TOTAL_O), 0, True, "-") & "|" & _
         modUtil.FormatNumberEx(mAgrd.data(i, C_TOTAL_F), 0, True, "-") & "|" & _
         modUtil.FormatNumberEx(mAgrd.data(i, C_TOTAL_R), 0, True, "-") & "|" & _
         modUtil.FormatNumberEx(mAgrd.data(i, C_TOTAL_S), 0, True, "-") & "|" & _
         modUtil.FormatNumberEx(mAgrd.data(i, C_TOTAL_N), 0, True, "-") & "|" & _
         modUtil.FormatNumberEx(mAgrd.data(i, C_TOTAL_U), 0, True, "-") & "|" & _
         modUtil.FormatNumberEx(mAgrd.data(i, C_TOTAL_Y), 0, True, "-") & "|" & _
         modUtil.FormatNumberEx(mAgrd.data(i, C_PERCENT_W), 2, True, "-") & "|" & _
         modUtil.FormatNumberEx(mAgrd.data(i, C_PERCENT_F), 2, True, "-") & "|" & _
         modUtil.FormatNumberEx(mAgrd.data(i, C_PERCENT_R), 2, True, "-") & "|" & _
         modUtil.FormatNumberEx(mAgrd.data(i, C_PERCENT_S), 2, True, "-") & "|" & _
         modUtil.FormatNumberEx(mAgrd.data(i, C_PERCENT_N), 2, True, "-") & "|" & _
         modUtil.FormatNumberEx(mAgrd.data(i, C_PERCENT_U), 2, True, "-") & "|" & _
         modUtil.FormatNumberEx(mAgrd.data(i, C_PERCENT_Y), 2, True, "-") & "|" & _
         mAgrd.data(i, C_STD_TIME) & "|" & _
         modUtil.FormatNumberEx(mAgrd.data(i, C_UTILIZATION), 2, True, "-") & ";"
         pCurY = .currentY
         .TableBorder = tbBoxColumns
         mVSP.FontBold = False
         Call mVSP.AddExportCol(mAgrd.data(mCurrentIndex, C_EQ_TYPE_CODE) & " [" & mAgrd.data(mCurrentIndex, C_EQ_TYPE_NAME) & "]")
         'Call mvsp.AddTable(pformat, "", pData, pcol(), , , , , , , True)
         Call .AddTable_MAdj(pformat, pData, pcol(), "0|0|0|0|0|0|0|0|0|0|0|0|0|0.8|0.8|0.8|0.8|0.8|0.8|0.8|0|0.8|;")
         flgsave_pr_Head = True
         pDOHCount = pDOHCount + 1
         pSumCount = pSumCount + 1
      Next i
      
      mVSP.FontBold = True
      .TableBorder = tbNone
      eqTypeCode = mAgrd.data(mCurrentIndex, C_EQ_TYPE_CODE)
      
      .ForceExportData = False
      Call mVSP.AddTable(pformatSum, "", "รวมเครื่องจักรกลรหัส " & eqTypeCode & ":|" & Format$(pDOHCount, "#,##0") & " รายการ|โดยรวม " & eqTypeCode & " (%)|-;", pcol())
      .ForceExportData = True
      
      Call mVSP.AddTable(pformatSum, "", "รวมเครื่องจักรกลทั้งหมด:" & "|" & Format$(pSumCount, "#,##0") & " รายการ|โดยรวมทั้งหมด (%)|-;", pcol())
      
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
End Function

