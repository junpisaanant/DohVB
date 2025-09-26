VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSR218"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME As String = "clsRptEMSR218"
Private Const C_REPORT_NO As String = "EMSR218"
Private WithEvents mvsp  As SVSP
Attribute mvsp.VB_VarHelpID = -1
Private mAgrd As CgrdArray
Private mAgrdSum As CgrdArray
Private mReportCondition As String
Private mSendDate As String
   
   
'##### Return column from Service #####'
Private Enum eCol
   cRECORD_ORDER_NO = 0
   cSEND_DATE
   cSIGN_CREATE_NAME
   cSIGN_CREATE_POS
   cSIGN_VERIFY_NAME
   cSIGN_VERIFY_POS
   cRENTER_CODE
   cDOC_NO
   cRENTER_FULL_NAME
   cRENT_DOC_DESC
   cVAT_PERCENT_DESC
   cCOLUMN_1
   cCOLUMN_2
   cORDER_NO
   cCOLUMN_3
   cCOLUMN_4
   cCOLUMN_5
   cCOLUMN_6
   cCOLUMN_7
   cCOLUMN_8
   cCOLUMN_9
   cCOLUMN_10
   cCOLUMN_11
   cCOLUMN_12
   cCOLUMN_13
   cCOLUMN_14
   cCOLUMN_15
   cCOLUMN_16
   cCOLUMN_17
   cCOLUMN_18
   cCOLUMN_19
   cCOLUMN_20
   cSEND_NO
End Enum

Private Enum eColSum
   cSEND_DATE_2 = 0
   cSEND_NO_2
   cRENTER_CODE_2
   cRENTER_FULL_NAME_2
   cRENT_MONEY_NAME_2
   cDOC_NO_2
   cDOC_DATE_2
   cDOH_NO_2
   cSUM_TOT_2
End Enum

Private Const C_COLUMN_COUNT = eCol.cSEND_NO + 1
Private Const C_COLUMN_COUNT_DTL = eColSum.cSUM_TOT_2 + 1


Private FORMAT_TABLE_HEAD_GROUP As String
Private FORMAT_TABLE1_HEADER As String
Private FORMAT_TABLE1_DATA As String
Private FORMAT_TABLE1_SUMMARY As String

Private FORMAT_TABLE1_SIGN As String
Private FORMAT_TABLE2_HEADER As String
Private FORMAT_TABLE2_DATA As String
Private FORMAT_TABLE2_SUMMARY As String

Private Enum eCurrentDataSet
   DataDetail = 0
   DataSummary
End Enum

Private mCurrentDataSet As Integer
Private mCurrentIndex As Long
Private mCurrentIndexSum As Long

Private mSEND_DATE_FR As String
Private mSEND_DATE_TO As String
Private mRENT_ORG_ID As Long
Private mRENT_ORG_CODE As String
Private mRENT_ORG_NAME As String
Private mSEND_NO As String
Private mINV_FLAG As String

Private REPORT_NAME As String

Private flaglastrec As Boolean
Private flgsave_pr_Head As Boolean

Public Property Let INV_FLAG(pValue As String)
   mINV_FLAG = pValue
End Property

Public Property Let SEND_NO(pValue As String)
   mSEND_NO = pValue
End Property

Public Property Let LET_REPORT_NAME(pValue As String)
   REPORT_NAME = pValue
End Property

Public Property Let LET_VSP(pValue As SVSP)
   Set mvsp = pValue
End Property

Public Property Let LET_SEND_DATE_FR(pValue As String)
   mSEND_DATE_FR = pValue
End Property

Public Property Let LET_SEND_DATE_TO(pValue As String)
   mSEND_DATE_TO = pValue
End Property

Public Property Let LET_RENT_ORG_ID(pValue As Long)
   mRENT_ORG_ID = pValue
End Property

Public Property Let LET_RENT_ORG_CODE(pValue As String)
   mRENT_ORG_CODE = pValue
End Property

Public Property Let LET_RENT_ORG_NAME(pValue As String)
   mRENT_ORG_NAME = pValue
End Property

Private Sub PrintHeaderTable()
On Error GoTo ErrHandle

   Dim blnFBold As Boolean
   Dim lngFSize As Long
   Dim tblBorder As TableBorderSettings
   Dim pcol() As Long
   Dim pformat As String
   Dim pData As String
   Dim pCurY As Long

   With mvsp
      lngFSize = .FontSize
      blnFBold = .FontBold
      tblBorder = .TableBorder

      .FontBold = G_FONTBOLDHEADER
      .FontName = G_FONTNAMEHEADER
      .FontSize = 9

      pformat = FORMAT_TABLE_HEAD_GROUP
      pData = "|" & _
              "ผู้เช่า : " & mAgrd.data(mCurrentIndex, eCol.cRENTER_CODE) & _
              " [" & Trim$(mAgrd.data(mCurrentIndex, eCol.cRENTER_FULL_NAME)) & "]" & _
              ";"
      mvsp.TableBorder = tbNone
      If Trim$(mAgrd.data(mCurrentIndex, eCol.cRENTER_FULL_NAME)) <> "" Then Call mvsp.AddTable(pformat, "", pData, pcol)

      .TableBorder = tbColumns

      pCurY = .currentY 'เก็บ Y สำหรับวาดเส้น
      .DrawLine .MarginLeft, pCurY, .PageWidth - .MarginRight, pCurY

      .FontSize = 9
      pformat = FORMAT_TABLE1_HEADER
      .currentY = pCurY 'กำหนด Y ที่จะวาดตาราง

      'pData = "หมายเลข|ประเภท|จำนวน (เดือน/|ค่าเช่า|ค่าเช่า|งาน|งาน|งาน|งาน|งาน|ค่าเช่า|ค่าเช่า|ค่าเช่า|ค่าเช่า|ค่าเช่า|รวมค่าเช่า|ค่าพนักงาน|ค่าปรับ"
      pData = "หมายเลข|ประเภท|จำนวน (เดือน/|ค่าเช่า|ค่าเช่า|งาน|งาน|งาน|งาน|งาน|ชั่วโมง|ค่าเช่า||ค่าเช่า|ค่าเช่า|ค่าเช่า|ค่าเช่า|ค่าเช่า|รวมค่าเช่า|ค่าพนักงาน|ค่าปรับ"
      Call .AddTable(pformat, "", pData, pcol)

      'pData = "เครื่องจักรกล|ค่าเช่า|สัปดาห์/วัน/ชม.)|จากวันที่|ถึงวันที่|W|C|V|O|S|งานตาม|ฉุกเฉิน/|งานอื่นๆ|งาน|รองาน||ขับ/ควบคุม|"
      pData = "เครื่องจักรกล|ค่าเช่า|สัปดาห์/วัน/ชม.)|จากวันที่|ถึงวันที่|W|C|V|O|S|ที่ทำงาน|ที่ทำงาน||งานตาม|ฉุกเฉิน/|งานอื่นๆ|งาน|รองาน||ขับ/ควบคุม|"
      Call .AddTable(pformat, "", pData, pcol)

      'pData = "||||||||||หน้าที่ปกติ|สาธารณะ|ของกรม|นอกกรมฯ|ระหว่างเช่า|||"
      pData = "||||||||||เกินเวลา|เกินเวลา||หน้าที่ปกติ|สาธารณะ|ของกรม|นอกกรมฯ|ระหว่างเช่า|||"
      Call .AddTable(pformat, "", pData, pcol)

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

Private Sub PrintHeaderTableSum()
On Error GoTo ErrHandle

   Dim blnFBold As Boolean
   Dim lngFSize As Long
   Dim tblBorder As TableBorderSettings
   Dim pcol() As Long
   Dim pformat As String
   Dim pData As String
   Dim pCurY As Long

   With mvsp
      lngFSize = .FontSize
      blnFBold = .FontBold
      tblBorder = .TableBorder

      .FontBold = G_FONTBOLDHEADER
      .FontName = G_FONTNAMEHEADER
      .FontSize = G_FONTSIZEHEADER
      .FontBold = True
      
      pformat = FORMAT_TABLE_HEAD_GROUP
      pData = "|สัญญาเช่าที่เก็บเงินคลังจังหวัด;"
      .TableBorder = tbNone
      Call mvsp.AddTable(pformat, "", pData, pcol)

      pCurY = .currentY 'เก็บ Y สำหรับวาดเส้น
      .DrawLine .MarginLeft, pCurY, .PageWidth - .MarginRight, pCurY
      
      pformat = FORMAT_TABLE2_HEADER
      .TableBorder = tbColumns
      .currentY = pCurY
      
      pData = "ลำดับที่|ผู้เช่า|เงินที่ได้รับจัดสรร|เลขที่สัญญาเช่า|ลงวันที่|หมายเลขเครื่องจักรกล|จำนวนเงิน (บาท)"
      Call .AddTable(pformat, "", pData, pcol)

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
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeaderTableSum")
   Err.Raise gErrhandler.LastErrNo, "PrintHeaderTableSum", gErrhandler.LastErrMsg
End Sub

Private Sub Class_Initialize()
On Error GoTo ErrHandle

   Set mAgrd = New CgrdArray
   mAgrd.init (C_COLUMN_COUNT)

   Set mAgrdSum = New CgrdArray
   mAgrdSum.init (C_COLUMN_COUNT_DTL)
   
   mCurrentDataSet = eCurrentDataSet.DataDetail
   mCurrentIndex = 1

   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Class_Initialize")
   Err.Raise gErrhandler.LastErrNo, "Class_Initialize", gErrhandler.LastErrMsg
End Sub

Private Sub Class_Terminate()
On Error GoTo ErrHandle

   Set mAgrd = Nothing
   Set mAgrdSum = Nothing

   Exit Sub

ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "Class_Terminate")
    Err.Raise gErrhandler.LastErrNo, "Class_Terminate", gErrhandler.LastErrMsg
End Sub

Private Sub mVSP_EndPage()
On Error GoTo ErrHandle

   mvsp.CancelPrintFile = mvsp.SaveFile And Not flaglastrec

   Call PrintFooterGlobal(mvsp, C_REPORT_NO)

   mvsp.CancelPrintFile = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_EndPage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_EndPage", gErrhandler.LastErrMsg
End Sub

Private Sub mVSP_NewPage()
On Error GoTo ErrHandle

   mvsp.CancelPrintFile = mvsp.SaveFile And IIf(mvsp.CurrentPage > 1, True, False)
   
   Dim mCol() As Long
   If mCurrentDataSet = eCurrentDataSet.DataDetail Then
'      Call PrintHeaderGlobal(mVSP, REPORT_NAME, modUtil.FormatOrgCodeName(mRENT_ORG_CODE, mRENT_ORG_NAME) & " วันที่ " & modDate.ThaiDate(mAgrdSum.data(mCurrentIndexSum, eColSum.cSEND_DATE_2)), "", , True, , "<25|^50|>25;")
       Call PrintHeaderGlobal(mvsp, REPORT_NAME, modUtil.FormatOrgCodeName(mRENT_ORG_CODE, mRENT_ORG_NAME) & " วันที่ " & modDate.ThaiDate(mSendDate), "", , True, , "<25|^50|>25;")
      
      If mReportCondition <> "" Then
         mvsp.TableBorder = tbNone
         'Call mVSP.AddTable_MAdj("100|;", mReportCondition & "|;", mCol, "0.95")
         mvsp.TableBorder = tbAll
      End If
      
      Call PrintHeaderTable
   Else
'      Call PrintHeaderGlobal(mVSP, REPORT_NAME, modUtil.FormatOrgCodeName(mRENT_ORG_CODE, mRENT_ORG_NAME) & " วันที่ " & modDate.ThaiDate(mAgrdSum.data(mCurrentIndexSum, eColSum.cSEND_DATE_2)), "", , True, , "<25|^50|>25;")
      Call PrintHeaderGlobal(mvsp, REPORT_NAME, modUtil.FormatOrgCodeName(mRENT_ORG_CODE, mRENT_ORG_NAME) & " วันที่ " & modDate.ThaiDate(mSendDate), "", , True, , "<25|^50|>25;")
      
      If mReportCondition <> "" Then
         mvsp.TableBorder = tbNone
         'Call mVSP.AddTable_MAdj("100|;", mReportCondition & "|;", mCol, "0.95")
         mvsp.TableBorder = tbAll
      End If
      Call PrintHeaderTableSum
   End If

   mvsp.CancelPrintFile = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_NewPage")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function GetData() As Boolean
On Error GoTo ErrHandle
   GetData = False

   Dim pSASDIN As Long
   Dim pSASDOUT As Long
   Dim sData As String
   Dim sOutput As String
   Dim i As Long
   Dim pData() As String
   Dim pMsg As String
   Dim lngRowCount As Long
   Dim lngColCount As Long

   pSASDIN = gSASc.SASDAlloc

   With frmEMSS225
      If .mskDate(4).Text <> ClearMskEd(.mskDate(4)) And .mskDate(7).Text <> ClearMskEd(.mskDate(7)) And .mskDate(1).Text <> .mskDate(7).Text Then
         mReportCondition = mReportCondition & " วันที่ จาก " & .mskDate(4).Text & " ถึง "
         mReportCondition = mReportCondition & .mskDate(7).Text
      ElseIf .mskOrgCode(4).Text <> ClearMskEd(.mskOrgCode(4)) Then
         mReportCondition = mReportCondition & " วันที่ " & .mskDate(4).Text
      End If
      
            
      If .mskOrgCode(16).Text <> ClearMskEd(.mskOrgCode(16)) Then
         mReportCondition = mReportCondition & " ,ศูนย์เครื่องจักรกล " & .mskOrgCode(16).Text & " "
         mReportCondition = mReportCondition & " " & .txtOrgName(16).Text
      End If
      
      If .cboInvFlag.Text <> "" Then
         mReportCondition = mReportCondition & " ,สถานะ " & .cboInvFlag.Text
      End If
      
   End With
   
   If mReportCondition <> "" Then
      mReportCondition = "เงื่อนไข :  " & mReportCondition
   End If
   
   

   If Not SASDClear(gSASc, pSASDIN) Then GoTo BEFORE_EXIT

   '##### input Data #####'
   If Not SASDAddVar(gSASc, pSASDIN, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASDIN, "SEND_DATE_FR", mSEND_DATE_FR) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASDIN, "SEND_DATE_TO", mSEND_DATE_TO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASDIN, "RENT_ORG_ID", mRENT_ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASDIN, "SEND_NO", mSEND_NO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASDIN, "INV_FLAG", mINV_FLAG) Then GoTo BEFORE_EXIT

   If Not CallService(gSASc, "E2_RepEMSR218", pSASDIN, pSASDOUT, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT


   '##### Check Data #####'
   sData = gSASc.SASDGetValue(pSASDOUT, "RET_CODE")
   pMsg = gSASc.SASDGetValue(pSASDOUT, "RET_MSG")
   If Not SASDShow_Return_Get(gSASc, pSASDOUT) Then GoTo BEFORE_EXIT


   '##### Data Output 1 #####'
   lngRowCount = val(SASDGetValue(gSASc, pSASDOUT, "ROW_COUNT"))
   lngColCount = val(SASDGetValue(gSASc, pSASDOUT, "COL_COUNT"))

   Dim cls As clsPipeData
   Set cls = New clsPipeData

   If Not cls.init(gSASc, Enum_PipeType.ColumnPipe, lngRowCount, C_COLUMN_COUNT, pSASDOUT) Then
      GoTo BEFORE_EXIT
   End If

   Call cls.SetValue(eCol.cRECORD_ORDER_NO, "RECORD_ORDER_NO")
   Call cls.SetValue(eCol.cSEND_DATE, "SEND_DATE")
   Call cls.SetValue(eCol.cSIGN_CREATE_NAME, "SIGN_CREATE_NAME")
   Call cls.SetValue(eCol.cSIGN_CREATE_POS, "SIGN_CREATE_POS")
   Call cls.SetValue(eCol.cSIGN_VERIFY_NAME, "SIGN_VERIFY_NAME")
   Call cls.SetValue(eCol.cSIGN_VERIFY_POS, "SIGN_VERIFY_POS")
   Call cls.SetValue(eCol.cRENTER_CODE, "RENTER_CODE")
   Call cls.SetValue(eCol.cDOC_NO, "DOC_NO")
   Call cls.SetValue(eCol.cRENTER_FULL_NAME, "RENTER_FULL_NAME")
   Call cls.SetValue(eCol.cRENT_DOC_DESC, "RENT_DOC_DESC")
   Call cls.SetValue(eCol.cVAT_PERCENT_DESC, "VAT_PERCENT_DESC")
   Call cls.SetValue(eCol.cCOLUMN_1, "COLUMN_1")
   Call cls.SetValue(eCol.cCOLUMN_2, "COLUMN_2")
   Call cls.SetValue(eCol.cORDER_NO, "ORDER_NO")
   Call cls.SetValue(eCol.cCOLUMN_3, "COLUMN_3")
   Call cls.SetValue(eCol.cCOLUMN_4, "COLUMN_4")
   Call cls.SetValue(eCol.cCOLUMN_5, "COLUMN_5")
   Call cls.SetValue(eCol.cCOLUMN_6, "COLUMN_6")
   Call cls.SetValue(eCol.cCOLUMN_7, "COLUMN_7")
   Call cls.SetValue(eCol.cCOLUMN_8, "COLUMN_8")
   Call cls.SetValue(eCol.cCOLUMN_9, "COLUMN_9")
   Call cls.SetValue(eCol.cCOLUMN_10, "COLUMN_10")
   Call cls.SetValue(eCol.cCOLUMN_11, "COLUMN_11")
   Call cls.SetValue(eCol.cCOLUMN_12, "COLUMN_12")
   Call cls.SetValue(eCol.cCOLUMN_13, "COLUMN_13")
   Call cls.SetValue(eCol.cCOLUMN_14, "COLUMN_14")
   Call cls.SetValue(eCol.cCOLUMN_15, "COLUMN_15")
   Call cls.SetValue(eCol.cCOLUMN_16, "COLUMN_16")
   Call cls.SetValue(eCol.cCOLUMN_17, "COLUMN_17")
   Call cls.SetValue(eCol.cCOLUMN_18, "COLUMN_18")
   Call cls.SetValue(eCol.cCOLUMN_19, "COLUMN_19")
   Call cls.SetValue(eCol.cCOLUMN_20, "COLUMN_20")
   Call cls.SetValue(eCol.cSEND_NO, "SEND_NO")

   mAgrd.Clear
   For i = 0 To lngRowCount - 1
      ReDim pData(C_COLUMN_COUNT - 1) As String

      pData(eCol.cRECORD_ORDER_NO) = cls.GetValue(eCol.cRECORD_ORDER_NO)
      pData(eCol.cSEND_DATE) = cls.GetValue(eCol.cSEND_DATE)
      pData(eCol.cSIGN_CREATE_NAME) = cls.GetValue(eCol.cSIGN_CREATE_NAME)
      pData(eCol.cSIGN_CREATE_POS) = cls.GetValue(eCol.cSIGN_CREATE_POS)
      pData(eCol.cSIGN_VERIFY_NAME) = cls.GetValue(eCol.cSIGN_VERIFY_NAME)
      pData(eCol.cSIGN_VERIFY_POS) = cls.GetValue(eCol.cSIGN_VERIFY_POS)
      pData(eCol.cRENTER_CODE) = cls.GetValue(eCol.cRENTER_CODE)
      pData(eCol.cDOC_NO) = cls.GetValue(eCol.cDOC_NO)
      pData(eCol.cRENTER_FULL_NAME) = cls.GetValue(eCol.cRENTER_FULL_NAME)
      pData(eCol.cRENT_DOC_DESC) = cls.GetValue(eCol.cRENT_DOC_DESC)
      pData(eCol.cVAT_PERCENT_DESC) = cls.GetValue(eCol.cVAT_PERCENT_DESC)
      pData(eCol.cCOLUMN_1) = cls.GetValue(eCol.cCOLUMN_1)
      pData(eCol.cCOLUMN_2) = cls.GetValue(eCol.cCOLUMN_2)
      pData(eCol.cORDER_NO) = cls.GetValue(eCol.cORDER_NO)
      pData(eCol.cCOLUMN_3) = cls.GetValue(eCol.cCOLUMN_3)
      pData(eCol.cCOLUMN_4) = cls.GetValue(eCol.cCOLUMN_4)
      pData(eCol.cCOLUMN_5) = cls.GetValue(eCol.cCOLUMN_5)
      pData(eCol.cCOLUMN_6) = cls.GetValue(eCol.cCOLUMN_6)
      pData(eCol.cCOLUMN_7) = cls.GetValue(eCol.cCOLUMN_7)
      pData(eCol.cCOLUMN_8) = cls.GetValue(eCol.cCOLUMN_8)
      pData(eCol.cCOLUMN_9) = cls.GetValue(eCol.cCOLUMN_9)
      pData(eCol.cCOLUMN_10) = cls.GetValue(eCol.cCOLUMN_10)
      pData(eCol.cCOLUMN_11) = cls.GetValue(eCol.cCOLUMN_11)
      pData(eCol.cCOLUMN_12) = cls.GetValue(eCol.cCOLUMN_12)
      pData(eCol.cCOLUMN_13) = cls.GetValue(eCol.cCOLUMN_13)
      pData(eCol.cCOLUMN_14) = cls.GetValue(eCol.cCOLUMN_14)
      pData(eCol.cCOLUMN_15) = cls.GetValue(eCol.cCOLUMN_15)
      pData(eCol.cCOLUMN_16) = cls.GetValue(eCol.cCOLUMN_16)
      pData(eCol.cCOLUMN_17) = cls.GetValue(eCol.cCOLUMN_17)
      pData(eCol.cCOLUMN_18) = cls.GetValue(eCol.cCOLUMN_18)
      pData(eCol.cCOLUMN_19) = cls.GetValue(eCol.cCOLUMN_19)
      pData(eCol.cCOLUMN_20) = cls.GetValue(eCol.cCOLUMN_20)
      pData(eCol.cSEND_NO) = cls.GetValue(eCol.cSEND_NO)

      Call mAgrd.Add(pData())
   Next i


   '##### Data Output 2 #####'
   lngRowCount = val(SASDGetValue(gSASc, pSASDOUT, "ROW_COUNT_2"))
   lngColCount = val(SASDGetValue(gSASc, pSASDOUT, "COL_COUNT_2"))

   If lngRowCount <= 0 Then GoTo RETURN_TRUE

   Set cls = New clsPipeData

   If Not cls.init(gSASc, Enum_PipeType.ColumnPipe, lngRowCount, C_COLUMN_COUNT_DTL, pSASDOUT) Then
      GoTo BEFORE_EXIT
   End If

   Call cls.SetValue(eColSum.cSEND_DATE_2, "SEND_DATE_2")
   Call cls.SetValue(eColSum.cSEND_NO_2, "SEND_NO_2")
   Call cls.SetValue(eColSum.cRENTER_CODE_2, "RENTER_CODE_2")
   Call cls.SetValue(eColSum.cRENTER_FULL_NAME_2, "RENTER_FULL_NAME_2")
   Call cls.SetValue(eColSum.cRENT_MONEY_NAME_2, "RENT_MONEY_NAME_2")
   Call cls.SetValue(eColSum.cDOC_NO_2, "DOC_NO_2")
   Call cls.SetValue(eColSum.cDOC_DATE_2, "DOC_DATE_2")
   Call cls.SetValue(eColSum.cDOH_NO_2, "DOH_NO_2")
   Call cls.SetValue(eColSum.cSUM_TOT_2, "SUM_TOT_2")

   mAgrdSum.Clear
   For i = 0 To lngRowCount - 1
      ReDim pData(C_COLUMN_COUNT_DTL - 1) As String

      pData(eColSum.cSEND_DATE_2) = cls.GetValue(eColSum.cSEND_DATE_2)
      pData(eColSum.cSEND_NO_2) = cls.GetValue(eColSum.cSEND_NO_2)
      pData(eColSum.cRENTER_CODE_2) = cls.GetValue(eColSum.cRENTER_CODE_2)
      pData(eColSum.cRENTER_FULL_NAME_2) = cls.GetValue(eColSum.cRENTER_FULL_NAME_2)
      pData(eColSum.cRENT_MONEY_NAME_2) = cls.GetValue(eColSum.cRENT_MONEY_NAME_2)
      pData(eColSum.cDOC_NO_2) = cls.GetValue(eColSum.cDOC_NO_2)
      pData(eColSum.cDOC_DATE_2) = cls.GetValue(eColSum.cDOC_DATE_2)
      pData(eColSum.cDOH_NO_2) = cls.GetValue(eColSum.cDOH_NO_2)
      pData(eColSum.cSUM_TOT_2) = cls.GetValue(eColSum.cSUM_TOT_2)

      Call mAgrdSum.Add(pData())
   Next i

RETURN_TRUE:
   GetData = True
   Call gSASc.SASDFree(pSASDIN)

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   Err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Function

Public Function PrintReport() As Boolean
On Error GoTo ErrHandle

   Dim i As Long
   Dim seqData2 As Integer
   
   Dim currentSendDate_No As String
   Dim lastSendDate_No As String
   Dim currentContractNo As String
   Dim lastContractNo As String
   Dim sCheckRepeatData2 As String
   Dim dataType As String
   
   Dim cntContract As Integer
   Dim cntDoh As Integer
   Dim dSummaryType2() As Double
   Dim dSummaryType3() As Double
   Dim dSummaryType4() As Double
   Dim dSummaryType5() As Double
   Dim dSummaryType6() As Double
   Dim dSummaryType7() As Double
   Dim dSumPart2 As Double
   
   Dim currentRenterName_MoneyType As String
   
   FORMAT_TABLE_HEAD_GROUP = "<1|<99;"
   FORMAT_TABLE1_HEADER = "^60|^50|^70|^60|^60|^30|^30|^30|^30|^30|^40|^50|  ^2|    ^60|^60|^60|^60|^60|^60|^60|^60;"
   FORMAT_TABLE1_DATA = "^60|^50|>70|^60|^60|>30|>30|>30|>30|>30|>40|>50|   ^2|    >60|>60|>60|>60|>60|>60|>60|>60;"
   FORMAT_TABLE1_SUMMARY = ">540|    >2|     >60|>60|>60|>60|>60|>60|>60|>60;"
   
   FORMAT_TABLE1_SIGN = "<34|>6|^20|<6|>6|^20|<8;"
   FORMAT_TABLE2_HEADER = "^6|^24|^18|^18|^8|^12|^14;"
   FORMAT_TABLE2_DATA = "^6|<24|<18|<18|^8|^12|>14;"
   FORMAT_TABLE2_SUMMARY = ">86|>14;"

   PrintReport = False
   Call GetData

   With mvsp
      .Orientation = orLandscape
      .MarginLeft = G_MARGINLEFT
      .MarginRight = G_MARGINRIGHT
      .MarginBottom = G_MARGINBOTTOM
      .MarginTop = G_MARGINTOP
      flaglastrec = False
      flgsave_pr_Head = True
      .FontSize = 9
      mCurrentIndex = 1
      mCurrentIndexSum = 1

      If mAgrd.ItemCount > 0 Then mSendDate = mAgrd.data(1, eCol.cSEND_DATE)

      .StartDoc
      flgsave_pr_Head = False
      
      currentSendDate_No = ""
      currentContractNo = ""
      cntContract = 0
      cntDoh = 0
      
      sCheckRepeatData2 = ""
      seqData2 = 0
      dSumPart2 = 0
      
      ReDim dSummaryType2(C_COLUMN_COUNT)
      ReDim dSummaryType3(C_COLUMN_COUNT)
      ReDim dSummaryType4(C_COLUMN_COUNT)
      ReDim dSummaryType5(C_COLUMN_COUNT)
      ReDim dSummaryType6(C_COLUMN_COUNT)
      ReDim dSummaryType7(C_COLUMN_COUNT)

      For i = 1 To mAgrd.ItemCount
         mCurrentIndex = i
         mSendDate = mAgrd.data(mCurrentIndex, eCol.cSEND_DATE)
         currentSendDate_No = mAgrd.data(mCurrentIndex, eCol.cSEND_DATE) & _
                              "_" & mAgrd.data(mCurrentIndex, eCol.cSEND_NO)
         currentContractNo = Trim$(mAgrd.data(mCurrentIndex, eCol.cRENT_DOC_DESC))
         
         If currentSendDate_No <> lastSendDate_No Then
            ' Summary last session
            If i > 1 Then
               ' Render summary
               Call RenderRenterSummary(cntContract, cntDoh, dSummaryType2, dSummaryType3, _
                                        dSummaryType4, dSummaryType5, dSummaryType6, dSummaryType7)
               
               ' Reset last session variables
               cntContract = 0
               cntDoh = 0
               ReDim dSummaryType2(C_COLUMN_COUNT)
               ReDim dSummaryType3(C_COLUMN_COUNT)
               ReDim dSummaryType4(C_COLUMN_COUNT)
               ReDim dSummaryType5(C_COLUMN_COUNT)
               ReDim dSummaryType6(C_COLUMN_COUNT)
               ReDim dSummaryType7(C_COLUMN_COUNT)


               
               ' Check and render data set 2
               If CheckDataGroup2(lastSendDate_No) Then
                  seqData2 = seqData2 + 1
                  
                  mCurrentDataSet = eCurrentDataSet.DataSummary
                  mvsp.NewPage
                  Call RenderDataPart2(seqData2, sCheckRepeatData2, dSumPart2)
                  
                  mCurrentIndexSum = mCurrentIndexSum + 1
                  
                  Do While CheckDataGroup2(lastSendDate_No)
                     seqData2 = seqData2 + 1
                     
                     Call RenderDataPart2(seqData2, sCheckRepeatData2, dSumPart2)
                     mCurrentIndexSum = mCurrentIndexSum + 1
                  Loop
                  
                  Call RenderDataSumPart2(dSumPart2)
               End If
               
               sCheckRepeatData2 = ""
               seqData2 = 0
               dSumPart2 = 0
               
               ' new page for data set 1
               mCurrentDataSet = eCurrentDataSet.DataDetail
               mvsp.NewPage
            End If
         End If
         
         If (currentContractNo <> lastContractNo) And (Trim$(currentContractNo) <> "") Then
            ' New contract group
            Call RenderContract
            cntContract = cntContract + 1
         End If
         
         dataType = mAgrd.data(mCurrentIndex, eCol.cRECORD_ORDER_NO)
         
         If dataType = "1" Then
            Call RenderData
            cntDoh = cntDoh + 1
         Else
            Call RenderDataSum(dataType, dSummaryType2, dSummaryType3, dSummaryType4, dSummaryType5, dSummaryType6, dSummaryType7)
         End If
         
         flgsave_pr_Head = True
         
         lastSendDate_No = currentSendDate_No
         lastContractNo = currentContractNo
      Next i
      
      mCurrentIndex = i
      Call RenderRenterSummary(cntContract, cntDoh, dSummaryType2, dSummaryType3, dSummaryType4, _
                               dSummaryType5, dSummaryType6, dSummaryType7)
      
      ' Check and render data set 2
      If CheckDataGroup2(lastSendDate_No) Then
         seqData2 = seqData2 + 1
         
         mCurrentDataSet = eCurrentDataSet.DataSummary
         mvsp.NewPage
         Call RenderDataPart2(seqData2, sCheckRepeatData2, dSumPart2)
         
         mCurrentIndexSum = mCurrentIndexSum + 1
         
         Do While CheckDataGroup2(lastSendDate_No)
            seqData2 = seqData2 + 1
            
            Call RenderDataPart2(seqData2, sCheckRepeatData2, dSumPart2)
            mCurrentIndexSum = mCurrentIndexSum + 1
         Loop
         
         Call RenderDataSumPart2(dSumPart2)
      End If
      
      flaglastrec = True
      mvsp.FontBold = True
      
      .EndDoc
      
   End With
   
   Call RenderPageNumber

   PrintReport = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintReport")
   Err.Raise gErrhandler.LastErrNo, "PrintReport", gErrhandler.LastErrMsg
End Function

Private Sub RenderContract()
On Error GoTo ErrHandle
   Dim pformat As String
   Dim pData As String
   Dim pcol() As Long

   pformat = FORMAT_TABLE_HEAD_GROUP
   pData = "|" & _
           mAgrd.data(mCurrentIndex, eCol.cRENT_DOC_DESC) & _
           ";"
   
   With mvsp
      .TableBorder = tbBox
      Call mvsp.AddTable(pformat, "", pData, pcol())
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "RenderContract")
   Err.Raise gErrhandler.LastErrNo, "RenderContract", gErrhandler.LastErrMsg
End Sub

Private Sub RenderData()
On Error GoTo ErrHandle
   Dim pformat As String
   Dim pData As String
   Dim pcol() As Long

   pformat = FORMAT_TABLE1_DATA
   
   pData = modUtil.Format_Machine(mAgrd.data(mCurrentIndex, eCol.cCOLUMN_1)) & _
           "|" & mAgrd.data(mCurrentIndex, eCol.cCOLUMN_2) & _
           "|" & mAgrd.data(mCurrentIndex, eCol.cCOLUMN_3) & _
           "|" & modDate.ThaiDate(mAgrd.data(mCurrentIndex, eCol.cCOLUMN_4)) & _
           "|" & modDate.ThaiDate(mAgrd.data(mCurrentIndex, eCol.cCOLUMN_5)) & _
           "|" & modUtil.FormatNumberEx(mAgrd.data(mCurrentIndex, eCol.cCOLUMN_6), 0) & _
           "|" & modUtil.FormatNumberEx(mAgrd.data(mCurrentIndex, eCol.cCOLUMN_7), 0) & _
           "|" & modUtil.FormatNumberEx(mAgrd.data(mCurrentIndex, eCol.cCOLUMN_8), 0) & _
           "|" & modUtil.FormatNumberEx(mAgrd.data(mCurrentIndex, eCol.cCOLUMN_9), 0) & _
           "|" & modUtil.FormatNumberEx(mAgrd.data(mCurrentIndex, eCol.cCOLUMN_10), 0) & _
           "|" & modUtil.FormatNumberEx(mAgrd.data(mCurrentIndex, eCol.cCOLUMN_11), 0) & _
           "|" & modUtil.FormatNumberEx(mAgrd.data(mCurrentIndex, eCol.cCOLUMN_12)) & _
           "|" & _
           "|" & modUtil.FormatNumberEx(mAgrd.data(mCurrentIndex, eCol.cCOLUMN_13)) & _
           "|" & modUtil.FormatNumberEx(mAgrd.data(mCurrentIndex, eCol.cCOLUMN_14)) & _
           "|" & modUtil.FormatNumberEx(mAgrd.data(mCurrentIndex, eCol.cCOLUMN_15)) & _
           "|" & modUtil.FormatNumberEx(mAgrd.data(mCurrentIndex, eCol.cCOLUMN_16)) & _
           "|" & modUtil.FormatNumberEx(mAgrd.data(mCurrentIndex, eCol.cCOLUMN_17)) & _
           "|" & modUtil.FormatNumberEx(mAgrd.data(mCurrentIndex, eCol.cCOLUMN_18)) & _
           "|" & modUtil.FormatNumberEx(mAgrd.data(mCurrentIndex, eCol.cCOLUMN_19), 0) & _
           "|" & modUtil.FormatNumberEx(mAgrd.data(mCurrentIndex, eCol.cCOLUMN_20), 0) & _
           ";"
   
   With mvsp
      .TableBorder = tbBoxColumns
      .FontBold = False
      Call mvsp.AddTable(pformat, "", pData, pcol())
   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "RenderData")
   Err.Raise gErrhandler.LastErrNo, "RenderData", gErrhandler.LastErrMsg
End Sub

Private Sub RenderRenterSummary(ByVal pContractCnt As Integer, ByVal pDohCnt As Integer, _
                               ByRef pSummary2() As Double, ByRef pSummary3() As Double, _
                               ByRef pSummary4() As Double, ByRef pSummary5() As Double, _
                               ByRef pSummary6() As Double, ByRef pSummary7() As Double _
                              )
On Error GoTo ErrHandle
   Dim pformat As String
   Dim pData As String
   Dim pcol() As Long
   Dim texHi As Double
   Dim pLastY As Double
   Dim tmpFontSize As Integer
   Dim tmpPenStyle As PenStyleSettings
   Dim tmpGapUnderCharacter As Long
   tmpGapUnderCharacter = 75
   
   
   mvsp.TableBorder = tbNone
   pformat = FORMAT_TABLE_HEAD_GROUP
   
   texHi = 0
   
   pData = "|" & _
           "รวม " & pContractCnt & " สัญญา, " & pDohCnt & " เครื่อง/คัน" & _
           ";"
   Call CalTable(mvsp, pcol, pformat, pData, texHi)

   mvsp.TableBorder = tbAll
   pformat = FORMAT_TABLE1_SUMMARY

   pData = "รวมค่าเช่าตามงวด (ทุกสัญญา)" & _
            "|" & _
            "|" & modUtil.FormatNumberEx(pSummary2(eCol.cCOLUMN_13)) & _
            "|" & modUtil.FormatNumberEx(pSummary2(eCol.cCOLUMN_14)) & _
            "|" & modUtil.FormatNumberEx(pSummary2(eCol.cCOLUMN_15)) & _
            "|" & modUtil.FormatNumberEx(pSummary2(eCol.cCOLUMN_16)) & _
            "|" & modUtil.FormatNumberEx(pSummary2(eCol.cCOLUMN_17)) & _
            "|" & modUtil.FormatNumberEx(pSummary2(eCol.cCOLUMN_18)) & _
            "|" & modUtil.FormatNumberEx(pSummary2(eCol.cCOLUMN_19)) & _
            "|" & modUtil.FormatNumberEx(pSummary2(eCol.cCOLUMN_20)) & _
            ";"
   If pSummary2(eCol.cCOLUMN_13) + pSummary2(eCol.cCOLUMN_14) + pSummary2(eCol.cCOLUMN_15) + pSummary2(eCol.cCOLUMN_16) + pSummary2(eCol.cCOLUMN_17) + pSummary2(eCol.cCOLUMN_18) + pSummary2(eCol.cCOLUMN_19) + pSummary2(eCol.cCOLUMN_20) > 0 Then
      Call CalTable(mvsp, pcol, pformat, pData, texHi)
   End If
   pData = "รวมค่าเช่าตามงวดและค่าพนักงานขับ/ควบคุม (ทุกสัญญา)" & _
            "|" & _
            "|" & modUtil.FormatNumberEx(pSummary3(eCol.cCOLUMN_13)) & _
            "|" & modUtil.FormatNumberEx(pSummary3(eCol.cCOLUMN_14)) & _
            "|" & modUtil.FormatNumberEx(pSummary3(eCol.cCOLUMN_15)) & _
            "|" & modUtil.FormatNumberEx(pSummary3(eCol.cCOLUMN_16)) & _
            "|" & modUtil.FormatNumberEx(pSummary3(eCol.cCOLUMN_17)) & _
            "|" & modUtil.FormatNumberEx(pSummary3(eCol.cCOLUMN_18)) & _
            "|" & modUtil.FormatNumberEx(pSummary3(eCol.cCOLUMN_19)) & _
            "|" & modUtil.FormatNumberEx(pSummary3(eCol.cCOLUMN_20)) & _
            ";"
   If pSummary3(eCol.cCOLUMN_13) + pSummary3(eCol.cCOLUMN_14) + pSummary3(eCol.cCOLUMN_15) + pSummary3(eCol.cCOLUMN_16) + _
      pSummary3(eCol.cCOLUMN_17) + pSummary3(eCol.cCOLUMN_18) + pSummary3(eCol.cCOLUMN_19) + pSummary3(eCol.cCOLUMN_20) > 0 Then
      Call CalTable(mvsp, pcol, pformat, pData, texHi)
   End If
   
   pData = "ส่วนลด (ทุกสัญญา)" & _
            "|" & _
            "|" & modUtil.FormatNumberEx(pSummary4(eCol.cCOLUMN_13)) & _
            "|" & modUtil.FormatNumberEx(pSummary4(eCol.cCOLUMN_14)) & _
            "|" & modUtil.FormatNumberEx(pSummary4(eCol.cCOLUMN_15)) & _
            "|" & modUtil.FormatNumberEx(pSummary4(eCol.cCOLUMN_16)) & _
            "|" & modUtil.FormatNumberEx(pSummary4(eCol.cCOLUMN_17)) & _
            "|" & modUtil.FormatNumberEx(pSummary4(eCol.cCOLUMN_18)) & _
            "|" & modUtil.FormatNumberEx(pSummary4(eCol.cCOLUMN_19)) & _
            "|" & modUtil.FormatNumberEx(pSummary4(eCol.cCOLUMN_20)) & _
            ";"
   If pSummary4(eCol.cCOLUMN_13) + pSummary4(eCol.cCOLUMN_14) + pSummary4(eCol.cCOLUMN_15) + pSummary4(eCol.cCOLUMN_16) + _
      pSummary4(eCol.cCOLUMN_17) + pSummary4(eCol.cCOLUMN_18) + pSummary4(eCol.cCOLUMN_19) + pSummary4(eCol.cCOLUMN_20) > 0 Then
      Call CalTable(mvsp, pcol, pformat, pData, texHi)
   End If
   
   pData = "VAT (ทุกสัญญา)" & _
            "|" & _
            "|" & modUtil.FormatNumberEx(pSummary5(eCol.cCOLUMN_13)) & _
            "|" & modUtil.FormatNumberEx(pSummary5(eCol.cCOLUMN_14)) & _
            "|" & modUtil.FormatNumberEx(pSummary5(eCol.cCOLUMN_15)) & _
            "|" & modUtil.FormatNumberEx(pSummary5(eCol.cCOLUMN_16)) & _
            "|" & modUtil.FormatNumberEx(pSummary5(eCol.cCOLUMN_17)) & _
            "|" & modUtil.FormatNumberEx(pSummary5(eCol.cCOLUMN_18)) & _
            "|" & modUtil.FormatNumberEx(pSummary5(eCol.cCOLUMN_19)) & _
            "|" & modUtil.FormatNumberEx(pSummary5(eCol.cCOLUMN_20)) & _
            ";"
   If pSummary5(eCol.cCOLUMN_13) + pSummary5(eCol.cCOLUMN_14) + pSummary5(eCol.cCOLUMN_15) + pSummary5(eCol.cCOLUMN_16) + _
      pSummary5(eCol.cCOLUMN_17) + pSummary5(eCol.cCOLUMN_18) + pSummary5(eCol.cCOLUMN_19) + pSummary5(eCol.cCOLUMN_20) > 0 Then
      Call CalTable(mvsp, pcol, pformat, pData, texHi)
   End If

   pData = "รวม VAT เป็นจำนวนเงินสุทธิ (ทุกสัญญา)" & _
            "|" & _
            "|" & modUtil.FormatNumberEx(pSummary6(eCol.cCOLUMN_13)) & _
            "|" & modUtil.FormatNumberEx(pSummary6(eCol.cCOLUMN_14)) & _
            "|" & modUtil.FormatNumberEx(pSummary6(eCol.cCOLUMN_15)) & _
            "|" & modUtil.FormatNumberEx(pSummary6(eCol.cCOLUMN_16)) & _
            "|" & modUtil.FormatNumberEx(pSummary6(eCol.cCOLUMN_17)) & _
            "|" & modUtil.FormatNumberEx(pSummary6(eCol.cCOLUMN_18)) & _
            "|" & modUtil.FormatNumberEx(pSummary6(eCol.cCOLUMN_19)) & _
            "|" & modUtil.FormatNumberEx(pSummary6(eCol.cCOLUMN_20)) & _
            ";"
   If pSummary6(eCol.cCOLUMN_13) + pSummary6(eCol.cCOLUMN_14) + pSummary6(eCol.cCOLUMN_15) + pSummary6(eCol.cCOLUMN_16) + _
      pSummary6(eCol.cCOLUMN_17) + pSummary6(eCol.cCOLUMN_18) + pSummary6(eCol.cCOLUMN_19) + pSummary6(eCol.cCOLUMN_20) > 0 Then
      Call CalTable(mvsp, pcol, pformat, pData, texHi)
   End If
   pData = "รวมค่าปรับเป็นจำนวนเงินสุทธิ (ทุกสัญญา)" & _
            "|" & _
            "|" & modUtil.FormatNumberEx(pSummary7(eCol.cCOLUMN_13)) & _
            "|" & modUtil.FormatNumberEx(pSummary7(eCol.cCOLUMN_14)) & _
            "|" & modUtil.FormatNumberEx(pSummary7(eCol.cCOLUMN_15)) & _
            "|" & modUtil.FormatNumberEx(pSummary7(eCol.cCOLUMN_16)) & _
            "|" & modUtil.FormatNumberEx(pSummary7(eCol.cCOLUMN_17)) & _
            "|" & modUtil.FormatNumberEx(pSummary7(eCol.cCOLUMN_18)) & _
            "|" & modUtil.FormatNumberEx(pSummary7(eCol.cCOLUMN_19)) & _
            "|" & modUtil.FormatNumberEx(pSummary7(eCol.cCOLUMN_20)) & _
            ";"
   If pSummary7(eCol.cCOLUMN_13) + pSummary7(eCol.cCOLUMN_14) + pSummary7(eCol.cCOLUMN_15) + pSummary7(eCol.cCOLUMN_16) + _
      pSummary7(eCol.cCOLUMN_17) + pSummary7(eCol.cCOLUMN_18) + pSummary7(eCol.cCOLUMN_19) + pSummary7(eCol.cCOLUMN_20) > 0 Then
      Call CalTable(mvsp, pcol, pformat, pData, texHi)
   End If
   
   mvsp.TableBorder = tbNone
   tmpFontSize = mvsp.FontSize
   
   mvsp.FontSize = G_FONTSIZEDETAIL
   pformat = FORMAT_TABLE1_SIGN
   
   pData = "||||||;"
   Call CalTable(mvsp, pcol, pformat, pData, texHi)
   pData = "||||||;"
   Call CalTable(mvsp, pcol, pformat, pData, texHi)
   pData = "|ลงชื่อ||ผู้จัดทำ|ลงชื่อ||ผู้ตรวจสอบ;"
   Call CalTable(mvsp, pcol, pformat, pData, texHi)
   pData = "|(|" & mAgrd.data(mCurrentIndex - 1, eCol.cSIGN_CREATE_NAME) & "|)|(|" & mAgrd.data(mCurrentIndex - 1, eCol.cSIGN_VERIFY_NAME) & "|);"
   Call CalTable(mvsp, pcol, pformat, pData, texHi)
   pData = "|ตำแหน่ง|" & mAgrd.data(mCurrentIndex - 1, eCol.cSIGN_CREATE_POS) & "||ตำแหน่ง|" & mAgrd.data(mCurrentIndex - 1, eCol.cSIGN_VERIFY_POS) & "|;"
   Call CalTable(mvsp, pcol, pformat, pData, texHi)
   
   Call ChkNewPage(texHi)
   
   
   
   mvsp.TableBorder = tbNone
   mvsp.FontSize = 9
   pformat = FORMAT_TABLE_HEAD_GROUP
   
   pData = "|" & _
           "รวม " & pContractCnt & " สัญญา, " & pDohCnt & " เครื่อง/คัน" & _
           ";"
   Call mvsp.AddTable(pformat, "", pData, pcol())

   mvsp.TableBorder = tbAll
   pformat = FORMAT_TABLE1_SUMMARY
  
   pData = "รวมค่าเช่าตามงวด (ทุกสัญญา)" & _
            "|" & _
            "|" & modUtil.FormatNumberEx(pSummary2(eCol.cCOLUMN_13)) & _
            "|" & modUtil.FormatNumberEx(pSummary2(eCol.cCOLUMN_14)) & _
            "|" & modUtil.FormatNumberEx(pSummary2(eCol.cCOLUMN_15)) & _
            "|" & modUtil.FormatNumberEx(pSummary2(eCol.cCOLUMN_16)) & _
            "|" & modUtil.FormatNumberEx(pSummary2(eCol.cCOLUMN_17)) & _
            "|" & modUtil.FormatNumberEx(pSummary2(eCol.cCOLUMN_18)) & _
            "|" & modUtil.FormatNumberEx(pSummary2(eCol.cCOLUMN_19)) & _
            "|" & modUtil.FormatNumberEx(pSummary2(eCol.cCOLUMN_20)) & _
            ";"
  
   If pSummary2(eCol.cCOLUMN_13) + pSummary2(eCol.cCOLUMN_14) + pSummary2(eCol.cCOLUMN_15) + pSummary2(eCol.cCOLUMN_16) + _
      pSummary2(eCol.cCOLUMN_17) + pSummary2(eCol.cCOLUMN_18) + pSummary2(eCol.cCOLUMN_19) + pSummary2(eCol.cCOLUMN_20) > 0 Then
      Call mvsp.AddTable(pformat, "", pData, pcol())
   End If
   
   pData = "รวมค่าเช่าตามงวดและค่าพนักงานขับ/ควบคุม (ทุกสัญญา)" & _
            "|" & _
            "|" & modUtil.FormatNumberEx(pSummary3(eCol.cCOLUMN_13)) & _
            "|" & modUtil.FormatNumberEx(pSummary3(eCol.cCOLUMN_14)) & _
            "|" & modUtil.FormatNumberEx(pSummary3(eCol.cCOLUMN_15)) & _
            "|" & modUtil.FormatNumberEx(pSummary3(eCol.cCOLUMN_16)) & _
            "|" & modUtil.FormatNumberEx(pSummary3(eCol.cCOLUMN_17)) & _
            "|" & modUtil.FormatNumberEx(pSummary3(eCol.cCOLUMN_18)) & _
            "|" & modUtil.FormatNumberEx(pSummary3(eCol.cCOLUMN_19)) & _
            "|" & modUtil.FormatNumberEx(pSummary3(eCol.cCOLUMN_20)) & _
            ";"
   If pSummary3(eCol.cCOLUMN_13) + pSummary3(eCol.cCOLUMN_14) + pSummary3(eCol.cCOLUMN_15) + pSummary3(eCol.cCOLUMN_16) + _
      pSummary3(eCol.cCOLUMN_17) + pSummary3(eCol.cCOLUMN_18) + pSummary3(eCol.cCOLUMN_19) + pSummary3(eCol.cCOLUMN_20) > 0 Then
      Call mvsp.AddTable(pformat, "", pData, pcol())
   End If
   pData = "ส่วนลด (ทุกสัญญา)" & _
            "|" & _
            "|" & modUtil.FormatNumberEx(pSummary4(eCol.cCOLUMN_13)) & _
            "|" & modUtil.FormatNumberEx(pSummary4(eCol.cCOLUMN_14)) & _
            "|" & modUtil.FormatNumberEx(pSummary4(eCol.cCOLUMN_15)) & _
            "|" & modUtil.FormatNumberEx(pSummary4(eCol.cCOLUMN_16)) & _
            "|" & modUtil.FormatNumberEx(pSummary4(eCol.cCOLUMN_17)) & _
            "|" & modUtil.FormatNumberEx(pSummary4(eCol.cCOLUMN_18)) & _
            "|" & modUtil.FormatNumberEx(pSummary4(eCol.cCOLUMN_19)) & _
            "|" & modUtil.FormatNumberEx(pSummary4(eCol.cCOLUMN_20)) & _
            ";"
   If pSummary4(eCol.cCOLUMN_13) + pSummary4(eCol.cCOLUMN_14) + pSummary4(eCol.cCOLUMN_15) + pSummary4(eCol.cCOLUMN_16) + _
      pSummary4(eCol.cCOLUMN_17) + pSummary4(eCol.cCOLUMN_18) + pSummary4(eCol.cCOLUMN_19) + pSummary4(eCol.cCOLUMN_20) > 0 Then
      Call mvsp.AddTable(pformat, "", pData, pcol())
   End If
   pData = "VAT (ทุกสัญญา)" & _
            "|" & _
            "|" & modUtil.FormatNumberEx(pSummary5(eCol.cCOLUMN_13)) & _
            "|" & modUtil.FormatNumberEx(pSummary5(eCol.cCOLUMN_14)) & _
            "|" & modUtil.FormatNumberEx(pSummary5(eCol.cCOLUMN_15)) & _
            "|" & modUtil.FormatNumberEx(pSummary5(eCol.cCOLUMN_16)) & _
            "|" & modUtil.FormatNumberEx(pSummary5(eCol.cCOLUMN_17)) & _
            "|" & modUtil.FormatNumberEx(pSummary5(eCol.cCOLUMN_18)) & _
            "|" & modUtil.FormatNumberEx(pSummary5(eCol.cCOLUMN_19)) & _
            "|" & modUtil.FormatNumberEx(pSummary5(eCol.cCOLUMN_20)) & _
            ";"
   If pSummary5(eCol.cCOLUMN_13) + pSummary5(eCol.cCOLUMN_14) + pSummary5(eCol.cCOLUMN_15) + pSummary5(eCol.cCOLUMN_16) + _
      pSummary5(eCol.cCOLUMN_17) + pSummary5(eCol.cCOLUMN_18) + pSummary5(eCol.cCOLUMN_19) + pSummary5(eCol.cCOLUMN_20) > 0 Then
      Call mvsp.AddTable(pformat, "", pData, pcol())
   End If
   pData = "รวม VAT เป็นจำนวนเงินสุทธิ (ทุกสัญญา)" & _
            "|" & _
            "|" & modUtil.FormatNumberEx(pSummary6(eCol.cCOLUMN_13)) & _
            "|" & modUtil.FormatNumberEx(pSummary6(eCol.cCOLUMN_14)) & _
            "|" & modUtil.FormatNumberEx(pSummary6(eCol.cCOLUMN_15)) & _
            "|" & modUtil.FormatNumberEx(pSummary6(eCol.cCOLUMN_16)) & _
            "|" & modUtil.FormatNumberEx(pSummary6(eCol.cCOLUMN_17)) & _
            "|" & modUtil.FormatNumberEx(pSummary6(eCol.cCOLUMN_18)) & _
            "|" & modUtil.FormatNumberEx(pSummary6(eCol.cCOLUMN_19)) & _
            "|" & modUtil.FormatNumberEx(pSummary6(eCol.cCOLUMN_20)) & _
            ";"
   If pSummary6(eCol.cCOLUMN_13) + pSummary6(eCol.cCOLUMN_14) + pSummary6(eCol.cCOLUMN_15) + pSummary6(eCol.cCOLUMN_16) + _
      pSummary6(eCol.cCOLUMN_17) + pSummary6(eCol.cCOLUMN_18) + pSummary6(eCol.cCOLUMN_19) + pSummary6(eCol.cCOLUMN_20) > 0 Then
      Call mvsp.AddTable(pformat, "", pData, pcol())
   End If
   
   
   
   pData = "รวมค่าปรับเป็นจำนวนเงินสุทธิ (ทุกสัญญา)" & _
            "|" & _
            "|" & modUtil.FormatNumberEx(pSummary7(eCol.cCOLUMN_13)) & _
            "|" & modUtil.FormatNumberEx(pSummary7(eCol.cCOLUMN_14)) & _
            "|" & modUtil.FormatNumberEx(pSummary7(eCol.cCOLUMN_15)) & _
            "|" & modUtil.FormatNumberEx(pSummary7(eCol.cCOLUMN_16)) & _
            "|" & modUtil.FormatNumberEx(pSummary7(eCol.cCOLUMN_17)) & _
            "|" & modUtil.FormatNumberEx(pSummary7(eCol.cCOLUMN_18)) & _
            "|" & modUtil.FormatNumberEx(pSummary7(eCol.cCOLUMN_19)) & _
            "|" & modUtil.FormatNumberEx(pSummary7(eCol.cCOLUMN_20)) & _
            ";"
   If pSummary7(eCol.cCOLUMN_13) + pSummary7(eCol.cCOLUMN_14) + pSummary7(eCol.cCOLUMN_15) + pSummary7(eCol.cCOLUMN_16) + _
      pSummary7(eCol.cCOLUMN_17) + pSummary7(eCol.cCOLUMN_18) + pSummary7(eCol.cCOLUMN_19) + pSummary7(eCol.cCOLUMN_20) > 0 Then
      Call mvsp.AddTable(pformat, "", pData, pcol())
   End If
   
   
   mvsp.TableBorder = tbNone
   tmpFontSize = mvsp.FontSize
   
   mvsp.FontSize = G_FONTSIZEDETAIL
   pformat = FORMAT_TABLE1_SIGN
   
   
   mvsp.FontSize = G_FONTSIZEDETAIL
   pformat = FORMAT_TABLE1_SIGN
   
   
   pData = "||||||;"
   Call mvsp.AddTable(pformat, "", pData, pcol())
   pData = "||||||;"
   Call mvsp.AddTable(pformat, "", pData, pcol())
      
      
   pData = "|ลงชื่อ||ผู้จัดทำ|ลงชื่อ||ผู้ตรวจสอบ;"
   Call mvsp.AddTable(pformat, "", pData, pcol())
   
   pLastY = mvsp.currentY
   tmpPenStyle = mvsp.penStyle
   
   mvsp.penStyle = psDot
   mvsp.currentY = mvsp.currentY - tmpGapUnderCharacter
   Call DrawLineHorizonSpecial(mvsp, pcol, pformat, 3, 3)
   Call DrawLineHorizonSpecial(mvsp, pcol, pformat, 6, 6)
   
   mvsp.currentY = pLastY
   mvsp.penStyle = tmpPenStyle
   
   pData = "|(|" & mAgrd.data(mCurrentIndex - 1, eCol.cSIGN_CREATE_NAME) & "|)|(|" & mAgrd.data(mCurrentIndex - 1, eCol.cSIGN_VERIFY_NAME) & "|);"
   Call mvsp.AddTable(pformat, "", pData, pcol())
   
   pLastY = mvsp.currentY
   tmpPenStyle = mvsp.penStyle
   
   mvsp.penStyle = psDot
   mvsp.currentY = mvsp.currentY - tmpGapUnderCharacter
   Call DrawLineHorizonSpecial(mvsp, pcol, pformat, 3, 3)
   Call DrawLineHorizonSpecial(mvsp, pcol, pformat, 6, 6)
   
   mvsp.currentY = pLastY
   mvsp.penStyle = tmpPenStyle
   
   pData = "|ตำแหน่ง|" & mAgrd.data(mCurrentIndex - 1, eCol.cSIGN_CREATE_POS) & "||ตำแหน่ง|" & mAgrd.data(mCurrentIndex - 1, eCol.cSIGN_VERIFY_POS) & "|;"
   Call mvsp.AddTable(pformat, "", pData, pcol())
   
   pLastY = mvsp.currentY
   tmpPenStyle = mvsp.penStyle
   
   mvsp.penStyle = psDot
   mvsp.currentY = mvsp.currentY - tmpGapUnderCharacter
   Call DrawLineHorizonSpecial(mvsp, pcol, pformat, 3, 3)
   Call DrawLineHorizonSpecial(mvsp, pcol, pformat, 6, 6)
   
   mvsp.currentY = pLastY
   mvsp.penStyle = tmpPenStyle
   mvsp.FontSize = tmpFontSize

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "RenderRenterSummary")
   Err.Raise gErrhandler.LastErrNo, "RenderRenterSummary", gErrhandler.LastErrMsg
End Sub

Private Function ChkNewPage(texHi As Double)
On Error GoTo ErrHandle
   
   With mvsp
      If .currentY + texHi > .PageHeight - .MarginBottom - 200 Then
         Call .NewPage
      End If
   End With
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ChkNewPage")
   Err.Raise gErrhandler.LastErrNo, "ChkNewPage", gErrhandler.LastErrMsg
End Function

Private Sub RenderDataSum(ByVal pDataType As String, ByRef pSummary2() As Double, _
                         ByRef pSummary3() As Double, ByRef pSummary4() As Double, _
                         ByRef pSummary5() As Double, ByRef pSummary6() As Double, _
                         ByRef pSummary7() As Double)
On Error GoTo ErrHandle
   Dim pformat As String
   Dim pData As String
   Dim pcol() As Long

   pformat = FORMAT_TABLE1_SUMMARY
   
   If pDataType = "2" Then
      pData = "รวมค่าเช่าตามงวด"
      
      pSummary2(eCol.cCOLUMN_13) = CDbl(pSummary2(eCol.cCOLUMN_13)) + CDbl(mAgrd.data(mCurrentIndex, eCol.cCOLUMN_13))
      pSummary2(eCol.cCOLUMN_14) = CDbl(pSummary2(eCol.cCOLUMN_14)) + CDbl(mAgrd.data(mCurrentIndex, eCol.cCOLUMN_14))
      pSummary2(eCol.cCOLUMN_15) = CDbl(pSummary2(eCol.cCOLUMN_15)) + CDbl(mAgrd.data(mCurrentIndex, eCol.cCOLUMN_15))
      pSummary2(eCol.cCOLUMN_16) = CDbl(pSummary2(eCol.cCOLUMN_16)) + CDbl(mAgrd.data(mCurrentIndex, eCol.cCOLUMN_16))
      pSummary2(eCol.cCOLUMN_17) = CDbl(pSummary2(eCol.cCOLUMN_17)) + CDbl(mAgrd.data(mCurrentIndex, eCol.cCOLUMN_17))
      pSummary2(eCol.cCOLUMN_18) = CDbl(pSummary2(eCol.cCOLUMN_18)) + CDbl(mAgrd.data(mCurrentIndex, eCol.cCOLUMN_18))
      pSummary2(eCol.cCOLUMN_19) = CDbl(pSummary2(eCol.cCOLUMN_19)) + CDbl(mAgrd.data(mCurrentIndex, eCol.cCOLUMN_19))
      pSummary2(eCol.cCOLUMN_20) = CDbl(pSummary2(eCol.cCOLUMN_20)) + CDbl(mAgrd.data(mCurrentIndex, eCol.cCOLUMN_20))
      
   ElseIf pDataType = "3" Then
      pData = "รวมค่าเช่าตามงวดและค่าพนักงานขับ/ควบคุม"
      
      pSummary3(eCol.cCOLUMN_13) = CDbl(pSummary3(eCol.cCOLUMN_13)) + CDbl(mAgrd.data(mCurrentIndex, eCol.cCOLUMN_13))
      pSummary3(eCol.cCOLUMN_14) = CDbl(pSummary3(eCol.cCOLUMN_14)) + CDbl(mAgrd.data(mCurrentIndex, eCol.cCOLUMN_14))
      pSummary3(eCol.cCOLUMN_15) = CDbl(pSummary3(eCol.cCOLUMN_15)) + CDbl(mAgrd.data(mCurrentIndex, eCol.cCOLUMN_15))
      pSummary3(eCol.cCOLUMN_16) = CDbl(pSummary3(eCol.cCOLUMN_16)) + CDbl(mAgrd.data(mCurrentIndex, eCol.cCOLUMN_16))
      pSummary3(eCol.cCOLUMN_17) = CDbl(pSummary3(eCol.cCOLUMN_17)) + CDbl(mAgrd.data(mCurrentIndex, eCol.cCOLUMN_17))
      pSummary3(eCol.cCOLUMN_18) = CDbl(pSummary3(eCol.cCOLUMN_18)) + CDbl(mAgrd.data(mCurrentIndex, eCol.cCOLUMN_18))
      pSummary3(eCol.cCOLUMN_19) = CDbl(pSummary3(eCol.cCOLUMN_19)) + CDbl(mAgrd.data(mCurrentIndex, eCol.cCOLUMN_19))
      pSummary3(eCol.cCOLUMN_20) = CDbl(pSummary3(eCol.cCOLUMN_20)) + CDbl(mAgrd.data(mCurrentIndex, eCol.cCOLUMN_20))
   
   ElseIf pDataType = "4" Then
      pData = "รวมค่าส่วนลดตามงวดทั้งหมด"
   
      pSummary4(eCol.cCOLUMN_13) = CDbl(pSummary4(eCol.cCOLUMN_13)) + CDbl(mAgrd.data(mCurrentIndex, eCol.cCOLUMN_13))
      pSummary4(eCol.cCOLUMN_14) = CDbl(pSummary4(eCol.cCOLUMN_14)) + CDbl(mAgrd.data(mCurrentIndex, eCol.cCOLUMN_14))
      pSummary4(eCol.cCOLUMN_15) = CDbl(pSummary4(eCol.cCOLUMN_15)) + CDbl(mAgrd.data(mCurrentIndex, eCol.cCOLUMN_15))
      pSummary4(eCol.cCOLUMN_16) = CDbl(pSummary4(eCol.cCOLUMN_16)) + CDbl(mAgrd.data(mCurrentIndex, eCol.cCOLUMN_16))
      pSummary4(eCol.cCOLUMN_17) = CDbl(pSummary4(eCol.cCOLUMN_17)) + CDbl(mAgrd.data(mCurrentIndex, eCol.cCOLUMN_17))
      pSummary4(eCol.cCOLUMN_18) = CDbl(pSummary4(eCol.cCOLUMN_18)) + CDbl(mAgrd.data(mCurrentIndex, eCol.cCOLUMN_18))
      pSummary4(eCol.cCOLUMN_19) = CDbl(pSummary4(eCol.cCOLUMN_19)) + CDbl(mAgrd.data(mCurrentIndex, eCol.cCOLUMN_19))
      pSummary4(eCol.cCOLUMN_20) = CDbl(pSummary4(eCol.cCOLUMN_20)) + CDbl(mAgrd.data(mCurrentIndex, eCol.cCOLUMN_20))
      
   ElseIf pDataType = "5" Then
      pData = mAgrd.data(mCurrentIndex, eCol.cVAT_PERCENT_DESC)
   
      pSummary5(eCol.cCOLUMN_13) = CDbl(pSummary5(eCol.cCOLUMN_13)) + CDbl(mAgrd.data(mCurrentIndex, eCol.cCOLUMN_13))
      pSummary5(eCol.cCOLUMN_14) = CDbl(pSummary5(eCol.cCOLUMN_14)) + CDbl(mAgrd.data(mCurrentIndex, eCol.cCOLUMN_14))
      pSummary5(eCol.cCOLUMN_15) = CDbl(pSummary5(eCol.cCOLUMN_15)) + CDbl(mAgrd.data(mCurrentIndex, eCol.cCOLUMN_15))
      pSummary5(eCol.cCOLUMN_16) = CDbl(pSummary5(eCol.cCOLUMN_16)) + CDbl(mAgrd.data(mCurrentIndex, eCol.cCOLUMN_16))
      pSummary5(eCol.cCOLUMN_17) = CDbl(pSummary5(eCol.cCOLUMN_17)) + CDbl(mAgrd.data(mCurrentIndex, eCol.cCOLUMN_17))
      pSummary5(eCol.cCOLUMN_18) = CDbl(pSummary5(eCol.cCOLUMN_18)) + CDbl(mAgrd.data(mCurrentIndex, eCol.cCOLUMN_18))
      pSummary5(eCol.cCOLUMN_19) = CDbl(pSummary5(eCol.cCOLUMN_19)) + CDbl(mAgrd.data(mCurrentIndex, eCol.cCOLUMN_19))
      pSummary5(eCol.cCOLUMN_20) = CDbl(pSummary5(eCol.cCOLUMN_20)) + CDbl(mAgrd.data(mCurrentIndex, eCol.cCOLUMN_20))
      
   ElseIf pDataType = "6" Then
      pData = "รวมค่าเช่าตามงวดทั้งหมด"
      
      pSummary6(eCol.cCOLUMN_13) = CDbl(pSummary6(eCol.cCOLUMN_13)) + CDbl(mAgrd.data(mCurrentIndex, eCol.cCOLUMN_13))
      pSummary6(eCol.cCOLUMN_14) = CDbl(pSummary6(eCol.cCOLUMN_14)) + CDbl(mAgrd.data(mCurrentIndex, eCol.cCOLUMN_14))
      pSummary6(eCol.cCOLUMN_15) = CDbl(pSummary6(eCol.cCOLUMN_15)) + CDbl(mAgrd.data(mCurrentIndex, eCol.cCOLUMN_15))
      pSummary6(eCol.cCOLUMN_16) = CDbl(pSummary6(eCol.cCOLUMN_16)) + CDbl(mAgrd.data(mCurrentIndex, eCol.cCOLUMN_16))
      pSummary6(eCol.cCOLUMN_17) = CDbl(pSummary6(eCol.cCOLUMN_17)) + CDbl(mAgrd.data(mCurrentIndex, eCol.cCOLUMN_17))
      pSummary6(eCol.cCOLUMN_18) = CDbl(pSummary6(eCol.cCOLUMN_18)) + CDbl(mAgrd.data(mCurrentIndex, eCol.cCOLUMN_18))
      pSummary6(eCol.cCOLUMN_19) = CDbl(pSummary6(eCol.cCOLUMN_19)) + CDbl(mAgrd.data(mCurrentIndex, eCol.cCOLUMN_19))
      pSummary6(eCol.cCOLUMN_20) = CDbl(pSummary6(eCol.cCOLUMN_20)) + CDbl(mAgrd.data(mCurrentIndex, eCol.cCOLUMN_20))
      
   ElseIf pDataType = "7" Then
      pData = "รวมค่าเช่าตามงวดทั้งหมดและค่าปรับ"
      
      pSummary7(eCol.cCOLUMN_13) = CDbl(pSummary7(eCol.cCOLUMN_13)) + CDbl(mAgrd.data(mCurrentIndex, eCol.cCOLUMN_13))
      pSummary7(eCol.cCOLUMN_14) = CDbl(pSummary7(eCol.cCOLUMN_14)) + CDbl(mAgrd.data(mCurrentIndex, eCol.cCOLUMN_14))
      pSummary7(eCol.cCOLUMN_15) = CDbl(pSummary7(eCol.cCOLUMN_15)) + CDbl(mAgrd.data(mCurrentIndex, eCol.cCOLUMN_15))
      pSummary7(eCol.cCOLUMN_16) = CDbl(pSummary7(eCol.cCOLUMN_16)) + CDbl(mAgrd.data(mCurrentIndex, eCol.cCOLUMN_16))
      pSummary7(eCol.cCOLUMN_17) = CDbl(pSummary7(eCol.cCOLUMN_17)) + CDbl(mAgrd.data(mCurrentIndex, eCol.cCOLUMN_17))
      pSummary7(eCol.cCOLUMN_18) = CDbl(pSummary7(eCol.cCOLUMN_18)) + CDbl(mAgrd.data(mCurrentIndex, eCol.cCOLUMN_18))
      pSummary7(eCol.cCOLUMN_19) = CDbl(pSummary7(eCol.cCOLUMN_19)) + CDbl(mAgrd.data(mCurrentIndex, eCol.cCOLUMN_19))
      pSummary7(eCol.cCOLUMN_20) = CDbl(pSummary7(eCol.cCOLUMN_20)) + CDbl(mAgrd.data(mCurrentIndex, eCol.cCOLUMN_20))
      
   End If
   
   pData = pData & _
            "|" & _
            "|" & modUtil.FormatNumberEx(mAgrd.data(mCurrentIndex, eCol.cCOLUMN_13)) & _
            "|" & modUtil.FormatNumberEx(mAgrd.data(mCurrentIndex, eCol.cCOLUMN_14)) & _
            "|" & modUtil.FormatNumberEx(mAgrd.data(mCurrentIndex, eCol.cCOLUMN_15)) & _
            "|" & modUtil.FormatNumberEx(mAgrd.data(mCurrentIndex, eCol.cCOLUMN_16)) & _
            "|" & modUtil.FormatNumberEx(mAgrd.data(mCurrentIndex, eCol.cCOLUMN_17)) & _
            "|" & modUtil.FormatNumberEx(mAgrd.data(mCurrentIndex, eCol.cCOLUMN_18)) & _
            "|" & modUtil.FormatNumberEx(mAgrd.data(mCurrentIndex, eCol.cCOLUMN_19)) & _
            "|" & modUtil.FormatNumberEx(mAgrd.data(mCurrentIndex, eCol.cCOLUMN_20)) & _
            ";"
   
   With mvsp
      .TableBorder = tbBoxColumns
      .FontBold = False
      If CDbl(mAgrd.data(mCurrentIndex, eCol.cCOLUMN_13)) + CDbl(mAgrd.data(mCurrentIndex, eCol.cCOLUMN_14)) + CDbl(mAgrd.data(mCurrentIndex, eCol.cCOLUMN_15)) + CDbl(mAgrd.data(mCurrentIndex, eCol.cCOLUMN_16)) + CDbl(mAgrd.data(mCurrentIndex, eCol.cCOLUMN_17)) + CDbl(mAgrd.data(mCurrentIndex, eCol.cCOLUMN_18)) + CDbl(mAgrd.data(mCurrentIndex, eCol.cCOLUMN_19)) + CDbl(mAgrd.data(mCurrentIndex, eCol.cCOLUMN_20)) > 0 Then
         Call mvsp.AddTable(pformat, "", pData, pcol())
      End If
   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "RenderDataSum")
   Err.Raise gErrhandler.LastErrNo, "RenderDataSum", gErrhandler.LastErrMsg
End Sub

Private Sub RenderDataPart2(ByVal pSeq As Integer, ByRef pCheckRepeatData2 As String, ByRef pSumAmt As Double)
On Error GoTo ErrHandle
   Dim pformat As String
   Dim pData As String
   Dim pcol() As Long
   Dim tmpFontSize As Integer
   Dim s As String
   Dim t As String
   
   t = "||||"
   s = "|" & Trim$(mAgrdSum.data(mCurrentIndexSum, eColSum.cRENTER_CODE_2)) & " [" & Trim$(mAgrdSum.data(mCurrentIndexSum, eColSum.cRENTER_FULL_NAME_2)) & "]" & _
       "|" & mAgrdSum.data(mCurrentIndexSum, eColSum.cRENT_MONEY_NAME_2) & _
       "|" & mAgrdSum.data(mCurrentIndexSum, eColSum.cDOC_NO_2) & _
       "|" & modDate.ThaiDate(mAgrdSum.data(mCurrentIndexSum, eColSum.cDOC_DATE_2))

   pformat = FORMAT_TABLE2_DATA
   
   If s <> pCheckRepeatData2 Then
      pCheckRepeatData2 = s
      t = s
   End If
   
   pData = pSeq & t & _
           "|" & modUtil.Format_Machine(mAgrdSum.data(mCurrentIndexSum, eColSum.cDOH_NO_2)) & _
           "|" & modUtil.FormatNumberEx(mAgrdSum.data(mCurrentIndexSum, eColSum.cSUM_TOT_2)) & _
           ";"
   
   pSumAmt = val(pSumAmt) + CDbl(mAgrdSum.data(mCurrentIndexSum, eColSum.cSUM_TOT_2))
   
   With mvsp
      tmpFontSize = .FontSize
      .TableBorder = tbBoxColumns
      .FontBold = False
      .FontSize = G_FONTSIZEDETAIL
      Call mvsp.AddTable(pformat, "", pData, pcol())
      .FontSize = tmpFontSize
   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "RenderDataPart2")
   Err.Raise gErrhandler.LastErrNo, "RenderDataPart2", gErrhandler.LastErrMsg
End Sub

Private Sub RenderDataSumPart2(ByVal pSumAmt As Double)
On Error GoTo ErrHandle
   Dim pformat As String
   Dim pData As String
   Dim pcol() As Long
   Dim tmpFontSize As Integer
   Dim tmpFontBold As Boolean
   Dim tmpBorder As TableBorderSettings

   pformat = FORMAT_TABLE2_SUMMARY
   pData = "รวม" & _
           "|" & modUtil.FormatNumberEx(pSumAmt) & _
           ";"
   
   With mvsp
      tmpFontSize = .FontSize
      tmpFontBold = .FontBold
      tmpBorder = .TableBorder
      
      .FontSize = G_FONTSIZEDETAIL
      .FontBold = True
      .TableBorder = tbBoxColumns
      
      Call mvsp.AddTable(pformat, "", pData, pcol())
      
      .FontSize = tmpFontSize
      .FontBold = tmpFontBold
      .TableBorder = tmpBorder
   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "RenderDataSumPart2")
   Err.Raise gErrhandler.LastErrNo, "RenderDataSumPart2", gErrhandler.LastErrMsg
End Sub

Private Sub RenderPageNumber()
On Error GoTo ErrHandle
   Dim iPage As Integer

   With mvsp
      For iPage = 1 To .PageCount
         .StartOverlay iPage
         .currentY = G_PAGING_REPORT_LANDSCAPE_Y
         .currentX = G_PAGING_REPORT_LANDSCAPE_X
         .FontName = G_FONTNAMEPAGEDATE
         .FontSize = G_FONTSIZEPAGEDATE
         .FontBold = G_FONTBOLDPAGEDATE
         .Text = "หน้าที่ " & iPage & "/" & .PageCount
         .EndOverlay
      Next iPage
   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "RenderPageNumber")
   Err.Raise gErrhandler.LastErrNo, "RenderPageNumber", gErrhandler.LastErrMsg
End Sub

Private Function CheckDataGroup2(ByVal pSendDateNo1 As String) As Boolean
On Error GoTo ErrHandle
   CheckDataGroup2 = False
   
   Dim i As Integer
   Dim pSendDateNo2 As String
   Dim s As String
   
   If mCurrentIndexSum > mAgrdSum.ItemCount Then
      GoTo BEFORE_EXIT
   End If
   
   pSendDateNo2 = mAgrdSum.data(mCurrentIndexSum, eColSum.cSEND_DATE_2) & "_" & mAgrdSum.data(mCurrentIndexSum, eColSum.cSEND_NO_2)
   
   If pSendDateNo1 = pSendDateNo2 Then
      CheckDataGroup2 = True
      GoTo BEFORE_EXIT
   ElseIf pSendDateNo1 < pSendDateNo2 Then
      GoTo BEFORE_EXIT
   ElseIf pSendDateNo1 > pSendDateNo2 Then
      For i = mCurrentIndexSum To mAgrdSum.ItemCount
         s = mAgrdSum.data(i, eColSum.cSEND_DATE_2) & "_" & mAgrdSum.data(i, eColSum.cSEND_NO_2)
                  
         If pSendDateNo1 > s Then
            GoTo NEXT_I
         End If
         
         If pSendDateNo1 = s Then
            mCurrentIndexSum = i
            CheckDataGroup2 = True
            GoTo BEFORE_EXIT
         Else
            mCurrentIndexSum = i
            GoTo BEFORE_EXIT
         End If

NEXT_I:
      Next i
   End If
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckDataGroup2")
   Err.Raise gErrhandler.LastErrNo, "CheckDataGroup2", gErrhandler.LastErrMsg
End Function




