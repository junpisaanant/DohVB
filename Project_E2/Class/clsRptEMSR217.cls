VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSR217"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME As String = "clsRptEMSR217"
Private Const C_REPORT_NO As String = "EMSR217"
Private WithEvents mVSP  As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mAgrd As CgrdArray
Private mReportCondition As String
Private Const C_COLUMN_COUNT = 11

'##### Return column from Service #####'
Private Const C_DOH_NO = 0
Private Const C_RENT_ORG_NAME = 1
Private Const C_RENT_DOC_NO = 2
Private Const C_CON_EFF_DATE = 3
Private Const C_CON_END_DATE = 4
Private Const C_CANCEL_DOC_NO = 5
Private Const C_TRANS_FROM_ORG = 6
Private Const C_TRANS_TO_ORG = 7
Private Const C_TRANS_DOC_NO = 8
Private Const C_TRANS_DATE = 9
Private Const C_REC_DATE = 10

Private mCurrentIndex As Long

Private mCON_DATE_FROM As String
Private mCON_DATE_TO As String
Private mRENT_ORG_FROM As String
Private mRENT_ORG_TO As String
Private mDOH_ID As Long

Private REPORT_NAME As String

Dim flaglastrec As Boolean
Dim flgsave_pr_Head As Boolean

Public Property Let LET_REPORT_NAME(pValue As String)
   REPORT_NAME = pValue
End Property

Public Property Let CON_DATE_FROM(pValue As String)
   mCON_DATE_FROM = pValue
End Property

Public Property Let CON_DATE_TO(pValue As String)
   mCON_DATE_TO = pValue
End Property

Public Property Let RENT_ORG_FROM(pValue As String)
   mRENT_ORG_FROM = pValue
End Property

Public Property Let RENT_ORG_TO(pValue As String)
   mRENT_ORG_TO = pValue
End Property

Public Property Let DOH_ID(pValue As Long)
   mDOH_ID = pValue
End Property

Public Property Let LET_VSP(pValue As SVSP)
   Set mVSP = pValue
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
   
   With mVSP
      lngFSize = .FontSize
      blnFBold = .FontBold
      tblBorder = .TableBorder
      
      .FontBold = G_FONTBOLDHEADER
      .FontName = G_FONTNAMEHEADER
      .FontSize = 9
      .FontBold = True
   
      .TableBorder = tbColumns
      
      pCurY = .currentY 'เก็บ Y สำหรับวาดเส้น
      .DrawLine .MarginLeft, pCurY, .PageWidth - .MarginRight, pCurY
      
      .FontSize = 9
      pformat = "^3|^7|^14|^8|^6|^6|^8|^14|^14|^8|^6|^6;"
      
      .currentY = pCurY 'กำหนด Y ที่จะวาดตาราง
      
      pData = "ลำดับ|หมายเลข|ศูนย์เครื่องจักรกลผู้ให้เช่า|เลขที่สัญญาเช่า|วันที่เริ่มเช่า|วันที่สิ้นสุด|เลขที่เลิกเช่า|โอนจากศูนย์เครื่องจักรกล|ถึงศูนย์เครื่องจักรกล|เลขที่โอน|วันที่โอน|วันที่รับโอน"
      Call .AddTable(pformat, "", pData, pcol)
      
      pData = "ที่|เครื่องจักรกล||||||||||"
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

Private Sub Class_Initialize()
On Error GoTo ErrHandle
   
   Set mAgrd = New CgrdArray
   mAgrd.init (C_COLUMN_COUNT)
   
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

   mVSP.CancelPrintFile = mVSP.SaveFile And IIf(mVSP.CurrentPage > 1, True, False)
   
   Dim mCol() As Long
   
   If mCON_DATE_FROM <> mCON_DATE_TO Then
      Call PrintHeaderReportGlobal(mVSP, REPORT_NAME, "วันที่ " & modDate.ThaiDate(mCON_DATE_FROM, True) & " ถึง " & modDate.ThaiDate(mCON_DATE_TO, True), "", GetServerUserDate(True), 12)
   Else
      Call PrintHeaderReportGlobal(mVSP, REPORT_NAME, "วันที่ " & modDate.ThaiDate(mCON_DATE_FROM, True), "", GetServerUserDate(True), 12)
   End If
   mVSP.TableBorder = tbNone
   Call mVSP.AddTable_MAdj("100|;", mReportCondition & "|;", mCol, "0.95")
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
   Dim oldTransNo As String
   Dim TransNo As String
   Dim tmpStr As String
   
   Dim blnHaveData As Boolean
   
   pSASDIN = gSASc.SASDAlloc

   If Not SASDClear(gSASc, pSASDIN) Then GoTo BEFORE_EXIT

   mReportCondition = "เงื่อนไข :  "
   
   With frmEMSS225
   
'      If .mskDate(5).Text <> ClearMskEd(.mskDate(5)) And .mskDate(6).Text <> ClearMskEd(.mskDate(6)) And .mskDate(5).Text <> .mskDate(6).Text Then
'         mReportCondition = mReportCondition & " วันที่ จาก " & .mskDate(5).Text & " ถึง "
'         mReportCondition = mReportCondition & .mskDate(6).Text
'      ElseIf .mskOrgCode(14).Text <> ClearMskEd(.mskOrgCode(14)) Then
'         mReportCondition = mReportCondition & " วันที่ " & .mskDate(5).Text
'      End If
      
      If .mskOrgCode(14).Text <> ClearMskEd(.mskOrgCode(14)) And .mskOrgCode(15).Text <> ClearMskEd(.mskOrgCode(15)) And .mskOrgCode(14).Text <> .mskOrgCode(15).Text Then
         blnHaveData = True
         mReportCondition = mReportCondition & "ศูนย์เครื่องจักรกล จาก " & .mskOrgCode(14).Text & " "
         mReportCondition = mReportCondition & " " & .txtOrgName(14).Text & " ถึง "
         mReportCondition = mReportCondition & .mskOrgCode(15).Text & " " & .txtOrgName(15).Text
      ElseIf .mskOrgCode(14).Text <> ClearMskEd(.mskOrgCode(14)) Then
         blnHaveData = True
         mReportCondition = mReportCondition & "ศูนย์เครื่องจักรกล " & .mskOrgCode(14).Text & " "
         mReportCondition = mReportCondition & " " & .txtOrgName(14).Text
      End If
      
      If .mskDohNo(3).Text <> ClearMskEd(.mskDohNo(3)) Then
         mReportCondition = mReportCondition & IIf(blnHaveData, ", ", "") & "หมายเลขเครื่องจักรกล " & .mskDohNo(3).Text
      End If
      
   End With
   
   

   '##### input Data #####'
   If Not SASDAddVar(gSASc, pSASDIN, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASDIN, "CON_DATE_FROM", mCON_DATE_FROM) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASDIN, "CON_DATE_TO", mCON_DATE_TO) Then GoTo BEFORE_EXIT
   
   If Len(Trim$(mRENT_ORG_FROM)) > 0 Then
      If Not SASDAddVar(gSASc, pSASDIN, "RENT_ORG_FROM", mRENT_ORG_FROM) Then GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(mRENT_ORG_TO)) > 0 Then
      If Not SASDAddVar(gSASc, pSASDIN, "RENT_ORG_TO", mRENT_ORG_TO) Then GoTo BEFORE_EXIT
   End If
   
   If val(mDOH_ID) > 0 Then
      If Not SASDAddVar(gSASc, pSASDIN, "DOH_ID", mDOH_ID) Then GoTo BEFORE_EXIT
   End If

   If Not CallService(gSASc, "E2_RepEMSR217", pSASDIN, pSASDOUT, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT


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
   
   Call cls.SetValue(C_DOH_NO, "DOH_NO")
   Call cls.SetValue(C_RENT_ORG_NAME, "RENT_ORG_NAME")
   Call cls.SetValue(C_RENT_DOC_NO, "RENT_DOC_NO")
   Call cls.SetValue(C_CON_EFF_DATE, "CON_EFF_DATE")
   Call cls.SetValue(C_CON_END_DATE, "CON_END_DATE")
   Call cls.SetValue(C_CANCEL_DOC_NO, "CANCEL_DOC_NO")
   Call cls.SetValue(C_TRANS_FROM_ORG, "TRANS_FROM_ORG")
   Call cls.SetValue(C_TRANS_TO_ORG, "TRANS_TO_ORG")
   Call cls.SetValue(C_TRANS_DOC_NO, "TRANS_DOC_NO")
   Call cls.SetValue(C_TRANS_DATE, "TRANS_DATE")
   Call cls.SetValue(C_REC_DATE, "REC_DATE")

   mAgrd.Clear
   
   For i = 0 To lngRowCount - 1
      ReDim pData(C_COLUMN_COUNT - 1) As String

      pData(C_DOH_NO) = cls.GetValue(C_DOH_NO)
      pData(C_RENT_ORG_NAME) = cls.GetValue(C_RENT_ORG_NAME)
      pData(C_RENT_DOC_NO) = cls.GetValue(C_RENT_DOC_NO)
      pData(C_CON_EFF_DATE) = cls.GetValue(C_CON_EFF_DATE)
      pData(C_CON_END_DATE) = cls.GetValue(C_CON_END_DATE)
      pData(C_CANCEL_DOC_NO) = cls.GetValue(C_CANCEL_DOC_NO)
      
      TransNo = cls.GetValue(C_TRANS_DOC_NO)
      If TransNo <> oldTransNo Then
         pData(C_TRANS_FROM_ORG) = cls.GetValue(C_TRANS_FROM_ORG)
         pData(C_TRANS_TO_ORG) = cls.GetValue(C_TRANS_TO_ORG)
         pData(C_TRANS_DOC_NO) = TransNo
         pData(C_TRANS_DATE) = cls.GetValue(C_TRANS_DATE)
         pData(C_REC_DATE) = cls.GetValue(C_REC_DATE)
         oldTransNo = TransNo
      Else
         tmpStr = cls.GetValue(C_TRANS_FROM_ORG)
         tmpStr = cls.GetValue(C_TRANS_TO_ORG)
         tmpStr = cls.GetValue(C_TRANS_DATE)
         tmpStr = cls.GetValue(C_REC_DATE)
      End If
      
      Call mAgrd.Add(pData())
   Next i
   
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
   Dim pCurY As Long
   Dim pformat As String
   Dim pData As String
   Dim pcol() As Long
   Dim iPage As Integer
   
   PrintReport = False
   Call GetData
   
   With mVSP
      .Orientation = orLandscape
      .MarginLeft = G_MARGINLEFT
      .MarginRight = G_MARGINRIGHT
      .MarginBottom = G_MARGINBOTTOM
      .MarginTop = G_MARGINTOP
      flaglastrec = False
      flgsave_pr_Head = True
      .FontSize = 9
      mCurrentIndex = 1
      
      .StartDoc
      flgsave_pr_Head = False
      For i = 1 To mAgrd.ItemCount
         mCurrentIndex = i
         
         pformat = "^3|^7|<14|<8|^6|^6|<8|<14|<14|<8|^6|^6;"
         pData = i & "|" & _
                  Format_Machine(mAgrd.data(i, C_DOH_NO)) & "|" & _
                  mAgrd.data(i, C_RENT_ORG_NAME) & "|" & _
                  mAgrd.data(i, C_RENT_DOC_NO) & "|" & _
                  modDate.ThaiDate(mAgrd.data(i, C_CON_EFF_DATE), True) & "|" & _
                  modDate.ThaiDate(mAgrd.data(i, C_CON_END_DATE), True) & "|" & _
                  mAgrd.data(i, C_CANCEL_DOC_NO) & "|" & _
                  mAgrd.data(i, C_TRANS_FROM_ORG) & "|" & _
                  mAgrd.data(i, C_TRANS_TO_ORG) & "|" & _
                  mAgrd.data(i, C_TRANS_DOC_NO) & "|" & _
                  modDate.ThaiDate(mAgrd.data(i, C_TRANS_DATE), True) & "|" & _
                  modDate.ThaiDate(mAgrd.data(i, C_REC_DATE), True) & "|" & _
                  ";"
         
         pCurY = .currentY
         .TableBorder = tbBoxColumns
         mVSP.FontBold = False
         Call mVSP.AddTable(pformat, "", pData, pcol(), , , , , True)
         flgsave_pr_Head = True
      Next i
      
      flaglastrec = True
      mVSP.FontBold = True
      
      .EndDoc
      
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
   
   PrintReport = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintReport")
   Err.Raise gErrhandler.LastErrNo, "PrintReport", gErrhandler.LastErrMsg
End Function


