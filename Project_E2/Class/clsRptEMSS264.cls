VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSS264"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME As String = "clsRptEMSS264"
Private Const C_REPORT_NO As String = "EMSS264"
Private mAgrd As CgrdArray
Private mAgrd2 As CgrdArray

'Private Const C_COLUMN = 10
'Private Const C_EQ_TYPE_CODE = 0
'Private Const C_RENT_GROUP_CODE = 1
'Private Const C_RENT_GROUP_NAME = 2
'Private Const C_STD_TIME = 3
'Private Const C_MIN_HOUR = 4
'Private Const C_MAX_HOUR = 5
'Private Const C_ECO_LIFE_MOF = 6
'Private Const C_ECO_LIFE_DOH = 7
''Private Const C_DRV_POS_CODE = 8
''Private Const C_DRV_POS_NAME = 9
'Private Const C_STATUS = 8
'Private Const C_REMARK = 9
'
'Private Const C_COLUMN_DETAIL = 4
'Private Const C_EQ_TYPE_CODE_DETAIL = 0
'Private Const C_RENT_GROUP_CODE_DETAIL = 1
'Private Const C_DRV_POS_CODE_DETAIL = 2
'Private Const C_DRV_POS_NAME_DETAIL = 3

Private Const C_COL_COUNT = 3
Private Const C_SEQ_NUMBER = 0
Private Const C_DETAIL_NAME = 1
Private Const C_VAULES_NAME = 2


Private mCurrentIndex As Long

Private mBUDGET_EQUIP_TYPE_CODE As String
Private mRENTER_TYPE_CODE As String
Private mRENTER_TYPE_NAME As String
Private mRENTER_CODE As String
Private mRENTER_TAX_ID As String

Private mRENTER_DOH_LEVEL_NAME As String
Private mRENTER_PARENT_NAME As String
Private mRENTER_ORG_CENTER As String

Private mRENTER_TITLE_NAME As String
Private mRENTER_FIRST_NAME As String
Private mRENTER_LAST_NAME As String
Private mRENTER_ORG_TYPE_NAME As String
Private mRENTER_WEBSITE As String
Private mRENTER_REMARK As String
Private mRENTER_STATUS As String
Private mRENTER_CARD_ID As String
Private mRENTER_MOBILE As String

Private mRECEIPT_ADDR1 As String
Private mRECEIPT_ADDR2 As String
Private mRECEIPT_PRV_NAME As String
Private mRECEIPT_POSTCODE As String
Private mRECEIPT_TEL As String
Private mRECEIPT_FAX As String

Private mDOC_ADDR1 As String
Private mDOC_ADDR2 As String
Private mDOC_PRV_NAME As String
Private mDOC_POSTCODE As String
Private mDOC_TEL As String
Private mDOC_FAX As String

Private mCON_CARD_ID As String
Private mCON_TITLE_NAME As String
Private mCON_FIRST_NAME As String
Private mCON_LAST_NAME As String
Private mCON_ADDR1 As String
Private mCON_ADDR2 As String
Private mCON_PRV_NAME As String
Private mCON_POSTCODE As String
Private mCON_TEL As String
Private mCON_FAX As String
Private mCON_MOBILE As String
Private mCON_EMAIL As String

Private mRowCountTmp As Long

Private mOverleyY As Double
Private WithEvents mVSP  As SVSP
Attribute mVSP.VB_VarHelpID = -1
Dim flaglastrec As Boolean
Dim flgsave_pr_Head As Boolean

Public Property Let LET_VSP(pValue As SVSP)
   Set mVSP = pValue
End Property

'Public Property Let FROM_EQ(pValue As String)
'   mEQ_TYPE_CODE_FROM = pValue
'End Property
'
'Public Property Let TO_EQ(pValue As String)
'   mEQ_TYPE_CODE_TO = pValue
'End Property
'
'Public Property Let GROUP_CODE(pValue As String)
'   mGROUP_CODE = pValue
'End Property

Public Property Let RENTER_TYPE_CODE(pValue As String)
   mRENTER_TYPE_CODE = pValue
End Property

Public Property Let RENTER_TYPE_NAME(pValue As String)
   mRENTER_TYPE_NAME = pValue
End Property


Public Property Let RENTER_CODE(pValue As String)
   mRENTER_CODE = pValue
End Property

Public Property Let RENTER_TAX_ID(pValue As String)
   mRENTER_TAX_ID = pValue
End Property

Public Property Let RENTER_TITLE_NAME(pValue As String)
   mRENTER_TITLE_NAME = pValue
End Property

Public Property Let RENTER_FIRST_NAME(pValue As String)
   mRENTER_FIRST_NAME = pValue
End Property

Public Property Let RENTER_LAST_NAME(pValue As String)
   mRENTER_LAST_NAME = pValue
End Property

Public Property Let RENTER_ORG_CENTER(pValue As String)
   mRENTER_ORG_CENTER = pValue
End Property

Public Property Let RENTER_DOH_LEVEL_NAME(pValue As String)
   mRENTER_DOH_LEVEL_NAME = pValue
End Property

Public Property Let RENTER_PARENT_NAME(pValue As String)
   mRENTER_PARENT_NAME = pValue
End Property

Public Property Let RENTER_ORG_TYPE_NAME(pValue As String)
   mRENTER_ORG_TYPE_NAME = pValue
End Property

Public Property Let RENTER_WEBSITE(pValue As String)
   mRENTER_WEBSITE = pValue
End Property

Public Property Let RENTER_REMARK(pValue As String)
   mRENTER_REMARK = pValue
End Property

Public Property Let RENTER_STATUS(pValue As String)
   mRENTER_STATUS = pValue
End Property

Public Property Let RENTER_CARD_ID(pValue As String)
   mRENTER_CARD_ID = pValue
End Property

Public Property Let RENTER_MOBILE(pValue As String)
   mRENTER_MOBILE = pValue
End Property


'Tab1
Public Property Let RECEIPT_ADDR1(pValue As String)
   mRECEIPT_ADDR1 = pValue
End Property

Public Property Let RECEIPT_ADDR2(pValue As String)
   mRECEIPT_ADDR2 = pValue
End Property

Public Property Let RECEIPT_PRV_NAME(pValue As String)
   mRECEIPT_PRV_NAME = pValue
End Property

Public Property Let RECEIPT_POSTCODE(pValue As String)
   mRECEIPT_POSTCODE = pValue
End Property

Public Property Let RECEIPT_TEL(pValue As String)
   mRECEIPT_TEL = pValue
End Property

Public Property Let RECEIPT_FAX(pValue As String)
   mRECEIPT_FAX = pValue
End Property


'Tab2
Public Property Let DOC_ADDR1(pValue As String)
   mDOC_ADDR1 = pValue
End Property

Public Property Let DOC_ADDR2(pValue As String)
   mDOC_ADDR2 = pValue
End Property

Public Property Let DOC_PRV_NAME(pValue As String)
   mDOC_PRV_NAME = pValue
End Property

Public Property Let DOC_POSTCODE(pValue As String)
   mDOC_POSTCODE = pValue
End Property

Public Property Let DOC_TEL(pValue As String)
   mDOC_TEL = pValue
End Property

Public Property Let DOC_FAX(pValue As String)
   mDOC_FAX = pValue
End Property


'Tab3
Public Property Let CON_CARD_ID(pValue As String)
   mCON_CARD_ID = pValue
End Property

Public Property Let CON_TITLE_NAME(pValue As String)
   mCON_TITLE_NAME = pValue
End Property

Public Property Let CON_FIRST_NAME(pValue As String)
   mCON_FIRST_NAME = pValue
End Property

Public Property Let CON_LAST_NAME(pValue As String)
   mCON_LAST_NAME = pValue
End Property

Public Property Let CON_ADDR1(pValue As String)
   mCON_ADDR1 = pValue
End Property

Public Property Let CON_ADDR2(pValue As String)
   mCON_ADDR2 = pValue
End Property

Public Property Let CON_PRV_NAME(pValue As String)
   mCON_PRV_NAME = pValue
End Property

Public Property Let CON_POSTCODE(pValue As String)
   mCON_POSTCODE = pValue
End Property

Public Property Let CON_TEL(pValue As String)
   mCON_TEL = pValue
End Property

Public Property Let CON_FAX(pValue As String)
   mCON_FAX = pValue
End Property

Public Property Let CON_MOBILE(pValue As String)
   mCON_MOBILE = pValue
End Property

Public Property Let CON_EMAIL(pValue As String)
   mCON_EMAIL = pValue
End Property

Private Sub cmdClose_Click()
   End
End Sub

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
Dim pFormat As String
Dim pData As String
Dim pData2 As String
Dim pCurY As Long
Dim i As Long
Dim REPORT_NAME As String
Dim REPORT_CODE_NAME As String
With mVSP

   lngFSize = .FontSize
   blnFBold = .FontBold
   tblBorder = .TableBorder
   lngstartY = .currentY
   
   .FontBold = G_FONTBOLDHEADER
   .FontName = G_FONTNAMEHEADER
   
   .FontSize = 16
   .FontBold = True
   .TableBorder = tbNone
   REPORT_NAME = "ข้อมูลทะเบียนผู้เช่ากรมทางหลวง"
   Call .AddTable("^15|^70|>15;", "", "|" & REPORT_NAME & "|" & ";", pcol)
   
   .FontSize = 16
   .FontBold = True
   .TableBorder = tbNone
   'Call .AddTable("^5|^90|^5;", "", "|" & REPORT_NAME & "|;", pcol)
   REPORT_CODE_NAME = "[" & mRENTER_CODE & "] " & mRENTER_FIRST_NAME
   Call .AddTable("^15|^70|>15;", "", "|" & REPORT_CODE_NAME & "|;", pcol)
   .FontSize = 9
   'Call .AddTable("<1|<99;", "", "|รหัสเครื่องจักรกล: " & " [ " & mAgrd.Data(mCurrentIndex, C_EQ_TYPE_CODE) & " ] |;", pCol)
     
   .TableBorder = tbColumns
   .DrawLine .MarginLeft, .currentY, .PageWidth - .MarginRight, .currentY
   pCurY = mVSP.currentY
   
   .FontSize = 13
   pData = "ลำดับที่|ข้อมูล|รายละเอียด"
   pFormat = "^1|^4|^4;"
   Call .AddTable(pFormat, "", pData, pcol)
   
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
   Set mAgrd = New CgrdArray
   Call mAgrd.init(C_COL_COUNT)
End Sub

Private Sub Class_Terminate()
   Set mAgrd = Nothing
   'Set mAgrd2 = Nothing
End Sub

Private Sub mVSP_EndPage()
On Error GoTo ErrHandle

      If mVSP.SaveFile Then
        If Not mVSP.CancelPrintFile Then mVSP.CancelPrintFile = True
      End If
      If flaglastrec = True Then mVSP.CancelPrintFile = False
      Call PrintFooterGlobal(mVSP, C_REPORT_NO)
      If mVSP.SaveFile Then
         If mVSP.CancelPrintFile Then mVSP.CancelPrintFile = False
      End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_EndPage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_EndPage", gErrhandler.LastErrMsg

End Sub

Private Sub mVSP_NewPage()
On Error GoTo ErrHandle
With mVSP
   
   If Not flgsave_pr_Head Then
      If .SaveFile Then
         If Not .CancelPrintFile Then .CancelPrintFile = True
      End If
   End If
   mOverleyY = .currentY
   Call PrintHeaderTable
   If Not flgsave_pr_Head Then
      If .SaveFile Then
         If .CancelPrintFile Then .CancelPrintFile = False
      End If
   End If
   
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

Private Function E2_RepEMSS264() As Boolean
On Error GoTo ErrHandle
Dim pSASDIN As Long
Dim pSASDOUT As Long
Dim pSASDIN2 As Long
Dim pSASDOUT2 As Long
Dim sData As String
Dim sData2 As String
Dim sOutput As String
Dim sRow As Long
Dim sRow2 As Long
Dim i As Long
Dim pData() As String
Dim pData2() As String
Dim pMsg As String
Dim pOldOrg As Long
Dim pOrgCount As Long
   E2_RepEMSS264 = False
   pSASDIN = gSASc.SASDAlloc
      
   If Not SASDClear(gSASc, pSASDIN) Then GoTo BEFORE_EXIT
   'input Data
'   If Len(Trim$(mEQ_TYPE_CODE_FROM)) > 0 Then
'      If Not SASDAddVar(gSASc, pSASDIN, "EQ_TYPE_CODE_FR", mEQ_TYPE_CODE_FROM) Then GoTo BEFORE_EXIT
'   End If
'   If Len(Trim$(mEQ_TYPE_CODE_TO)) > 0 Then
'      If Not SASDAddVar(gSASc, pSASDIN, "EQ_TYPE_CODE_TO", mEQ_TYPE_CODE_TO) Then GoTo BEFORE_EXIT
'   End If
'   If Len(Trim$(mGROUP_CODE)) > 0 Then
'      If Not SASDAddVar(gSASc, pSASDIN, "GROUP_CODE", mGROUP_CODE) Then GoTo BEFORE_EXIT
'   End If
'
'   If Not AddEXtra_Var(gSASc, pSASDIN) Then GoTo BEFORE_EXIT
'
'   If Not CallService(gSASc, "E2_RepEMSS264", pSASDIN, pSASDOUT, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

' ***************************** Data Head ******************************
   'Check data
   'sData = gSASc.SASDGetValue(pSASDOUT, "RET_CODE")
   'pMsg = gSASc.SASDGetValue(pSASDOUT, "RET_MSG")
'   If Not SASDShow_Return_Get(gSASc, pSASDOUT) Then GoTo BEFORE_EXIT
'
'   sRow = val(gSASc.SASDGetValue(pSASDOUT, "ROW_COUNT"))
   mAgrd.Clear
   
   i = 1

      ReDim pData(C_COL_COUNT) As String
   
   ' - - - Tab 1 - - -
      pData(0) = CStr(i)
      pData(1) = "รหัสผู้เช่า"
      pData(2) = mRENTER_CODE
      Call mAgrd.Add(pData())
      i = i + 1
      
      pData(0) = CStr(i)
      pData(1) = "เลขประจำตัวเสียภาษี"
      pData(2) = mRENTER_TAX_ID
      Call mAgrd.Add(pData())
      i = i + 1
   
      pData(0) = CStr(i)
      pData(1) = "ชื่อหน่วยงาน"
      pData(2) = mRENTER_FIRST_NAME
      Call mAgrd.Add(pData())
      i = i + 1
      
      pData(0) = CStr(i)
      pData(1) = "ระดับหน่วยงาน"
      pData(2) = mRENTER_DOH_LEVEL_NAME
      Call mAgrd.Add(pData())
      i = i + 1
      
      pData(0) = CStr(i)
      pData(1) = "ภายใต้สังกัด/หน่วยงาน"
      pData(2) = mRENTER_PARENT_NAME
      Call mAgrd.Add(pData())
      i = i + 1
      
      pData(0) = CStr(i)
      pData(1) = "ส่วนกลาง/ส่วนภูมิภาค"
      pData(2) = mRENTER_ORG_CENTER
      Call mAgrd.Add(pData())
      i = i + 1
      
      pData(0) = CStr(i)
      pData(1) = "ประเภทงาน"
      pData(2) = mRENTER_ORG_TYPE_NAME
      Call mAgrd.Add(pData())
      i = i + 1
      
      pData(0) = CStr(i)
      pData(1) = "Website"
      pData(2) = mRENTER_WEBSITE
      Call mAgrd.Add(pData())
      i = i + 1
      
      pData(0) = CStr(i)
      pData(1) = "หมายเหตุ"
      pData(2) = mRENTER_REMARK
      Call mAgrd.Add(pData())
      i = i + 1
      
      pData(0) = CStr(i)
      pData(1) = "สถานะ"
      pData(2) = mRENTER_STATUS
      Call mAgrd.Add(pData())
      i = i + 1
      
      
      
      ' - - - Tab 2 - - -
      pData(0) = CStr(i)
      pData(1) = "ที่อยู่บรรทัดที่ 1"
      pData(2) = mRECEIPT_ADDR1
      Call mAgrd.Add(pData())
      i = i + 1
      
      pData(0) = CStr(i)
      pData(1) = "ที่อยู่บรรทัดที่ 2"
      pData(2) = mRECEIPT_ADDR2
      Call mAgrd.Add(pData())
      i = i + 1
      
      pData(0) = CStr(i)
      pData(1) = "จังหวัด"
      pData(2) = mRECEIPT_PRV_NAME
      Call mAgrd.Add(pData())
      i = i + 1
      
      pData(0) = CStr(i)
      pData(1) = "รหัสไปรษณีย์"
      pData(2) = mRECEIPT_POSTCODE
      Call mAgrd.Add(pData())
      i = i + 1
      
      pData(0) = CStr(i)
      pData(1) = "โทรศัพท์"
      pData(2) = mRECEIPT_TEL
      Call mAgrd.Add(pData())
      i = i + 1
      
      pData(0) = CStr(i)
      pData(1) = "โทรสาร"
      pData(2) = mRECEIPT_FAX
      Call mAgrd.Add(pData())
      i = i + 1
      
      
      
       ' - - - Tab 3 - - -
      pData(0) = CStr(i)
      pData(1) = "ที่อยู่บรรทัดที่ 1"
      pData(2) = mDOC_ADDR1
      Call mAgrd.Add(pData())
      i = i + 1
      
      pData(0) = CStr(i)
      pData(1) = "ที่อยู่บรรทัดที่ 2"
      pData(2) = mDOC_ADDR2
      Call mAgrd.Add(pData())
      i = i + 1
      
      pData(0) = CStr(i)
      pData(1) = "จังหวัด"
      pData(2) = mDOC_PRV_NAME
      Call mAgrd.Add(pData())
      i = i + 1
      
      pData(0) = CStr(i)
      pData(1) = "รหัสไปรษณีย์"
      pData(2) = mDOC_POSTCODE
      Call mAgrd.Add(pData())
      i = i + 1
      
      pData(0) = CStr(i)
      pData(1) = "โทรศัพท์"
      pData(2) = mDOC_TEL
      Call mAgrd.Add(pData())
      i = i + 1
      
      pData(0) = CStr(i)
      pData(1) = "โทรสาร"
      pData(2) = mDOC_FAX
      Call mAgrd.Add(pData())
      i = i + 1
      
      
       ' - - - Tab 4 - - -
      pData(0) = CStr(i)
      pData(1) = "หมายเลขบัตรประจำตัวประชาชน"
      pData(2) = mCON_CARD_ID
      Call mAgrd.Add(pData())
      i = i + 1
      
      pData(0) = CStr(i)
      pData(1) = "คำนำหน้า"
      pData(2) = mCON_TITLE_NAME
      Call mAgrd.Add(pData())
      i = i + 1
      
      pData(0) = CStr(i)
      pData(1) = "ชื่อ"
      pData(2) = mCON_FIRST_NAME
      Call mAgrd.Add(pData())
      i = i + 1
      
      pData(0) = CStr(i)
      pData(1) = "สกุล"
      pData(2) = mCON_LAST_NAME
      Call mAgrd.Add(pData())
      i = i + 1
       
      pData(0) = CStr(i)
      pData(1) = "ที่อยู่บรรทัดที่ 1"
      pData(2) = mCON_ADDR1
      Call mAgrd.Add(pData())
      i = i + 1
      
      pData(0) = CStr(i)
      pData(1) = "ที่อยู่บรรทัดที่ 2"
      pData(2) = mCON_ADDR2
      Call mAgrd.Add(pData())
      i = i + 1
      
      pData(0) = CStr(i)
      pData(1) = "จังหวัด"
      pData(2) = mCON_PRV_NAME
      Call mAgrd.Add(pData())
      i = i + 1
      
      pData(0) = CStr(i)
      pData(1) = "รหัสไปรษณีย์"
      pData(2) = mCON_POSTCODE
      Call mAgrd.Add(pData())
      i = i + 1
      
      pData(0) = CStr(i)
      pData(1) = "โทรศัพท์"
      pData(2) = mCON_TEL
      Call mAgrd.Add(pData())
      i = i + 1
      
      pData(0) = CStr(i)
      pData(1) = "โทรศัพท์เคลื่อนที่"
      pData(2) = mCON_MOBILE
      Call mAgrd.Add(pData())
      i = i + 1
      
      pData(0) = CStr(i)
      pData(1) = "โทรสาร"
      pData(2) = mCON_FAX
      Call mAgrd.Add(pData())
      i = i + 1
      
      pData(0) = CStr(i)
      pData(1) = "อีเมล์"
      pData(2) = mCON_EMAIL
      Call mAgrd.Add(pData())
      i = i + 1
   
     mRowCountTmp = i


'   For i = 1 To sRow
'      pData = Split(SASDGetValue_Array(gSASc, pSASDOUT, "RECORD", i - 1), "|")
'      Call mAgrd.Add(pData())
'   Next i
   
   
   
' ***************************** Data Detail ******************************
   
'   sData2 = gSASc.SASDGetValue(pSASDOUT, "RET_CODE_2")
'   'pMsg = gSASc.SASDGetValue(pSASDOUT, "RET_MSG_2")
'   If Not SASDShow_Return_Get(gSASc, pSASDOUT) Then GoTo BEFORE_EXIT
'
'   sRow2 = val(gSASc.SASDGetValue(pSASDOUT, "ROW_COUNT_2"))
'   mAgrd2.Clear
'
'   For i = 1 To sRow2
'      pData2 = Split(SASDGetValue_Array(gSASc, pSASDOUT, "RECORD_2", i - 1), "|")
'      Call mAgrd2.Add(pData2())
'   Next i
   
   
   
   
   E2_RepEMSS264 = True
   Call gSASc.SASDFree(pSASDIN)

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "E2_RepEMSS264")
   Err.Raise gErrhandler.LastErrNo, "E2_RepEMSS264", gErrhandler.LastErrMsg
End Function

Public Function PrintReport() As Boolean
On Error GoTo ErrHandle
   Dim i As Long
   Dim j As Long
   Dim k As Long
   Dim X As Long
   Dim pCurY As Long
   Dim pFormat As String
   Dim pData As String
   Dim pcol() As Long
   Dim pDOHCount As Long
   Dim pSumCount As Long
   Dim pOldDoh As String
   Dim pOldOrg As String
   Dim pStatus As String
   Dim pRENT_TYPE_CODE As String
   PrintReport = False
   
   Call E2_RepEMSS264
    
   With mVSP
      .Orientation = orPortrait 'orLandscape
      .MarginLeft = G_MARGINLEFT
      .MarginRight = G_MARGINRIGHT
      .MarginBottom = G_MARGINBOTTOM
      .MarginTop = G_MARGINTOP
      .FontSize = 13
      flaglastrec = False
      flgsave_pr_Head = True
      mCurrentIndex = 1
      .StartDoc
      flgsave_pr_Head = False
      
      
      For i = 1 To mRowCountTmp - 1
         mCurrentIndex = i
         
         pFormat = "^1|<4|<4;"
         pData = mAgrd.DATA(i, C_SEQ_NUMBER) & "|" & _
         mAgrd.DATA(i, C_DETAIL_NAME) & "|" & _
         mAgrd.DATA(i, C_VAULES_NAME) & "|" & ";"
   
         pCurY = .currentY
         .TableBorder = tbBoxColumns
         mVSP.FontBold = False
         If i = 1 Then Call mVSP.AddTable("<100|;", "", "รายละเอียดผู้เช่า|;", pcol(), , , , , , , True)
         If i = 11 Then Call mVSP.AddTable("<100|;", "", "ที่อยู่ตามใบเสร็จ|;", pcol(), , , , , , , True)
         If i = 17 Then Call mVSP.AddTable("<100|;", "", "ที่อยู่สำหรับส่งเอกสาร|;", pcol(), , , , , , , True)
         If i = 23 Then Call mVSP.AddTable("<100|;", "", "ผู้ติดต่อ|;", pcol(), , , , , , , True)
         
         Call mVSP.AddTable(pFormat, "", pData, pcol(), , , , , , , True)
      Next i
      
      mVSP.FontBold = True
      .TableBorder = tbNone
      flaglastrec = True
      .EndDoc
      Call PrintOverlayPageNo(mVSP, , mOverleyY)
   End With
   PrintReport = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintReport")
   Err.Raise gErrhandler.LastErrNo, "PrintReport", gErrhandler.LastErrMsg
End Function




