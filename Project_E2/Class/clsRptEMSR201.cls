VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSR201"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME As String = "clsRptEMSR201"
Private Const C_REPORT_NO As String = "EMSR201"
Private WithEvents mVSP  As SVSP
Attribute mVSP.VB_VarHelpID = -1

Private mAgrd As CgrdArray
Private Const C_COLUMN = 25
Private Const C_DOH_ID = 0
Private Const C_DOH_NO = 1
Private Const C_ORG_ID = 2
Private Const C_R_CODE = 3
Private Const C_ORG_NAME = 4
Private Const C_DOC_DATE = 5
Private Const C_HOLIDAY_FLAG = 6
Private Const C_ROAD_NO = 7
Private Const C_ROAD_KM = 8
Private Const C_WORK_W = 9
Private Const C_WORK_M = 10
Private Const C_WORK_C = 11
Private Const C_WORK_V = 12
Private Const C_WORK_O = 13
Private Const C_OTHER_ORG_CODE = 14
Private Const C_WORK_F = 15
Private Const C_WORK_R = 16
Private Const C_WORK_S = 17
Private Const C_OIL_TYPE = 18
Private Const C_OIL_NAME = 19
Private Const C_OIL_AMOUNT = 20
Private Const C_METER_END_OF_DAY = 21
Private Const C_WORK_N = 22
Private Const C_WORK_U = 23
Private Const C_WORK_Y = 24

Private Const C_NAME_BENZINE = 1
Private Const C_NAME_DIESEL = 2
Private Const C_NAME_OTHER = 3

Private mCurrentIndex As Long

Private mBUDGET_YEAR As Long
Private mDOC_DATE_FROM As String
Private mDOC_DATE_TO As String
Private mORG_CODE_FROM As String
Private mORG_CODE_TO As String
Private mEQ_TYPE_CODE_FROM As String
Private mEQ_TYPE_CODE_TO As String
Private mEQ_TYPE_NAME_FROM As String
Private mEQ_TYPE_NAME_TO As String
Private mEQ_GROUP_CODE_FROM As String
Private mEQ_GROUP_CODE_TO As String
Private mEQ_GROUP_NAME_FROM As String
Private mEQ_GROUP_NAME_TO As String
Private REPORT_NAME As String
Private mYY As String
Private mDOH_NO As String
Private flaglastrec As Boolean
Private flgsave_pr_Head As Boolean
Private mOverleyY As Double
Private strCondition As String

Private orgPage As String
Private mOrgPage As String

Public Property Let EQ_YYYY(pValue As String)
   mYY = pValue
End Property

Public Property Let DOH_NO(pValue As String)
   mDOH_NO = pValue
End Property

Public Property Let LET_REPORT_NAME(pValue As String)
   REPORT_NAME = pValue
End Property

Public Property Let BUDGET_YEAR(pValue As Long)
   mBUDGET_YEAR = pValue
End Property

Public Property Let DOC_DATE_FROM(pValue As String)
   mDOC_DATE_FROM = pValue
End Property

Public Property Let DOC_DATE_TO(pValue As String)
   mDOC_DATE_TO = pValue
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

Public Property Let EQ_TYPE_NAME_FROM(pValue As String)
   mEQ_TYPE_NAME_FROM = pValue
End Property

Public Property Let EQ_TYPE_NAME_TO(pValue As String)
   mEQ_TYPE_NAME_TO = pValue
End Property

Public Property Let EQ_GROUP_CODE_FROM(pValue As String)
   mEQ_GROUP_CODE_FROM = pValue
End Property

Public Property Let EQ_GROUP_CODE_TO(pValue As String)
   mEQ_GROUP_CODE_TO = pValue
End Property

Public Property Let EQ_GROUP_NAME_FROM(pValue As String)
   mEQ_GROUP_NAME_FROM = pValue
End Property

Public Property Let EQ_GROUP_NAME_TO(pValue As String)
   mEQ_GROUP_NAME_TO = pValue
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
Dim mCol() As Long
Dim pformat As String
Dim pData As String
Dim pCurY As Long
With mVSP

Dim sHead1 As String
Dim sHead2 As String
Dim sExportData As String

    'If gEC1WorkYFlag Then
    '    sHead1 = "^8|^4|^16|^20|^8|^24|^15|^8;"
    '    sHead2 = "^8|^4|^9|^7|^4|^4|^4|^4|^4|^8|^4|^4|^4|^4|^4|^4|^5|^5|^5|^8;"
    'Else
    '    sHead1 = "^8|^4|^16|^20|^9|^20|^18|^8;"
    '    sHead2 = "^8|^4|^9|^7|^4|^4|^4|^4|^4|^9|^4|^4|^4|^4|^4|^6|^6|^6|^8;"
    'End If
    sHead1 = "^8|^4|^16|^20|^8|^24|^15|^8;"
    sHead2 = "^8|^4|^9|^7|^4|^4|^4|^4|^4|^8|^4|^4|^4|^4|^4|^4|^5|^5|^5|^8;"
    
   lngFSize = .FontSize
   blnFBold = .FontBold
   tblBorder = .TableBorder
   lngstartY = .currentY
   
   .FontBold = G_FONTBOLDHEADER
   .FontName = G_FONTNAMEHEADER
   .FontSize = G_FONTSIZEHEADER - 1
   .FontBold = True
       
   .TableBorder = tbNone

   
   .TableBorder = tbColumns
   .DrawLine .MarginLeft, .currentY, .PageWidth - .MarginRight, .currentY
   pCurY = mVSP.currentY
   pData = "ว/ด/ป|วัน|สถานที่ปฏิบัติงาน|ชั่วโมงที่ปฏิบัติงาน|รหัสหน่วยงาน|ชั่วโมงที่ไม่ปฏิบัติงาน|น้ำมันเชื้อเพลิงที่เติม(ลิตร)|มิเตอร์"
   sExportData = "ศูนย์|ว/ด/ป|วัน|สถานที่ปฏิบัติงาน||ชั่วโมงที่ปฏิบัติงาน|||||รหัสหน่วยงาน|ชั่วโมงที่ไม่ปฏิบัติงาน||||||น้ำมันเชื้อเพลิงที่เติม(ลิตร)|||มิเตอร์"
   'Call .AddExportCol("ศูนย์|")
   Call .AddTable(sHead1, "", pData, mCol, , , , , False, True, , , , , , , sExportData)
   .DrawLine .MarginLeft + mCol(1), .currentY, .MarginLeft + mCol(3), .currentY
   .DrawLine .MarginLeft + mCol(4), .currentY, .MarginLeft + mCol(6), .currentY

   pData = "|หยุด|หมายเลข|กิโล|W|M|C|V|O|ที่ปฏิบัติงาน|F|R|S|N|U|Y|เบน|ดี|อื่นๆ|เลิกงาน;"
   Call .AddExportCol("เครื่องจักรกล|")
   Call .AddTable(sHead2, "", pData, mCol, , , , , False, True)
   
   Call .AddExportCol("|")
   pData = "|(/)|สายทาง|เมตร||||||อื่นๆ (O)|||||||ซิน|เซล||"
   Call .AddTable(sHead2, "", pData, mCol, , , , , False, True)
   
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
   Call mAgrd.init(C_COLUMN)
End Sub

Private Sub Class_Terminate()
   Set mAgrd = Nothing
End Sub

Private Sub mVSP_EndPage()
On Error GoTo ErrHandle
   Dim mCol() As Long
   With mVSP
      Call .DrawLine(.MarginLeft, .currentY, .PageWidth - .MarginRight, .currentY)
   
      .CancelPrintFile = .SaveFile And Not flaglastrec
   
      Call printfooter(mVSP, C_REPORT_NO)
   
      .CancelPrintFile = False
   End With
   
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

   Dim sOrg_name As String
   Dim mCol() As Long
   Dim mtborder As TableBorderSettings
   
   With mVSP
   
      .CancelPrintFile = .SaveFile And IIf(.CurrentPage > 1, True, False)
      
      mtborder = .TableBorder
   
      sOrg_name = "[" & Format_Org(mAgrd.data(mCurrentIndex, C_R_CODE)) & "]" & mAgrd.data(mCurrentIndex, C_ORG_NAME)
      'Call DrawHeaderFooter(mVSP, C_REPORT_NO, REPORT_NAME, sOrg_name, GetServerUserDate(True))
      mOrgPage = sOrg_name
      
      Call PrintHeaderGlobal(mVSP, REPORT_NAME, gCurrBudgetEquipDesc, "", , , , , , strCondition)
      
      .ForceExportData = False
   
      Call .AddTable("<100|;", "", sOrg_name & "|;", mCol)
      
      .ForceExportData = True
      
      Call PrintHeaderTable
      
      mYY = .currentY
      .TableBorder = mtborder
      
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

Private Function E2_RepEMSR201() As Boolean
On Error GoTo ErrHandle
Dim pSASDIN As Long
Dim pSASDOUT As Long
Dim sData As String
Dim sOutput As String
Dim sRow As Long
Dim i As Long
Dim pData() As String
Dim pMsg As String
   E2_RepEMSR201 = False
   pSASDIN = gSASc.SASDAlloc

   strCondition = ""
   
   If mDOC_DATE_FROM <> "" And mDOC_DATE_TO <> "" Then
      strCondition = strCondition & "วันที่จาก " & ThaiDate(mDOC_DATE_FROM) & _
                        " ถึง " & ThaiDate(mDOC_DATE_TO)
   ElseIf mDOC_DATE_FROM <> "" Then
      strCondition = strCondition & "วันที่ " & ThaiDate(mDOC_DATE_FROM)
   End If
   
   If mEQ_TYPE_CODE_FROM <> "" And mEQ_TYPE_CODE_TO <> "" Then
      strCondition = strCondition & ", รหัสเครื่องจักรกล จาก [" & mEQ_TYPE_CODE_FROM & "] " & mEQ_TYPE_NAME_FROM & _
                     " ถึง [" & mEQ_TYPE_CODE_TO & "] " & mEQ_TYPE_NAME_TO
   ElseIf mEQ_TYPE_CODE_FROM <> "" Then
      strCondition = strCondition & ", รหัสเครื่องจักรกล  [" & mEQ_TYPE_CODE_FROM & "] " & mEQ_TYPE_NAME_FROM
   End If
   
   
   
   If mEQ_GROUP_CODE_FROM <> "" And mEQ_GROUP_CODE_TO <> "" Then
      strCondition = strCondition & ", กลุ่มเครื่องจักรกล จาก [" & mEQ_GROUP_CODE_FROM & "] " & mEQ_GROUP_NAME_FROM & _
                     " ถึง [" & mEQ_GROUP_CODE_TO & "] " & mEQ_GROUP_NAME_TO
   ElseIf mEQ_GROUP_CODE_FROM <> "" Then
      strCondition = strCondition & ", กลุ่มเครื่องจักรกล  [" & mEQ_GROUP_CODE_FROM & "] " & mEQ_GROUP_NAME_FROM
   End If
   
   If mDOH_NO <> "" Then
      strCondition = strCondition & ", หมายเลขเครื่องจักรกล " & Format_Machine(mDOH_NO)
   End If
   
   If mYY <> "" Then
      strCondition = strCondition & ", ปี ค.ศ. ที่ผลิต " & mYY
   End If
   
   
   
   If Not SASDClear(gSASc, pSASDIN) Then GoTo BEFORE_EXIT
   'input Data
   If Not SASDAddVar(gSASc, pSASDIN, "BUDGET_YEAR", mBUDGET_YEAR) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASDIN, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASDIN, "DOC_DATE_FROM", mDOC_DATE_FROM) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASDIN, "DOC_DATE_TO", mDOC_DATE_TO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASDIN, "ORG_CODE_FROM", mORG_CODE_FROM) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASDIN, "ORG_CODE_TO", mORG_CODE_TO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASDIN, "EQ_TYPE_CODE_FR", mEQ_TYPE_CODE_FROM) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASDIN, "EQ_TYPE_CODE_TO", mEQ_TYPE_CODE_TO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASDIN, "BUDGET_TYPE", gCurrBudgetType) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSASc, pSASDIN, "RENT_GROUP_CODE_FR", mEQ_GROUP_CODE_FROM) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASDIN, "RENT_GROUP_CODE_TO", mEQ_GROUP_CODE_TO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASDIN, "DOH_NO", mDOH_NO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASDIN, "EQ_YYYY", mYY) Then GoTo BEFORE_EXIT
   
   
   If Not CallService(gSASc, "E2_RepEMSR201", pSASDIN, pSASDOUT, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   sData = gSASc.SASDGetValue(pSASDOUT, "RET_CODE")
   pMsg = gSASc.SASDGetValue(pSASDOUT, "RET_MSG")
   If Not SASDShow_Return_Get(gSASc, pSASDOUT) Then GoTo BEFORE_EXIT
   sRow = val(gSASc.SASDGetValue(pSASDOUT, "ROW_COUNT"))
   ReDim pData(0 To C_COLUMN)
   For i = 1 To sRow
      pData = Split(SASDGetValue_Array(gSASc, pSASDOUT, "RECORD", i - 1), "|")
      Call mAgrd.Add(pData())
   Next i
   E2_RepEMSR201 = True
   Call gSASc.SASDFree(pSASDIN)

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "E2_RepEMSR201")
   Err.Raise gErrhandler.LastErrNo, "E2_RepEMSR201", gErrhandler.LastErrMsg
End Function

Public Function PrintReport() As Boolean
On Error GoTo ErrHandle
   Dim i As Long
   Dim pOldOrg As String
   Dim pOldNo As String
   Dim pCurY As Long
   Dim pformat As String
   Dim pData As String
   Dim pcol() As Long
   Dim NotPrintHead As Boolean
   Dim sDetail As String
   
   'If gEC1WorkYFlag Then
   '   sDetail = "^8|^4|^9|^7|^4|^4|^4|^4|^4|^8|^4|^4|^4|^4|^4|^4|^5|^5|^5|^8;"
   'Else
   '   sDetail = "^8|^4|^9|>7|>4|>4|>4|>4|>4|^9|>4|>4|>4|>4|>4|>6|>6|>6|>8;"
   'End If
   sDetail = "^8|^4|^9|>7|>4|>4|>4|>4|>4|^8|>4|>4|>4|>4|>4|>4|>5|>5|>5|>8;"
   
   PrintReport = False
   Call E2_RepEMSR201
   With mVSP
   .Orientation = orLandscape
   .MarginLeft = G_MARGINLEFT
   .MarginRight = G_MARGINRIGHT
   .MarginBottom = G_MARGINBOTTOM
   .MarginTop = G_MARGINTOP
   mCurrentIndex = 1
   pOldOrg = mAgrd.data(mCurrentIndex, C_R_CODE)
   pOldNo = mAgrd.data(mCurrentIndex, C_DOH_NO)
   NotPrintHead = True
   flgsave_pr_Head = True
   flaglastrec = False
   
   .StartDoc
   
   flgsave_pr_Head = False
   
   For i = 1 To mAgrd.ItemCount
      mCurrentIndex = i
      If pOldOrg <> mAgrd.data(mCurrentIndex, C_R_CODE) Then
         NotPrintHead = True
         pOldOrg = mAgrd.data(mCurrentIndex, C_R_CODE)
         .NewPage
      End If
      If pOldNo <> mAgrd.data(mCurrentIndex, C_DOH_NO) Or NotPrintHead Then
         NotPrintHead = False
         pOldNo = mAgrd.data(mCurrentIndex, C_DOH_NO)
         .TableBorder = tbNone
         pCurY = .currentY
         .DrawLine .MarginLeft, .currentY, .PageWidth - .MarginRight, .currentY

         Call .AddTable("<1|<99;", "", "|หมายเลขเครื่องจักรกล:" & Format_Machine(mAgrd.data(i, C_DOH_NO)), pcol(), , , , , , True)
'         .DrawLine .MarginLeft, pCurY, .MarginLeft, .currentY
'         .DrawLine .PageWidth - .MarginRight, pCurY, .PageWidth - .MarginRight, .currentY
         .DrawLine .MarginLeft, mYY, .MarginLeft, .currentY
         .DrawLine .PageWidth - .MarginRight, mYY, .PageWidth - .MarginRight, .currentY
         .DrawLine .MarginLeft, .currentY, .PageWidth - .MarginRight, .currentY
      End If
      pCurY = .currentY
      
 '"^7|^4|^9|<7|>4|>4|>4|>4|>4|^9|>4|>4|>4|>4|>4|>6|>6|>6|>6;"
      pData = BCDate(UserDate(mAgrd.data(i, C_DOC_DATE), True)) & "|" & _
      IIf(mAgrd.data(i, C_HOLIDAY_FLAG) = "Y", "/", "") & "|" & _
      mAgrd.data(i, C_ROAD_NO) & "|" & _
      Format_Number(mAgrd.data(i, C_ROAD_KM), 0) & "|" & _
      N02Dash(mAgrd.data(i, C_WORK_W)) & "|" & _
      N02Dash(mAgrd.data(i, C_WORK_M)) & "|" & _
      N02Dash(mAgrd.data(i, C_WORK_C)) & "|" & _
      N02Dash(mAgrd.data(i, C_WORK_V)) & "|" & _
      N02Dash(mAgrd.data(i, C_WORK_O)) & "|" & _
      mAgrd.data(i, C_OTHER_ORG_CODE) & "|" & _
      N02Dash(mAgrd.data(i, C_WORK_F)) & "|" & _
      N02Dash(mAgrd.data(i, C_WORK_R)) & "|" & _
      N02Dash(mAgrd.data(i, C_WORK_S)) & "|" & _
      N02Dash(mAgrd.data(i, C_WORK_N)) & "|" & _
      N02Dash(mAgrd.data(i, C_WORK_U)) & "|"
      
      'If gEC1WorkYFlag Then
      '  pData = pData & N02Dash(mAgrd.data(i, C_WORK_Y)) & "|"
     'End If
     pData = pData & N02Dash(mAgrd.data(i, C_WORK_Y)) & "|"
      
      If mAgrd.data(i, C_OIL_TYPE) = C_NAME_BENZINE Then
         pData = pData & N02Dash(mAgrd.data(i, C_OIL_AMOUNT)) & "|-|-"
      ElseIf mAgrd.data(i, C_OIL_TYPE) = C_NAME_DIESEL Then
         pData = pData & "-|" & N02Dash(mAgrd.data(i, C_OIL_AMOUNT)) & "|-"
      Else
         pData = pData & "-|-|" & N02Dash(mAgrd.data(i, C_OIL_AMOUNT))
      End If
      pData = pData & "|" & N02Dash(mAgrd.data(i, C_METER_END_OF_DAY)) & ";"
      .TableBorder = tbColumns
      Call .AddExportCol(mOrgPage)
      Call .AddTable(sDetail, "", pData, pcol(), , , , , , True)
      flgsave_pr_Head = True
      .DrawLine .MarginLeft, mYY, .MarginLeft, .currentY
         .DrawLine .PageWidth - .MarginRight, mYY, .PageWidth - .MarginRight, .currentY
   Next i
   flaglastrec = True
   .EndDoc
   Call modUtil.PrintOverlayPageNo(mVSP, , 580)
   End With
   PrintReport = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintReport")
   Err.Raise gErrhandler.LastErrNo, "PrintReport", gErrhandler.LastErrMsg
End Function


Private Function N02Dash(pString As Variant) As String
On Error GoTo ErrHandle
   N02Dash = "-"
   If pString <> "" Then
      N02Dash = Format_Number(pString, 0, False)
   End If
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "N02Dash")
   Err.Raise gErrhandler.LastErrNo, "N02Dash", gErrhandler.LastErrMsg
End Function

Private Sub printfooter(mVSP As SVSP, SCREEN_ID As String)
Dim yy As String
Dim XX As String
Dim blnFBold As Boolean
Dim lngFSize As Long
Dim tblBorder As TableBorderSettings

   With mVSP
   
      lngFSize = .FontSize
      blnFBold = .FontBold
      tblBorder = .TableBorder
   
      .FontName = G_FONTNAMEBOTTOM
      .FontSize = G_FONTSIZEBOTTOM
      .FontBold = G_FONTBOLDBOTTOM
   
      yy = mVSP.currentY
      XX = mVSP.currentX
      .currentX = mVSP.MarginLeft
'      .currentY = mVSP.PageHeight - (mVSP.MarginBottom + 400) 'Comment 26/5/2004
      .currentY = mVSP.PageHeight - (mVSP.MarginBottom - 100) 'Add 26/5/2004
      .DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
      .TextAlign = taLeftMiddle
      .Text = "รหัสรายงาน : " & SCREEN_ID
      .TextAlign = taCenterMiddle
      .Text = "กรมทางหลวง"
      .TextAlign = taRightMiddle
      .Text = "ผู้พิมพ์ : " & gUser.UserName & " (" & gUser.ORG_CODE & "-" & gUser.Org_SubCode & ")"
      .currentX = XX
      .currentY = yy
      
      .FontSize = lngFSize
      .FontBold = blnFBold
      .TableBorder = tblBorder
      
   End With
End Sub
