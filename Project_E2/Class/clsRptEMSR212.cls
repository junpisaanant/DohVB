VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSR212"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME As String = "clsRptEMSR212"
Private Const C_REPORT_NO As String = "EMSR212"
Private WithEvents mVSP  As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mAgrd As CgrdArray
Private Const C_COLUMN = 11
Private Const C_RENT_ORG_ID = 0
Private Const C_F_ORG_CODE = 1
Private Const C_ORG_NAME = 2
Private Const C_BEGIN_DATE = 3
Private Const C_EQ_TYPE_CODE = 4
Private Const C_EQ_TYPE_NAME = 5
Private Const C_PR_EQ_TYPE_CODE = 6
Private Const C_PR_RENT_TYPE_CODE = 7
Private Const C_PR_RENT_TYPE_NAME = 8
Private Const C_COMPANY_NAME = 9
Private Const C_RENT_AMOUNT = 10

Private mCurrentIndex As Long
Private mDOC_DATE_FROM As String
Private mDOC_DATE_TO As String
Private mORG_CODE_FROM As String
Private mORG_CODE_TO As String
Private sumOrg As Double

Private REPORT_NAME As String
Dim flaglastrec As Boolean
Dim flgsave_pr_Head As Boolean
Private mOverleyY As Double
Public Property Let LET_REPORT_NAME(pValue As String)
   REPORT_NAME = pValue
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
   
   .FontBold = G_FONTBOLDHEADER
   .FontName = G_FONTNAMEHEADER
'   .FontSize = 12
'   '.FontBold = True
       
   .TableBorder = tbNone

   'Call .AddTable("^5|^90|^5;", "", "|" & REPORT_NAME & "|;", pcol)
   'Call .AddTable("^5|^90|^5;", "", "|" & "หน่วยงาน" & " " & Left$(mAgrd.data(mCurrentIndex, C_F_ORG_CODE), 3) & "-" & Right$(mAgrd.data(mCurrentIndex, C_F_ORG_CODE), 2) & "[" & mAgrd.data(mCurrentIndex, C_ORG_NAME) & "] วันที่ " & BCDate(UserDate(mDOC_DATE_FROM, True)) & IIf(Len(mDOC_DATE_TO) > 0, " - " & BCDate(UserDate(mDOC_DATE_TO, True)), "") & "|;", pcol())
     

   
   .TableBorder = tbColumns
   .DrawLine .MarginLeft, .currentY + 45, .PageWidth - .MarginRight, .currentY + 45
   pCurY = mVSP.currentY
   
   .FontSize = 12
   pData = "วันที่เริ่มเช่า|กลุ่มเครื่องจักรกล|กลุ่มค่าเช่า|ประเภทค่าเช่า|บริษัท|จำนวนเงิน;"
   pformat = "^10|^18|^15|^15|^32|^10;"
   Call .AddTable(pformat, "", pData, pCol)
   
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
   If Not flgsave_pr_Head Then
      If mVSP.SaveFile Then
         If Not mVSP.CancelPrintFile Then mVSP.CancelPrintFile = True
      End If
   End If
   mOverleyY = mVSP.currentY
   Call PrintHeaderGlobal(mVSP, REPORT_NAME, "หน่วยงาน" & " " & Left$(mAgrd.DATA(mCurrentIndex, C_F_ORG_CODE), 3) & "-" & Right$(mAgrd.DATA(mCurrentIndex, C_F_ORG_CODE), 2) & "[" & mAgrd.DATA(mCurrentIndex, C_ORG_NAME) & "] วันที่ " & BCDate(UserDate(mDOC_DATE_FROM, True)) & IIf(Len(mDOC_DATE_TO) > 0, " - " & BCDate(UserDate(mDOC_DATE_TO, True)), ""), GetServerUserDate(True))
   Call PrintHeaderTable
   
   If Not flgsave_pr_Head Then
      If mVSP.SaveFile Then
         If Not mVSP.CancelPrintFile Then mVSP.CancelPrintFile = True
      End If
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_NewPage")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function E2_RepEMSR212() As Boolean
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
   E2_RepEMSR212 = False
   pSASDIN = gSASc.SASDAlloc
   mAgrd.Clear
   If Not SASDClear(gSASc, pSASDIN) Then GoTo BEFORE_EXIT
   'input Data
   If Not SASDAddVar(gSASc, pSASDIN, "DOC_DATE_FROM", mDOC_DATE_FROM) Then GoTo BEFORE_EXIT
   If Len(mDOC_DATE_TO) > 0 Then
      If Not SASDAddVar(gSASc, pSASDIN, "DOC_DATE_TO", mDOC_DATE_TO) Then GoTo BEFORE_EXIT
   End If
   If Len(mORG_CODE_FROM) > 0 Then
      If Not SASDAddVar(gSASc, pSASDIN, "ORG_CODE_FROM", mORG_CODE_FROM) Then GoTo BEFORE_EXIT
   End If
   If Len(mORG_CODE_TO) > 0 Then
      If Not SASDAddVar(gSASc, pSASDIN, "ORG_CODE_TO", mORG_CODE_TO) Then GoTo BEFORE_EXIT
   End If
   'If Not AddEXtra_Var(gSASc, pSASDIN) Then GoTo BEFORE_EXIT
'   pSASDOUT = gSASc.CallService("E2_RepEMSR212", pSASDIN, CALL_SERVICE_TIMEOUT)
'
'   If pSASDOUT <= 0 Then
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , gSASc.GetLastError, vbExclamation, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If

   If Not CallService(gSASc, "E2_RepEMSR212", pSASDIN, pSASDOUT, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   sData = gSASc.SASDGetValue(pSASDOUT, "RET_CODE")
   pMsg = gSASc.SASDGetValue(pSASDOUT, "RET_MSG")
   If Not SASDShow_Return_Get(gSASc, pSASDOUT) Then GoTo BEFORE_EXIT
   sRow = val(gSASc.SASDGetValue(pSASDOUT, "ROW_COUNT"))
   
   If sRow = 0 Then
      Call MsgBox(GetMsg(No_Data_Found), vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
      
   For i = 1 To sRow
      pData = Split(SASDGetValue_Array(gSASc, pSASDOUT, "RECORD", i - 1), "|")
      Call mAgrd.Add(pData)
   Next i
   E2_RepEMSR212 = True
   Call gSASc.SASDFree(pSASDIN)

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "E2_RepEMSR212")
   Err.Raise gErrhandler.LastErrNo, "E2_RepEMSR212", gErrhandler.LastErrMsg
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
On Error GoTo ErrHandle
   Dim i As Long
   Dim pCurY As Long
   Dim pformat As String
   Dim pData As String
   Dim pCol() As Long
   Dim RecordCount As Long
   Dim oldOrg As String
   Dim oldDate As String
   Dim oldEq As String
   Dim oldRent As String
   Dim oldRentType As String
   PrintReport = False
   Call E2_RepEMSR212
      
   With mVSP
   .Orientation = orLandscape
   .MarginLeft = G_MARGINLEFT
   .MarginRight = G_MARGINRIGHT
   .MarginBottom = G_MARGINBOTTOM
   .MarginTop = G_MARGINTOP
   oldOrg = mAgrd.DATA(1, C_F_ORG_CODE)
   flaglastrec = False
   flgsave_pr_Head = True
   mCurrentIndex = 1
   .StartDoc
   flgsave_pr_Head = False
   For i = 1 To mAgrd.ItemCount
      mCurrentIndex = i
      If oldOrg <> mAgrd.DATA(mCurrentIndex, C_F_ORG_CODE) Then
         oldOrg = mAgrd.DATA(mCurrentIndex, C_F_ORG_CODE)
         
         Call Print_Total
'         pformat = ">90|>10;"
'         .AddTable pformat, "", "รวมเงิน|" & Format$(sumOrg, "#,##0.00"), pcol
         sumOrg = 0
         .NewPage
         oldDate = ""
         oldEq = ""
         oldRent = ""
         oldRentType = ""
      End If
      pCurY = .currentY
      'If oldDate <> mAgrd.data(i, C_BEGIN_DATE) Then
      '   oldDate = mAgrd.data(i, C_BEGIN_DATE)
      '   oldEq = ""
      '   oldRent = ""
      '   oldRentType = ""
         pData = BCDate(UserDate(mAgrd.DATA(i, C_BEGIN_DATE), True)) & "|"
      'Else
      '   pData = "|"
      'End If
      'If oldEq <> mAgrd.data(i, C_EQ_TYPE_CODE) Then
      '   oldEq = mAgrd.data(i, C_EQ_TYPE_CODE)
      '   oldRent = ""
      '   oldRentType = ""
         pData = pData & mAgrd.DATA(i, C_EQ_TYPE_NAME) & "|"
      'Else
      '   pData = pData & "|"
      'End If
      'If oldRent <> mAgrd.data(i, C_PR_EQ_TYPE_CODE) Then
      '   oldRent = mAgrd.data(i, C_PR_EQ_TYPE_CODE)
      '   oldRentType = ""
         pData = pData & mAgrd.DATA(i, C_PR_EQ_TYPE_CODE) & "|"
      'Else
      '   pData = pData & "|"
      'End If
      'If oldRentType <> mAgrd.data(i, C_PR_RENT_TYPE_CODE) Then
      '   oldRentType = mAgrd.data(i, C_PR_RENT_TYPE_CODE)
         pData = pData & mAgrd.DATA(i, C_PR_RENT_TYPE_NAME) & "|"
      'Else
      '   pData = pData & "|"
      'End If
      pData = pData & mAgrd.DATA(i, C_COMPANY_NAME) & "|" & _
      Format$(mAgrd.DATA(i, C_RENT_AMOUNT), "#,##0.00") & ";"
      
      .TableBorder = tbBoxColumns
      pformat = "^10|<18|^15|<15|<32|>10;"
      
      Call .AddTable(pformat, "", pData, pCol())
      flgsave_pr_Head = True
      .DrawLine .MarginLeft, pCurY, .MarginLeft, .currentY
      .DrawLine .PageWidth - .MarginRight, pCurY, .PageWidth - .MarginRight, .currentY
      sumOrg = sumOrg + val(mAgrd.DATA(i, C_RENT_AMOUNT))
   Next i
   flaglastrec = True
   '.TableBorder = tbColumns
   'pformat = ">90|>10;"
   'pCurY = .currentY
   Call Print_Total
   
   '.AddTable pformat, "", "รวมเงิน|" & Format$(sumOrg, "#,##0.00"), pcol
   '.DrawLine .MarginLeft + pcol(0), pCurY, .MarginLeft + pcol(1), pCurY
'   .DrawLine .MarginLeft + pcol(0), .currentY, .MarginLeft + pcol(1), .currentY
'   .DrawLine .PageWidth - .MarginRight, pCurY, .PageWidth - .MarginRight, .currentY
'   .DrawLine .MarginLeft + pcol(0), pCurY, .MarginLeft + pcol(0), .currentY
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

Private Sub Print_Total()
On Error GoTo ErrHandle
Dim sFormat As String
Dim pCol() As Long

   mVSP.TableBorder = tbColumns
   sFormat = "!>90|!>10;"
   mVSP.AddTable sFormat, "", "รวมเงิน|" & Format$(sumOrg, "#,##0.00"), pCol
   Call DrawLineHorizonSpecial(mVSP, pCol(), sFormat, 2, 2)
   
   

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Print_Total")
   Err.Raise gErrhandler.LastErrNo, "Print_Total", gErrhandler.LastErrMsg
End Sub
