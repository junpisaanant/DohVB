VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSM212"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME As String = "clsRptEMSM212"
Private Const C_REPORT_NO As String = "EMSM212"
Private mAgrd As CgrdArray

Private Const C_COLUMN = 6
Private Const C_EQ_TYPE_CODE = 0
Private Const C_PR_EQ_TYPE_CODE = 1
Private Const C_PR_EQ_IND_CODE = 2
Private Const C_PR_EQ_IND_NAME = 3
Private Const C_REMARK = 4
Private Const C_STATUS = 5
Private mCurrentIndex As Long

Private mEQ_TYPE_CODE_FROM As String
Private mEQ_TYPE_CODE_TO As String
Private mGROUP_CODE As String
Private WithEvents mVSP  As SVSP
Attribute mVSP.VB_VarHelpID = -1
Dim flaglastrec As Boolean
Dim flgsave_pr_Head As Boolean

Public Property Let LET_VSP(pValue As SVSP)
   Set mVSP = pValue
End Property

Public Property Let FROM_EQ(pValue As String)
   mEQ_TYPE_CODE_FROM = pValue
End Property

Public Property Let TO_EQ(pValue As String)
   mEQ_TYPE_CODE_TO = pValue
End Property

Public Property Let GROUP_CODE(pValue As String)
   mGROUP_CODE = pValue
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
Dim pCol() As Long
Dim pformat As String
Dim pData As String
Dim pCurY As Long
Dim i As Long
Dim REPORT_NAME As String
With mVSP

   lngFSize = .FontSize
   blnFBold = .FontBold
   tblBorder = .TableBorder
   lngstartY = .currentY
   
   .FontBold = G_FONTBOLDHEADER
   .FontName = G_FONTNAMEHEADER
   .FontSize = 12
   .FontBold = True
       
   .TableBorder = tbNone
   REPORT_NAME = "รายงานข้อมูลกลุ่มสภาพเครื่องจักรกลเอกชน"
   'Call .AddTable("^5|^90|^5;", "", "|" & REPORT_NAME & "|;", pcol)
   Call .AddTable("^15|^70|>15;", "", "|" & REPORT_NAME & "|หน้าที่ : " & mVSP.CurrentPage & ";", pCol)
   .FontSize = 9
   Call .AddTable("<1|<99;", "", "|รหัสเครื่องจักรกล: " & "[" & mAgrd.Data(mCurrentIndex, C_EQ_TYPE_CODE) & "]|;", pCol)
     
   .TableBorder = tbColumns
   .DrawLine .MarginLeft, .currentY, .PageWidth - .MarginRight, .currentY
   pCurY = mVSP.currentY
   
   .FontSize = 9
   pData = "รหัสเครื่องจักรกล|รหัสกลุ่มประเภท|รหัสกลุ่มสภาพ|รายละเอียด|หมายเหตุ|สถานะ"
   pformat = "^3|^3|^3|^6|^6|^3;"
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
   Call mAgrd.Init(C_COLUMN)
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
With mVSP
   
   If Not flgsave_pr_Head Then
      If .SaveFile Then
         If Not .CancelPrintFile Then .CancelPrintFile = True
      End If
   End If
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

Private Function E2_RepEMSM212() As Boolean
On Error GoTo ErrHandle
Dim pSASDIN As Long
Dim pSASDOUT As Long
Dim sData As String
Dim sOutput As String
Dim sRow As Long
Dim i As Long
Dim pData() As String
Dim pMsg As String
Dim pOldOrg As Long
Dim pOrgCount As Long
   E2_RepEMSM212 = False
   pSASDIN = gSASc.SASDAlloc
      
   If Not SASDClear(gSASc, pSASDIN) Then GoTo BEFORE_EXIT
   'input Data
   If Len(Trim$(mEQ_TYPE_CODE_FROM)) > 0 Then
      If Not SASDAddVar(gSASc, pSASDIN, "EQ_TYPE_CODE_FR", mEQ_TYPE_CODE_FROM) Then GoTo BEFORE_EXIT
   End If
   If Len(Trim$(mEQ_TYPE_CODE_TO)) > 0 Then
      If Not SASDAddVar(gSASc, pSASDIN, "EQ_TYPE_CODE_TO", mEQ_TYPE_CODE_TO) Then GoTo BEFORE_EXIT
   End If
   If Len(Trim$(mGROUP_CODE)) > 0 Then
      If Not SASDAddVar(gSASc, pSASDIN, "GROUP_CODE", mGROUP_CODE) Then GoTo BEFORE_EXIT
   End If
   'If Not AddEXtra_Var(gSASc, pSASDIN) Then GoTo BEFORE_EXIT

   If Not CallService(gSASc, "E2_RepEMSM212", pSASDIN, pSASDOUT, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   sData = gSASc.SASDGetValue(pSASDOUT, "RET_CODE")
   pMsg = gSASc.SASDGetValue(pSASDOUT, "RET_MSG")
   If Not SASDShow_Return_Get(gSASc, pSASDOUT) Then GoTo BEFORE_EXIT

   sRow = val(gSASc.SASDGetValue(pSASDOUT, "ROW_COUNT"))
   mAgrd.Clear

   For i = 1 To sRow
      pData = Split(SASDGetValue_Array(gSASc, pSASDOUT, "RECORD", i - 1), "|")
      Call mAgrd.Add(pData())
   Next i
   E2_RepEMSM212 = True
   Call gSASc.SASDFree(pSASDIN)

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "E2_RepEMSM212")
   Err.Raise gErrhandler.LastErrNo, "E2_RepEMSM212", gErrhandler.LastErrMsg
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
   Dim pDOHCount As Long
   Dim pSumCount As Long
   Dim pOldDoh As String
   Dim pOldOrg As String
   Dim pStatus As String
   PrintReport = False
   
   Call E2_RepEMSM212
    
   With mVSP
   .Orientation = orPortrait  'orLandscape
   .MarginLeft = G_MARGINLEFT
   .MarginRight = G_MARGINRIGHT
   .MarginBottom = G_MARGINBOTTOM
   .MarginTop = G_MARGINTOP
   .FontSize = 9
   flaglastrec = False
   flgsave_pr_Head = True
   mCurrentIndex = 1
   pOldDoh = mAgrd.Data(1, C_EQ_TYPE_CODE)
   .StartDoc
   flgsave_pr_Head = False
   For i = 1 To mAgrd.ItemCount
      mCurrentIndex = i
      If pOldDoh <> mAgrd.Data(i, C_EQ_TYPE_CODE) Then
         mVSP.FontBold = True
         .TableBorder = tbNone
         
         If Not flgsave_pr_Head Then
            If .SaveFile Then
               If Not .CancelPrintFile Then .CancelPrintFile = True
            End If
         End If
         Call mVSP.AddTable("<30|<70;", "", "รวมกลุ่มสภาพเครื่องจักรของรหัสเครื่องจักรกล" & " [ " & pOldDoh & " ] " & "|" & Format$(pDOHCount, "#,##0" & " รายการ"), pCol())
         If Not flgsave_pr_Head Then
            If .SaveFile Then
               If .CancelPrintFile Then .CancelPrintFile = False
            End If
         End If
         
         pOldDoh = mAgrd.Data(i, C_EQ_TYPE_CODE)
         pDOHCount = 0
         pOldOrg = ""
         mVSP.NewPage
      End If
      If mAgrd.Data(i, C_STATUS) = "Y" Then
         pStatus = "ใช้งาน"
      ElseIf mAgrd.Data(i, C_STATUS) = "N" Then
         pStatus = "ไม่ใช้งาน"
      End If
      pformat = "^3|^3|^3|<6|<6|<3;"
      pData = mAgrd.Data(i, C_EQ_TYPE_CODE) & "|" & _
      mAgrd.Data(i, C_PR_EQ_TYPE_CODE) & "|" & _
      mAgrd.Data(i, C_PR_EQ_IND_CODE) & "|" & _
      mAgrd.Data(i, C_PR_EQ_IND_NAME) & "|" & _
      mAgrd.Data(i, C_REMARK) & "|" & _
      pStatus & "|" & ";"
      pCurY = .currentY
      .TableBorder = tbBoxColumns
      mVSP.FontBold = False
      Call mVSP.AddTable(pformat, "", pData, pCol())
      pStatus = ""
      'flgsave_pr_Head = True
      pDOHCount = pDOHCount + 1
   Next i
   mVSP.FontBold = True
   .TableBorder = tbNone
   
   If Not flgsave_pr_Head Then
      If .SaveFile Then
         If Not .CancelPrintFile Then .CancelPrintFile = True
      End If
   End If
   Call mVSP.AddTable("<30|<70;", "", "รวมกลุ่มสภาพเครื่องจักรของรหัสเครื่องจักรกล" & " [ " & pOldDoh & " ] " & "|" & Format$(pDOHCount, "#,##0" & " รายการ"), pCol())
   If Not flgsave_pr_Head Then
      If .SaveFile Then
         If .CancelPrintFile Then .CancelPrintFile = False
      End If
   End If
   
   pOldDoh = ""
   pDOHCount = 0
   pOldOrg = ""
   flaglastrec = True
   .EndDoc
   End With
   PrintReport = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintReport")
   Err.Raise gErrhandler.LastErrNo, "PrintReport", gErrhandler.LastErrMsg
End Function




