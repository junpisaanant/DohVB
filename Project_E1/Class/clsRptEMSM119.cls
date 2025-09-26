VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSM119"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME As String = "clsRptEMSM119"
Private Const REPORT_NAME As String = "รายงานข้อมูลรุ่นเครื่องจักรกล"
Private Const C_REPORT_NO As String = "EMSM119"

Private mAgrd As CgrdArray

Private Const C_COLUMN = 5
Private Const C_EQ_MAKE_CODE = 0
Private Const C_EQ_MODEL_CODE = 1
Private Const C_EQ_MODEL_NAME = 2
Private Const C_REMARK = 3
Private Const C_STATUS = 4
Private mCurrentIndex As Long

Private Const C_HEAD_FILE_FORMAT As String = "^15|^70|>15;"
Private Const C_HEAD_FILE_FORMAT_2 As String = "<30|^40|>30;"
Private Const TABLE_GROUP_FORMAT As String = "<1|<99;"
Private Const TABLE_HEADER_FORMAT As String = "^3|^6|^6|^4|^3;"
Private Const TABLE_DATA_FORMAT  As String = "^3|<6|<6|<4|<3;"
Private Const TABLE_SUMMARY_FORMAT As String = "<25|<75;"

Private mEQ_MAKE_CODE_FROM As String
Private mEQ_MAKE_CODE_TO As String
Private mEQ_MODEL_CODE As String

Private WithEvents mVSP  As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private flaglastrec As Boolean
Private flgsave_pr_Head As Boolean
Private mReportDateTime As String
Private mOverleyY As Double

Public Property Let LET_VSP(pValue As SVSP)
   Set mVSP = pValue
End Property

Public Property Let FROM_EQ(pValue As String)
   mEQ_MAKE_CODE_FROM = pValue
End Property

Public Property Let TO_EQ(pValue As String)
   mEQ_MAKE_CODE_TO = pValue
End Property

Public Property Let EQ_MODEL(pValue As String)
   mEQ_MODEL_CODE = pValue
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
      .FontSize = 12
      .FontBold = True
      
      .TableBorder = tbNone
      Call .AddTable(C_HEAD_FILE_FORMAT, "", "|" & REPORT_NAME & "|" & ";", pcol)
   
      .FontName = G_FONTNAMEPAGEDATE
      .FontSize = G_FONTSIZEPAGEDATE
      .FontBold = G_FONTBOLDPAGEDATE
      Call .AddTable(C_HEAD_FILE_FORMAT_2, "", "|" & "|" & mReportDateTime & ";", pcol)
   
      .FontBold = G_FONTBOLDHEADER
      .FontName = G_FONTNAMEHEADER
      .FontSize = 9
      .FontBold = True
      Call .AddTable(TABLE_GROUP_FORMAT, "", "|รหัสยี่ห้อเครื่องจักรกล: " & " [ " & mAgrd.DATA(mCurrentIndex, C_EQ_MAKE_CODE) & " ] |;", pcol)
      
      .TableBorder = tbColumns
      .DrawLine .MarginLeft, .currentY, .PageWidth - .MarginRight, .currentY
      pCurY = mVSP.currentY
      
      .FontBold = G_FONTBOLDHEADER
      .FontName = G_FONTNAMEHEADER
      .FontSize = 9
      .FontBold = True
      pData = "รหัสยี่ห้อเครื่องจักกล|รหัสรุ่นเครื่องจักรกล|ชื่อรุ่นเครื่องจักรกล|หมายเหตุ|สถานะ"
      pformat = TABLE_HEADER_FORMAT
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

   With mVSP
      
      If Trim$(mReportDateTime) = "" Then
         mReportDateTime = GetReportDateTime
      End If
         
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

Private Function E1_RepEMSM119() As Boolean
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
   E1_RepEMSM119 = False
   pSASDIN = gSaSc.SASDAlloc
      
   If Not SASDClear(gSaSc, pSASDIN) Then GoTo BEFORE_EXIT
   'input Data
   If Len(Trim$(mEQ_MAKE_CODE_FROM)) > 0 Then
      If Not SASDAddVar(gSaSc, pSASDIN, "EQ_MAKE_CODE_FR", mEQ_MAKE_CODE_FROM) Then GoTo BEFORE_EXIT
   End If
   If Len(Trim$(mEQ_MAKE_CODE_TO)) > 0 Then
      If Not SASDAddVar(gSaSc, pSASDIN, "EQ_MAKE_CODE_TO", mEQ_MAKE_CODE_TO) Then GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(mEQ_MODEL_CODE)) > 0 Then
      If Not SASDAddVar(gSaSc, pSASDIN, "EQ_MODEL_CODE", mEQ_MODEL_CODE) Then GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSaSc, "E1_RepEMSM119", pSASDIN, pSASDOUT, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   sData = gSaSc.SASDGetValue(pSASDOUT, "RET_CODE")
   pMsg = gSaSc.SASDGetValue(pSASDOUT, "RET_MSG")
   If Not SASDShow_Return_Get(gSaSc, pSASDOUT) Then GoTo BEFORE_EXIT

   sRow = val(gSaSc.SASDGetValue(pSASDOUT, "ROW_COUNT"))
   mAgrd.Clear

   For i = 1 To sRow
      pData = Split(SASDGetValue_Array(gSaSc, pSASDOUT, "RECORD", i - 1), "|")
      Call mAgrd.Add(pData())
   Next i
   E1_RepEMSM119 = True
   Call gSaSc.SASDFree(pSASDIN)

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "E1_RepEMSM119")
   Err.Raise gErrhandler.LastErrNo, "E1_RepEMSM119", gErrhandler.LastErrMsg
End Function

Public Function PrintReport() As Boolean
On Error GoTo ErrHandle
   Dim i As Long
   Dim j As Long
   Dim k As Long
   Dim pCurY As Long
   Dim pformat As String
   Dim pData As String
   Dim pcol() As Long
   Dim pDOHCount As Long
   Dim pSumCount As Long
   Dim pOldDoh As String
   Dim pOldOrg As String
   Dim pSP_ID As String
   Dim pSTATUS As String
   PrintReport = False
   
   Call E1_RepEMSM119
    
   With mVSP
      .Orientation = orPortrait 'orLandscape
      .MarginLeft = G_MARGINLEFT
      .MarginRight = G_MARGINRIGHT
      .MarginBottom = G_MARGINBOTTOM
      .MarginTop = G_MARGINTOP
      .FontSize = 9
      flaglastrec = False
      flgsave_pr_Head = True
      mCurrentIndex = 1
      pOldDoh = mAgrd.DATA(1, C_EQ_MAKE_CODE)
      .StartDoc
      flgsave_pr_Head = False
      
      For i = 1 To mAgrd.ItemCount
         mCurrentIndex = i
         If pOldDoh <> mAgrd.DATA(i, C_EQ_MAKE_CODE) Then
            mVSP.FontBold = True
            .TableBorder = tbNone
            
            
            If Not flgsave_pr_Head Then
               If .SaveFile Then
                  If Not .CancelPrintFile Then .CancelPrintFile = True
               End If
            End If
            Call mVSP.AddTable(TABLE_SUMMARY_FORMAT, "", "รวมรุ่นของรหัสยี่ห้อเครื่องจักรกล" & " [ " & pOldDoh & " ] " & "|" & Format$(pDOHCount, "#,##0" & " รายการ"), pcol())
            If Not flgsave_pr_Head Then
               If .SaveFile Then
                  If .CancelPrintFile Then .CancelPrintFile = False
               End If
            End If
            
            
            pOldDoh = mAgrd.DATA(i, C_EQ_MAKE_CODE)
            pDOHCount = 0
            pOldOrg = ""
            mVSP.NewPage
         End If
   
        
         If mAgrd.DATA(i, C_STATUS) = "Y" Then
            pSTATUS = "ใช้งาน"
         ElseIf mAgrd.DATA(i, C_STATUS) = "N" Then
            pSTATUS = "ไม่ใช้งาน"
         End If
         pformat = TABLE_DATA_FORMAT
         pData = mAgrd.DATA(i, C_EQ_MAKE_CODE) & "|" & _
         mAgrd.DATA(i, C_EQ_MODEL_CODE) & "|" & _
         mAgrd.DATA(i, C_EQ_MODEL_NAME) & "|" & _
         mAgrd.DATA(i, C_REMARK) & "|" & _
         pSTATUS & "|" & ";"
   
         pCurY = .currentY
         .TableBorder = tbBoxColumns
         mVSP.FontBold = False
         Call mVSP.AddTable(pformat, "", pData, pcol())
         pSP_ID = ""
         pSTATUS = ""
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
      Call mVSP.AddTable(TABLE_SUMMARY_FORMAT, "", "รวมรุ่นของรหัสยี่ห้อเครื่องจักรกล" & " [ " & pOldDoh & " ] " & "|" & Format$(pDOHCount, "#,##0" & " รายการ"), pcol())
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
      
   Call PrintOverlayPageNo(mVSP, mOverleyY)
   
   PrintReport = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintReport")
   Err.Raise gErrhandler.LastErrNo, "PrintReport", gErrhandler.LastErrMsg
End Function










