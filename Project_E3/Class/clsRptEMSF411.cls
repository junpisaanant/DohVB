VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSF411"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME As String = "clsRptEMSF411"
Private Const C_REPORT_NO As String = "EMSF411"
Private mAGrd As CGrdArray

Private Const C_COLUMN = 4
Private Const C_EQ_SYSTEM_CODE = 0
Private Const C_EQ_SYSTEM_NAME = 1
Private Const C_REMARK = 2
Private Const C_STATUS = 3

Private WithEvents mVSP  As SVSP
Attribute mVSP.VB_VarHelpID = -1
Dim flagLastRec As Boolean
Dim flgsave_pr_Head As Boolean

Public Property Let LET_VSP(pValue As SVSP)
   Set mVSP = pValue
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
   REPORT_NAME = "รหัสระบบ"
   Call .AddTable("^10|^80|^10" & VSP_NEW_LINE, "", "|" & REPORT_NAME & "|" & VSP_NEW_LINE, pcol)

   .TableBorder = tbColumns
   .DrawLine .MarginLeft, .currentY, .PageWidth - .MarginRight, .currentY
   pCurY = mVSP.currentY
   
   .FontSize = 9
   pData = "รหัสระบบ|ชื่อรหัสระบบ|หมายเหตุ|ใช้/ยกเลิก"
   pformat = "^3|^6|^3|^3" & VSP_NEW_LINE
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
   err.Raise gErrhandler.LastErrNo, "PrintHeaderTable", gErrhandler.LastErrMsg
End Sub

Private Sub Class_Initialize()
   Set mAGrd = New CGrdArray
   Call mAGrd.init(C_COLUMN)
End Sub

Private Sub Class_Terminate()
   Set mAGrd = Nothing
End Sub

Private Sub mVSP_EndPage()
On Error GoTo ErrHandle

      If mVSP.SaveFile Then
        If Not mVSP.CancelPrintFile Then mVSP.CancelPrintFile = True
      End If
      If flagLastRec = True Then mVSP.CancelPrintFile = False
      Call PrintFooterGlobal(mVSP, C_REPORT_NO)
      If mVSP.SaveFile Then
         If mVSP.CancelPrintFile Then mVSP.CancelPrintFile = False
      End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_EndPage")
   err.Raise gErrhandler.LastErrNo, "mVSP_EndPage", gErrhandler.LastErrMsg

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
         If Not .CancelPrintFile Then .CancelPrintFile = True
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

Private Function E4_RepEMSF411() As Boolean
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
   E4_RepEMSF411 = False
   pSASDIN = gSASc.SASDAlloc
      
   If Not SASDClear(gSASc, pSASDIN) Then GoTo BEFORE_EXIT
   'input Data
   If Not SASDAddVar(gSASc, pSASDIN, "EQ_SYSTEM_LEVEL", "0") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASDIN, "ORDER_BY", "1") Then GoTo BEFORE_EXIT

   If Not CallService(gSASc, "E4_LstEquipSystem", pSASDIN, pSASDOUT, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   sData = gSASc.SASDGetValue(pSASDOUT, "RET_CODE")
   pMsg = gSASc.SASDGetValue(pSASDOUT, "RET_MSG")
   If Not SASDShow_Return_Get(gSASc, pSASDOUT) Then GoTo BEFORE_EXIT

   
'   sRow = val(gSASc.SASDGetValue(pSASDOUT, "RECORD_COUNT"))
'   mAgrd.Clear
'
'   For i = 1 To sRow
'      pData = Split(SASDGetValue_Array(gSASc, pSASDOUT, "RECORD", i - 1), "|")
'      Call mAgrd.Add(pData())
'   Next i
   
   sRow = val(gSASc.SASDGetValue(pSASDOUT, "RECORD_COUNT"))
   mAGrd.Clear
   
   ReDim pData(C_COLUMN - 1) As String
   For i = 1 To sRow
    
      pData(C_EQ_SYSTEM_CODE) = SASDGetValue_Array(gSASc, pSASDOUT, "EQ_SYSTEM_CODE", i - 1)
      pData(C_EQ_SYSTEM_NAME) = SASDGetValue_Array(gSASc, pSASDOUT, "EQ_SYSTEM_NAME", i - 1)
      pData(C_REMARK) = SASDGetValue_Array(gSASc, pSASDOUT, "REMARK", i - 1)
      pData(C_STATUS) = SASDGetValue_Array(gSASc, pSASDOUT, "STATUS", i - 1)
      
      If Not mAGrd.Add(pData) Then
         GoTo BEFORE_EXIT
      End If
      
   Next i
   
   E4_RepEMSF411 = True
   Call gSASc.SASDFree(pSASDIN)

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "E4_RepEMSF411")
   err.Raise gErrhandler.LastErrNo, "E4_RepEMSF411", gErrhandler.LastErrMsg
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
   Dim pStatus As String
   Dim pRENT_TYPE_CODE As String
   PrintReport = False
   
   Call E4_RepEMSF411
    
   With mVSP
   .Orientation = orPortrait 'orLandscape
   .MarginLeft = G_MARGINLEFT
   .MarginRight = G_MARGINRIGHT
   .MarginBottom = G_MARGINBOTTOM
   .MarginTop = G_MARGINTOP
   .FontSize = 9
   flagLastRec = False
   flgsave_pr_Head = True
   .newlineSymbol = VSP_NEW_LINE
   .TableSep = VSP_TABLE_SEP
   .StartDoc
   flgsave_pr_Head = False
   For i = 1 To mAGrd.ItemCount

      If mAGrd.data(i, C_STATUS) = "Y" Then
         pStatus = "ใช้งาน"
      ElseIf mAGrd.data(i, C_STATUS) = "N" Then
         pStatus = "ไม่ใช้งาน"
      End If

      pformat = "^3|<6|<3|^3" & VSP_NEW_LINE
      pData = mAGrd.data(i, C_EQ_SYSTEM_CODE) & "|" & _
      mAGrd.data(i, C_EQ_SYSTEM_NAME) & "|" & _
      mAGrd.data(i, C_REMARK) & "|" & _
      pStatus & "|" & VSP_NEW_LINE

      pCurY = .currentY
      .TableBorder = .TableBorder
      mVSP.FontBold = False
      Call mVSP.AddTable(pformat, "", pData, pcol())
      pRENT_TYPE_CODE = ""
      pStatus = ""
      flgsave_pr_Head = True
      pDOHCount = pDOHCount + 1
   Next i
   mVSP.FontBold = True
   .TableBorder = tbNone
   Call mVSP.AddTable("<25|<75" & VSP_NEW_LINE, "", "รวมจำนวนรหัสระบบทั้งหมด" & "|" & Format$(pDOHCount, "#,##0" & " รายการ"), pcol())
   pOldDoh = ""
   pDOHCount = 0
   pOldOrg = ""
   flagLastRec = True
   .EndDoc
   
   Call PrintOverlayPageNo(mVSP)
   End With
   PrintReport = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintReport")
   err.Raise gErrhandler.LastErrNo, "PrintReport", gErrhandler.LastErrMsg
End Function




