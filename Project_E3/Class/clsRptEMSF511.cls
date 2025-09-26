VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSF511"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME As String = "clsRptEMSF511"
Private Const C_REPORT_NO As String = "EMSF511"
Private mAGrd As CGrdArray

Private Const C_COLUMN = 6

Private Const C_EQ_TYPE_CODE = 0
Private Const C_EQ_TYPE_NAME = 1

Private Const C_RENT_GROUP_CODE = 2
Private Const C_RENT_GROUP_NAME = 3

Private Const C_AMOUNT = 4
Private Const C_REMARK = 5

Private mBudgetYear As String

Private WithEvents mVSP  As SVSP
Attribute mVSP.VB_VarHelpID = -1
Dim flagLastRec As Boolean
Dim flgsave_pr_Head As Boolean

Public Property Let LET_VSP(pValue As SVSP)
   Set mVSP = pValue
End Property

Public Property Let P_BUDGET_YEAR(sBudgetYear As String)
   mBudgetYear = sBudgetYear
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
   REPORT_NAME = "กรอบวงเงินซ่อมปรับปรุงสภาพ"
   Call .AddTable("^10|^80|^10" & VSP_NEW_LINE, "", "|" & REPORT_NAME & "|หน้าที่" & space$(2) & mVSP.CurrentPage & VSP_NEW_LINE, pcol)

   .TableBorder = tbColumns
   .DrawLine .MarginLeft, .currentY, .PageWidth - .MarginRight, .currentY
   pCurY = mVSP.currentY
   
   .FontSize = 9
   pData = "รหัสเครื่องจักรกล|ชื่อเครื่องจักรกล|รหัสกลุ่มเครื่องจักรกล|ชื่อกลุ่มเครื่องจักรกล|วงเงินซ่อมปรับปรุงสภาพ|หมายเหตุ"
   'pformat = "^2|^5|^3|^4;"
   pformat = "^10| ^21| ^12| ^23| ^10| ^24" & VSP_NEW_LINE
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

Private Function E5_RepEMSF511() As Boolean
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
   E5_RepEMSF511 = False
   pSASDIN = gSASc.SASDAlloc
      
   If Not SASDClear(gSASc, pSASDIN) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSASc, pSASDIN, "SERVICE_OPTION", "2") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASDIN, "BUDGET_YEAR", mBudgetYear) Then GoTo BEFORE_EXIT
   If Not CallService(gSASc, "E5_LstBudgetFrame", pSASDIN, pSASDOUT, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   sData = gSASc.SASDGetValue(pSASDOUT, "RET_CODE")
   pMsg = gSASc.SASDGetValue(pSASDOUT, "RET_MSG")
   If Not SASDShow_Return_Get(gSASc, pSASDOUT) Then GoTo BEFORE_EXIT
  
   sRow = val(gSASc.SASDGetValue(pSASDOUT, "ROW_COUNT"))
   mAGrd.Clear
   
   ReDim pData(C_COLUMN - 1) As String
   For i = 1 To sRow
    
      pData(C_EQ_TYPE_CODE) = SASDGetValue_Array(gSASc, pSASDOUT, "EQ_TYPE_CODE", i - 1)
      pData(C_EQ_TYPE_NAME) = SASDGetValue_Array(gSASc, pSASDOUT, "EQ_TYPE_NAME", i - 1)
      
      pData(C_RENT_GROUP_CODE) = SASDGetValue_Array(gSASc, pSASDOUT, "RENT_GROUP_CODE", i - 1)
      pData(C_RENT_GROUP_NAME) = SASDGetValue_Array(gSASc, pSASDOUT, "RENT_GROUP_NAME", i - 1)
      
      pData(C_AMOUNT) = Format_Number(SASDGetValue_Array(gSASc, pSASDOUT, "AMOUNT", i - 1), 2, True)
      pData(C_REMARK) = SASDGetValue_Array(gSASc, pSASDOUT, "REMARK", i - 1)
      If Not mAGrd.Add(pData) Then
         GoTo BEFORE_EXIT
      End If
      
   Next i
   
   E5_RepEMSF511 = True
   Call gSASc.SASDFree(pSASDIN)

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "E5_RepEMSF511")
   err.Raise gErrhandler.LastErrNo, "E5_RepEMSF511", gErrhandler.LastErrMsg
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
   
   Call E5_RepEMSF511
    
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

      'pformat = "^2|<5|>3|<4;"
      pformat = "^10| <21| ^12| <23| >10| <24" & VSP_NEW_LINE
      
      pData = mAGrd.data(i, C_EQ_TYPE_CODE) & "|" & _
              mAGrd.data(i, C_EQ_TYPE_NAME) & "|" & _
              mAGrd.data(i, C_RENT_GROUP_CODE) & "|" & _
              mAGrd.data(i, C_RENT_GROUP_NAME) & "|" & _
              mAGrd.data(i, C_AMOUNT) & "|" & _
              mAGrd.data(i, C_REMARK) & "|" & VSP_NEW_LINE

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
   Call mVSP.AddTable("<25|<75" & VSP_NEW_LINE, "", "รวมจำนวนรายการทั้งหมด" & "|" & Format$(pDOHCount, "#,##0" & " รายการ"), pcol())
   pOldDoh = ""
   pDOHCount = 0
   pOldOrg = ""
   flagLastRec = True
   .EndDoc
   End With
   PrintReport = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintReport")
   err.Raise gErrhandler.LastErrNo, "PrintReport", gErrhandler.LastErrMsg
End Function






