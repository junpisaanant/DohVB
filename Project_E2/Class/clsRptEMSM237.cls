VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSM237"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME As String = "clsRptEMSM237"
Private Const C_REPORT_NO As String = "EMSM237"
Private mAgrd As CgrdArray
Private mAgrd2 As CgrdArray

Private Const C_COLUMN = 11
Private Const C_EQ_TYPE_CODE = 0
Private Const C_RENT_GROUP_CODE = 1
Private Const C_RENT_GROUP_NAME = 2
Private Const C_STD_TIME = 3
Private Const C_MIN_HOUR = 4
Private Const C_MAX_HOUR = 5
Private Const C_ECO_LIFE_MOF = 6
Private Const C_ECO_LIFE_DOH = 7
'Private Const C_DRV_POS_CODE = 8
'Private Const C_DRV_POS_NAME = 9
Private Const C_STATUS = 8
Private Const C_REMARK = 9
Private Const C_MONTH_RATE_STEP = 10

Private Const C_COLUMN_DETAIL = 4
Private Const C_EQ_TYPE_CODE_DETAIL = 0
Private Const C_RENT_GROUP_CODE_DETAIL = 1
Private Const C_DRV_POS_CODE_DETAIL = 2
Private Const C_DRV_POS_NAME_DETAIL = 3

Private mCurrentIndex As Long

Private mEQ_TYPE_CODE_FROM As String
Private mEQ_TYPE_CODE_TO As String
Private mGROUP_CODE As String
Private WithEvents mvsp  As SVSP
Attribute mvsp.VB_VarHelpID = -1
Dim flaglastrec As Boolean
Dim flgsave_pr_Head As Boolean

Private mOverleyY As Double

Public Property Let LET_VSP(pValue As SVSP)
   Set mvsp = pValue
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
Dim pcol() As Long
Dim pformat As String
Dim pData As String
Dim pData2 As String
Dim pCurY As Long
Dim i As Long
Dim REPORT_NAME As String
With mvsp

   lngFSize = .FontSize
   blnFBold = .FontBold
   tblBorder = .TableBorder
   lngstartY = .currentY
   
   .FontBold = G_FONTBOLDHEADER
   .FontName = G_FONTNAMEHEADER
   .FontSize = 12
   .FontBold = True
       
   .TableBorder = tbNone
   REPORT_NAME = "รายงานข้อมูลกลุ่มเครื่องจักรกล"
   'Call .AddTable("^5|^90|^5;", "", "|" & REPORT_NAME & "|;", pcol)
   Call .AddTable("^15|^70|>15;", "", "|" & REPORT_NAME & "|;", pcol)
'   .FontSize = 9
'   Call .AddTable("<1|<99;", "", "|รหัสเครื่องจักรกล: " & " [ " & mAgrd.data(mCurrentIndex, C_EQ_TYPE_CODE) & " ] |;", pCol)
     
   .TableBorder = tbColumns
   .DrawLine .MarginLeft, .currentY, .PageWidth - .MarginRight, .currentY
   pCurY = mvsp.currentY
   
   .FontSize = 9
   pData = "รหัสเครื่องจักร|รหัสกลุ่ม|ชื่อกลุ่มเครื่องจักรกล|เวลามาตรฐาน|ชั่วโมงขั้นต่ำ|ชั่วโมงขั้นสูงสุด|อายุการใช้งาน|อายุการใช้งาน|ช่วงการปรับ|พนักงานขับ/ควบคุม|หมายเหตุ|สถานะ"
   pformat = "^3|^3|^8|^3|^3|^3|^3|^3|^3|^4|^4|^2;"
   Call .AddTable(pformat, "", pData, pcol, , , , , , , True)
   pData = "|เครื่องจักรกล|||||กรมทางหลวง|กรมบัญชีกลาง|อัตราค่าเช่า|||"
   pformat = "^3|^3|^8|^3|^3|^3|^3|^3|^3|^4|^4|^2;"
   Call .AddTable(pformat, "", pData, pcol, , , , , , , True)
   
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
   Set mAgrd2 = New CgrdArray
   Call mAgrd2.init(C_COLUMN_DETAIL)
End Sub

Private Sub Class_Terminate()
   Set mAgrd = Nothing
   Set mAgrd2 = Nothing
End Sub

Private Sub mVSP_EndPage()
On Error GoTo ErrHandle

      If mvsp.SaveFile Then
        If Not mvsp.CancelPrintFile Then mvsp.CancelPrintFile = True
      End If
      If flaglastrec = True Then mvsp.CancelPrintFile = False
      Call PrintFooterGlobal(mvsp, C_REPORT_NO)
      If mvsp.SaveFile Then
         If mvsp.CancelPrintFile Then mvsp.CancelPrintFile = False
      End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_EndPage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_EndPage", gErrhandler.LastErrMsg

End Sub

Private Sub mVSP_NewPage()
On Error GoTo ErrHandle
With mvsp
   
   If Not flgsave_pr_Head Then
      If .SaveFile Then
         If Not .CancelPrintFile Then .CancelPrintFile = True
      End If
   End If
   
   mOverleyY = .currentY
   
   'Call modUtil.PrintHeaderGlobal(mVSP,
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

Private Function E2_RepEMSM237() As Boolean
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
   E2_RepEMSM237 = False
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

   If Not CallService(gSASc, "E2_RepEMSM237", pSASDIN, pSASDOUT, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

' ***************************** Data Head ******************************
   'Check data
   sData = gSASc.SASDGetValue(pSASDOUT, "RET_CODE")
   'pMsg = gSASc.SASDGetValue(pSASDOUT, "RET_MSG")
   If Not SASDShow_Return_Get(gSASc, pSASDOUT) Then GoTo BEFORE_EXIT

   sRow = val(gSASc.SASDGetValue(pSASDOUT, "ROW_COUNT"))
   mAgrd.Clear

   For i = 1 To sRow
      pData = Split(SASDGetValue_Array(gSASc, pSASDOUT, "RECORD", i - 1), "|")
      Call mAgrd.Add(pData())
   Next i
   
   
   
' ***************************** Data Detail ******************************
   
   sData2 = gSASc.SASDGetValue(pSASDOUT, "RET_CODE_2")
   'pMsg = gSASc.SASDGetValue(pSASDOUT, "RET_MSG_2")
   If Not SASDShow_Return_Get(gSASc, pSASDOUT) Then GoTo BEFORE_EXIT

   sRow2 = val(gSASc.SASDGetValue(pSASDOUT, "ROW_COUNT_2"))
   mAgrd2.Clear

   For i = 1 To sRow2
      pData2 = Split(SASDGetValue_Array(gSASc, pSASDOUT, "RECORD_2", i - 1), "|")
      Call mAgrd2.Add(pData2())
   Next i
   
   
   
   
   E2_RepEMSM237 = True
   Call gSASc.SASDFree(pSASDIN)

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "E2_RepEMSM237")
   Err.Raise gErrhandler.LastErrNo, "E2_RepEMSM237", gErrhandler.LastErrMsg
End Function

Public Function PrintReport() As Boolean
On Error GoTo ErrHandle
   Dim i As Long
   Dim j As Long
   Dim k As Long
   Dim X As Long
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
   
   Call E2_RepEMSM237
    
   With mvsp
   .Orientation = orLandscape 'orPortrait
   .MarginLeft = G_MARGINLEFT
   .MarginRight = G_MARGINRIGHT
   .MarginBottom = G_MARGINBOTTOM
   .MarginTop = G_MARGINTOP
   .FontSize = 9
   flaglastrec = False
   flgsave_pr_Head = True
   mCurrentIndex = 1
   pOldDoh = mAgrd.data(1, C_EQ_TYPE_CODE)
   .StartDoc
   flgsave_pr_Head = False
   For i = 1 To mAgrd.ItemCount
      mCurrentIndex = i
      If pOldDoh <> mAgrd.data(i, C_EQ_TYPE_CODE) Then
         mvsp.FontBold = True
         .TableBorder = tbBoxRows
         
         If Not flgsave_pr_Head Then
            If .SaveFile Then
               If Not .CancelPrintFile Then .CancelPrintFile = True
            End If
         End If
         Call mvsp.AddTable("<25|<75;", "", "รวมกลุ่มค่าเช่าของรหัสเครื่องจักรกล" & " [ " & pOldDoh & " ] " & "|" & Format$(pDOHCount, "#,##0" & " รายการ"), pcol())
         If Not flgsave_pr_Head Then
            If .SaveFile Then
               If .CancelPrintFile Then .CancelPrintFile = False
            End If
         End If
         
         pOldDoh = mAgrd.data(i, C_EQ_TYPE_CODE)
         pDOHCount = 0
         pOldOrg = ""
'         mvsp.NewPage
      End If
      If mAgrd.data(i, C_STATUS) = "Y" Then
         pStatus = "ใช้งาน"
      ElseIf mAgrd.data(i, C_STATUS) = "N" Then
         pStatus = "ไม่ใช้งาน"
      End If

'      If mAgrd.Data(i, C_RENT_TYPE_CODE) = "A" Then
'         pRENT_TYPE_CODE = gRentType.Annaul_Rate_name
'      ElseIf mAgrd.Data(i, C_RENT_TYPE_CODE) = "D" Then
'         pRENT_TYPE_CODE = gRentType.Daily_Rate_name
'      ElseIf mAgrd.Data(i, C_RENT_TYPE_CODE) = "H" Then
'         pRENT_TYPE_CODE = gRentType.Hourly_Rate_name
'      ElseIf mAgrd.Data(i, C_RENT_TYPE_CODE) = "F" Then
'         pRENT_TYPE_CODE = gRentType.Fund_Support_Vehicle_name
'      End If
      
'      pformat = "^3|^3|<6|<3|^3|^3|<4|<2;"
'      pData = mAgrd.Data(i, C_EQ_TYPE_CODE) & "|" & _
'      mAgrd.Data(i, C_RENT_GROUP_CODE) & "|" & _
'      mAgrd.Data(i, C_RENT_GROUP_NAME) & "|" & _
'      pRENT_TYPE_CODE & "|" & _
'      mAgrd.Data(i, C_STD_TIME) & "|" & _
'      mAgrd.Data(i, C_MIN_HOUR) & "|" & _
'      mAgrd.Data(i, C_REMARK) & "|" & _
'      pSTATUS & "|" & ";"

      Dim sTmp1 As String
      'Dim sTmpCheck As String
      
 
      sTmp1 = ""
      'sTmpCheck = ""
 
      For X = 1 To mAgrd2.ItemCount
         If mAgrd.data(i, C_EQ_TYPE_CODE) = mAgrd2.data(X, C_EQ_TYPE_CODE_DETAIL) _
         And mAgrd.data(i, C_RENT_GROUP_CODE) = mAgrd2.data(X, C_RENT_GROUP_CODE_DETAIL) Then
      
        sTmp1 = sTmp1 & mAgrd2.data(X, C_DRV_POS_CODE_DETAIL) & " " & mAgrd2.data(X, C_DRV_POS_NAME_DETAIL)
      
         End If
      Next X
      

      pformat = "^3|^3|<8|^3|^3|^3|^3|^3|^3|<4|<4|<2;"
      pData = mAgrd.data(i, C_EQ_TYPE_CODE) & "|" & _
      mAgrd.data(i, C_RENT_GROUP_CODE) & "|" & _
      mAgrd.data(i, C_RENT_GROUP_NAME) & "|" & _
      mAgrd.data(i, C_STD_TIME) & "|" & _
      mAgrd.data(i, C_MIN_HOUR) & "|" & _
      mAgrd.data(i, C_MAX_HOUR) & "|" & _
      mAgrd.data(i, C_ECO_LIFE_DOH) & "|" & _
      mAgrd.data(i, C_ECO_LIFE_MOF) & "|" & _
      mAgrd.data(i, C_MONTH_RATE_STEP) & "|" & _
      sTmp1 & "|" & _
      mAgrd.data(i, C_REMARK) & "|" & _
      pStatus & "|" & ";"

      pCurY = .currentY
      .TableBorder = tbBoxColumns
      mvsp.FontBold = False
      Call mvsp.AddTable(pformat, "", pData, pcol())
      pRENT_TYPE_CODE = ""
      pStatus = ""
      'flgsave_pr_Head = True
      pDOHCount = pDOHCount + 1
'      If Not sTmpCheck = mAgrd.data(i + 1, C_EQ_TYPE_CODE) Then
'         pOldDoh = mAgrd.data(i + 1, C_EQ_TYPE_CODE)
'      End If
      'pOldDoh = mAgrd.data(i + 1, C_EQ_TYPE_CODE)
   Next i
   mvsp.FontBold = True
   .TableBorder = tbBoxRows
   
   If Not flgsave_pr_Head Then
      If .SaveFile Then
         If Not .CancelPrintFile Then .CancelPrintFile = True
      End If
   End If
   Call mvsp.AddTable("<25|<75;", "", "รวมกลุ่มค่าเช่าของรหัสเครื่องจักรกล" & " [ " & pOldDoh & " ] " & "|" & Format$(pDOHCount, "#,##0" & " รายการ"), pcol())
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
   Call modUtil.PrintOverlayPageNo(mvsp, , mOverleyY)
   End With
   PrintReport = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintReport")
   Err.Raise gErrhandler.LastErrNo, "PrintReport", gErrhandler.LastErrMsg
End Function


