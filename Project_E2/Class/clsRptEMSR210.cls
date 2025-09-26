VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSR210"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME As String = "clsRptEMSR210"
Private Const C_REPORT_NO As String = "EMSR210"
Private WithEvents mVSP  As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mAgrd As CgrdArray

Private Const C_COLUMN = 10
Private Const C_EQ_TYPE_CODE = 0
Private Const C_EQ_TYPE_NAME = 1
Private Const C_ORG_CODE = 2
Private Const C_ORG_NAME = 3
Private Const C_DOH_NO = 4
Private Const C_TOTAL_UTILIZ_1 = 5
Private Const C_TOTAL_UTILIZ_2 = 6
Private Const C_TOTAL_UTILIZ_3 = 7
Private Const C_TOTAL_UTILIZ_4 = 8
Private Const C_TOTAL_UTILIZ_5 = 9

Private mCurrentIndex As Long

Private mYEAR_FROM As Long
Private mYEAR_TO As Long
Private mEQ_TYPE_CODE_FROM As String
Private mEQ_TYPE_CODE_TO As String

Private REPORT_NAME As String

Dim flaglastrec As Boolean
Dim flgsave_pr_Head As Boolean

Public Property Let LET_REPORT_NAME(pValue As String)
   REPORT_NAME = pValue
End Property

Public Property Let YEAR_FROM(pValue As Long)
   mYEAR_FROM = pValue
End Property

Public Property Let YEAR_TO(pValue As Long)
   mYEAR_TO = pValue
End Property

Public Property Let EQ_TYPE_CODE_FROM(pValue As String)
   mEQ_TYPE_CODE_FROM = pValue
End Property

Public Property Let EQ_TYPE_CODE_TO(pValue As String)
   mEQ_TYPE_CODE_TO = pValue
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
   .FontSize = 10 'G_FONTSIZEHEADER
   .FontBold = True
       
   .TableBorder = tbNone
 
'   Call .AddTable("^5|^90|^5;", "", "|" & REPORT_NAME & "|;", pcol)
'   If mYEAR_FROM <> mYEAR_TO Then
'      Call .AddTable("^5|^90|^5;", "", "|" & gCurrBudgetEquipDesc & " ปีงบประมาณ " & mYEAR_FROM & " ถึง " & mYEAR_TO & "|;", pcol)
'   Else
'      Call .AddTable("^5|^90|^5;", "", "|" & gCurrBudgetEquipDesc & " ประจำปีงบประมาณ " & mYEAR_FROM & "|;", pcol)
'   End If
   
   .FontSize = 10 'G_FONTSIZEHEADER
   Call .AddTable("<1|<99;", "", "|กลุ่มเครื่องจักรกล: " & Format_Org(mAgrd.Data(mCurrentIndex, C_EQ_TYPE_CODE)) & "[" & mAgrd.Data(mCurrentIndex, C_EQ_TYPE_NAME) & "]|;", pCol)
     
   
   .TableBorder = tbColumns
   .DrawLine .MarginLeft, .currentY, .PageWidth - .MarginRight, .currentY
   pCurY = mVSP.currentY
   
   .FontSize = 10 'G_FONTSIZEHEADER
   pData = "หมายเลขเครื่องจักรกล|" & mYEAR_FROM & "|" & mYEAR_FROM + 1 & "|" & mYEAR_FROM + 2 & "|" & mYEAR_FROM + 3 & "|" & mYEAR_FROM + 4 & "|เฉลี่ย"
   pformat = "^40|^10|^10|^10|^10|^10|^10;"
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
   If Not flgsave_pr_Head Then
      If mVSP.SaveFile Then
         If Not mVSP.CancelPrintFile Then mVSP.CancelPrintFile = True
      End If
   End If
'   If mYEAR_FROM <> mYEAR_TO Then
'      Call DrawHeaderFooter(mVSP, C_REPORT_NO, REPORT_NAME, gCurrBudgetEquipDesc & " ปีงบประมาณ " & mYEAR_FROM & " ถึง " & mYEAR_TO, GetServerUserDate(True))
'   Else
'      Call DrawHeaderFooter(mVSP, C_REPORT_NO, REPORT_NAME, gCurrBudgetEquipDesc & " ประจำปีงบประมาณ " & mYEAR_FROM, GetServerUserDate(True))
'   End If
   If mYEAR_FROM <> mYEAR_TO Then
      Call PrintHeaderReportGlobal(mVSP, REPORT_NAME, gCurrBudgetEquipDesc & " ปีงบประมาณ " & mYEAR_FROM & " ถึง " & mYEAR_TO, mVSP.CurrentPage, GetServerUserDate(True), 12)
   Else
      Call PrintHeaderReportGlobal(mVSP, REPORT_NAME, gCurrBudgetEquipDesc & " ประจำปีงบประมาณ " & mYEAR_FROM, mVSP.CurrentPage, GetServerUserDate(True), 12)
   End If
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

Private Function E2_RepEMSR210() As Boolean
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
   E2_RepEMSR210 = False
   pSASDIN = gSASc.SASDAlloc

   If Not SASDClear(gSASc, pSASDIN) Then GoTo BEFORE_EXIT
   'input Data
   If Not SASDAddVar(gSASc, pSASDIN, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASDIN, "BUDGET_YEAR_FR", mYEAR_FROM) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASDIN, "BUDGET_YEAR_TO", mYEAR_TO) Then GoTo BEFORE_EXIT
   If Len(Trim$(mEQ_TYPE_CODE_FROM)) > 0 Then
      If Not SASDAddVar(gSASc, pSASDIN, "DOH_NO_FR", mEQ_TYPE_CODE_FROM) Then GoTo BEFORE_EXIT
   End If
   If Len(Trim$(mEQ_TYPE_CODE_TO)) > 0 Then
      If Not SASDAddVar(gSASc, pSASDIN, "DOH_NO_TO", mEQ_TYPE_CODE_TO) Then GoTo BEFORE_EXIT
   End If
   'If Not AddEXtra_Var(gSASc, pSASDIN) Then GoTo BEFORE_EXIT
'   pSASDOUT = gSASc.CallService("E2_RepEMSR210", pSASDIN, CALL_SERVICE_TIMEOUT)
'
'   If pSASDOUT <= 0 Then
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , gSASc.GetLastError, vbExclamation, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If

   If Not CallService(gSASc, "E2_RepEMSR210", pSASDIN, pSASDOUT, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   sData = gSASc.SASDGetValue(pSASDOUT, "RET_CODE")
   pMsg = gSASc.SASDGetValue(pSASDOUT, "RET_MSG")
   If Not SASDShow_Return_Get(gSASc, pSASDOUT) Then GoTo BEFORE_EXIT
   sRow = val(gSASc.SASDGetValue(pSASDOUT, "ROW_COUNT"))
   
   If sRow = 0 Then
      Call MsgBox(GetMsg(No_Data_Found), vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   
   mAgrd.Clear
   
   For i = 1 To sRow
      pData = Split(SASDGetValue_Array(gSASc, pSASDOUT, "RECORD", i - 1), "|")
      Call mAgrd.Add(pData())
   Next i
   E2_RepEMSR210 = True
   Call gSASc.SASDFree(pSASDIN)

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "E2_RepEMSR210")
   Err.Raise gErrhandler.LastErrNo, "E2_RepEMSR210", gErrhandler.LastErrMsg
End Function

Private Function N02Dash(pString As Variant, Optional pformat As String, Optional ReplaceStr As String = "-") As String
On Error GoTo ErrHandle
   If val(Replace(pString, ",", "")) = 0 Then
      N02Dash = ReplaceStr
   Else
      If Len(pformat) > 0 Then
         N02Dash = Format$(pString, pformat)
      Else
         N02Dash = pString
      End If
   End If
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "N02Dash")
   Err.Raise gErrhandler.LastErrNo, "N02Dash", gErrhandler.LastErrMsg
End Function


Public Function PrintReport() As Boolean
On Error GoTo ErrHandle
   Dim i As Long
   Dim j As Long
   Dim k As Long
   Dim pModYear As Long
   Dim pCurY As Long
   Dim pformat As String
   Dim pData As String
   Dim pCol() As Long
   Dim pOldOrg As String
   Dim pOldGroup As String
   
   Dim pDOHCount As Long
   Dim pOrgCount As Long
   Dim pSumCount As Long
   Dim pGroupCount As Long
   Dim pMeanData As Double
   Dim pFirstOrg As String
   Dim pSumMeanData As Double
   Dim pSumMeanData2 As Double
   PrintReport = False
   Call E2_RepEMSR210
   With mVSP
   .Orientation = orPortrait
   .MarginLeft = G_MARGINLEFT
   .MarginRight = G_MARGINRIGHT
   .MarginBottom = G_MARGINBOTTOM
   .MarginTop = G_MARGINTOP
   flaglastrec = False
   flgsave_pr_Head = True
   .FontSize = 10 'G_FONTSIZEDETAIL
   mCurrentIndex = 1
   .StartDoc
   flgsave_pr_Head = False
   pFirstOrg = mAgrd.Data(1, C_EQ_TYPE_CODE)
   For i = 1 To mAgrd.ItemCount
      mCurrentIndex = i
'      If i <> 1 Then
'         If pOldGroup <> mAgrd.data(i, C_EQ_TYPE_CODE) Then
'            mVSP.FontBold = True
'            .TableBorder = tbNone
'            .FontBold = True
'            pformat = ">40|<10|<10|>5|>5|>15|>5|>10;"
'            Call mVSP.AddTable(pformat, "", "|รวม " & Format_Org(pOldOrg) & ":|" & Format$(pOrgCount, "#,##0") & " รายการ||||เฉลี่ย:|" & Format$((pSumMeanData / pOrgCount), "#,##0.00"), pcol())
'            pformat = "<40|<10|<10|>25|>5|>10;"
'            Call mVSP.AddTable(pformat, "", "รวม " & pOldGroup & ":||" & Format$(pDOHCount, "#,##0" & " รายการ") & "|[หน่วยงาน " & Format_Org(pFirstOrg) & " ถึง " & Format_Org(mAgrd.data(mCurrentIndex - 1, C_ORG_CODE)) & "]|เฉลี่ย:|" & Format$((pSumMeanData / pDOHCount), "#,##0.00"), pcol())
'            pDOHCount = 0
'            pOrgCount = 0
'            mVSP.NewPage
'            pOldOrg = ""
'            pOldGroup = mAgrd.data(i, C_EQ_TYPE_CODE)
'            pFirstOrg = mAgrd.data(i, C_ORG_CODE)
'         End If
'      Else
'         pFirstOrg = mAgrd.data(i, C_ORG_CODE)
'         pOldGroup = mAgrd.data(i, C_EQ_TYPE_CODE)
'      End If
'        If pOldOrg <> mAgrd.data(i, C_ORG_CODE) Then
'            pDOHCount = 0
'            pOldOrg = mAgrd.data(i, C_ORG_CODE)
'            .TableBorder = tbNone
'            .FontBold = False
'            Call mVSP.AddTable("<1|<99;", "", "|หน่วยงาน:" & Format_Org(mAgrd.data(i, C_ORG_CODE)) & "[" & mAgrd.data(i, C_ORG_NAME) & "]", pcol())
'        End If
      
      
      If i <> 1 Then
         If pOldGroup <> mAgrd.Data(i, C_EQ_TYPE_CODE) Then
            mVSP.FontBold = True
            .TableBorder = tbNone
            .FontBold = True
'            pSumMeanData2 = pSumMeanData2 + Format$((pSumMeanData / pOrgCount), "#,##0.00")
            pSumMeanData2 = pSumMeanData2 + pSumMeanData
            pformat = ">40|<10|<10|>5|>5|>15|>5|>10;"
            Call mVSP.AddTable(pformat, "", "|รวม " & Format_Org(pOldOrg) & ":|" & Format$(pOrgCount, "#,##0") & " รายการ||||เฉลี่ย:|" & Format$((pSumMeanData / pOrgCount), "#,##0.00"), pCol())
            pGroupCount = pGroupCount + 1
            pformat = "<40|<10|<10|>25|>5|>10;"
            Call mVSP.AddTable(pformat, "", "รวมกลุ่มเครื่องจักรกล " & pOldGroup & ":||" & Format$(pDOHCount, "#,##0" & " รายการ") & "|[หน่วยงาน " & Format_Org(pFirstOrg) & " ถึง " & Format_Org(mAgrd.Data(mCurrentIndex - 1, C_ORG_CODE)) & "]|เฉลี่ย:|" & Format$((pSumMeanData2 / pDOHCount), "#,##0.00"), pCol())
            pDOHCount = 0
            pOrgCount = 0
            pGroupCount = 0
            pSumMeanData = 0
            pSumMeanData2 = 0
            mVSP.NewPage
            pOldOrg = ""
            pOldGroup = mAgrd.Data(i, C_EQ_TYPE_CODE)
            pFirstOrg = mAgrd.Data(i, C_ORG_CODE)
            pOldOrg = mAgrd.Data(i, C_ORG_CODE)
            
            .TableBorder = tbNone
            .FontBold = False
            Call mVSP.AddTable("<1|<99;", "", "|หน่วยงาน:" & Format_Org(mAgrd.Data(i, C_ORG_CODE)) & "[" & mAgrd.Data(i, C_ORG_NAME) & "]", pCol())
            
         Else
            If pOldOrg <> mAgrd.Data(i, C_ORG_CODE) Then
               mVSP.FontBold = True
               .TableBorder = tbNone
               .FontBold = True
'               pSumMeanData2 = pSumMeanData2 + Format$((pSumMeanData / pOrgCount), "#,##0.00")
               pSumMeanData2 = pSumMeanData2 + pSumMeanData
               pformat = ">40|<10|<10|>5|>5|>15|>5|>10;"
               Call mVSP.AddTable(pformat, "", "|รวม " & Format_Org(pOldOrg) & ":|" & Format$(pOrgCount, "#,##0") & " รายการ||||เฉลี่ย:|" & Format$((pSumMeanData / pOrgCount), "#,##0.00"), pCol())
               pSumMeanData = 0
               'pDOHCount = 0
               pOrgCount = 0
               pOldOrg = mAgrd.Data(i, C_ORG_CODE)
               .TableBorder = tbNone
               .FontBold = False
               Call mVSP.AddTable("<1|<99;", "", "|หน่วยงาน:" & Format_Org(mAgrd.Data(i, C_ORG_CODE)) & "[" & mAgrd.Data(i, C_ORG_NAME) & "]", pCol())
            End If
         End If
      Else
      
         pFirstOrg = mAgrd.Data(i, C_ORG_CODE)
         pOldGroup = mAgrd.Data(i, C_EQ_TYPE_CODE)
         pOldOrg = mAgrd.Data(i, C_ORG_CODE)
         pDOHCount = 0
         'pOldOrg = mAgrd.data(i, C_ORG_CODE)
         .TableBorder = tbNone
         .FontBold = False
         Call mVSP.AddTable("<1|<99;", "", "|หน่วยงาน:" & Format_Org(mAgrd.Data(i, C_ORG_CODE)) & "[" & mAgrd.Data(i, C_ORG_NAME) & "]", pCol())
         
      End If
      
      pModYear = 0
      For k = C_TOTAL_UTILIZ_1 To C_TOTAL_UTILIZ_5
         If val(mAgrd.Data(i, k)) > 0 Then
            pModYear = pModYear + 1
         End If
      Next k
      pformat = "<40|>10|>10|>10|>10|>10|>10;"
      If pModYear <> 0 Then
         pMeanData = (val(mAgrd.Data(i, C_TOTAL_UTILIZ_1)) + val(mAgrd.Data(i, C_TOTAL_UTILIZ_2)) + val(mAgrd.Data(i, C_TOTAL_UTILIZ_3)) + val(mAgrd.Data(i, C_TOTAL_UTILIZ_4)) + val(mAgrd.Data(i, C_TOTAL_UTILIZ_5))) / pModYear
      End If
      pData = Format_Machine(mAgrd.Data(i, C_DOH_NO)) & "|" & _
      N02Dash(mAgrd.Data(i, C_TOTAL_UTILIZ_1), "#,##0.00") & "|" & _
      N02Dash(mAgrd.Data(i, C_TOTAL_UTILIZ_2), "#,##0.00") & "|" & _
      N02Dash(mAgrd.Data(i, C_TOTAL_UTILIZ_3), "#,##0.00") & "|" & _
      N02Dash(mAgrd.Data(i, C_TOTAL_UTILIZ_4), "#,##0.00") & "|" & _
      N02Dash(mAgrd.Data(i, C_TOTAL_UTILIZ_5), "#,##0.00") & "|" & _
      N02Dash(pMeanData, "#,##0.00") & "|" & _
      ";"
      pCurY = .currentY
      .TableBorder = tbBoxColumns
       .FontBold = False
      Call mVSP.AddTable(pformat, "", pData, pCol())
      flgsave_pr_Head = True
      pSumMeanData = pSumMeanData + pMeanData
      pDOHCount = pDOHCount + 1
      pOrgCount = pOrgCount + 1
      pSumCount = pSumCount + 1
      pMeanData = 0
      
   Next i
   .FontBold = True
   flaglastrec = True
   .TableBorder = tbNone
'   pSumMeanData2 = pSumMeanData2 + Format$((pSumMeanData / IIf(pOrgCount = 0, 1, pOrgCount)), "#,##0.00")
   pSumMeanData2 = pSumMeanData2 + pSumMeanData
   pformat = ">40|<10|<10|>5|>5|>15|>5|>10;"
   Call mVSP.AddTable(pformat, "", "|รวม " & Format_Org(pOldOrg) & ":|" & Format$(pOrgCount, "#,##0") & " รายการ||||เฉลี่ย:|" & Format$((pSumMeanData / IIf(pOrgCount = 0, 1, pOrgCount)), "#,##0.00"), pCol())
   pformat = "<40|<10|<10|>25|>5|>10;"
   'Call mVSP.AddTable(pformat, "", "รวมกลุ่มเครื่องจักรกล " & pOldGroup & ":||" & Format$(pDOHCount, "#,##0" & " รายการ") & "|[หน่วยงาน " & Format_Org(pFirstOrg) & " ถึง " & Format_Org(mAgrd.data(mCurrentIndex, C_ORG_CODE)) & "]|เฉลี่ย:|" & Format$((pSumMeanData2 / IIf(pGroupCount = 0, 1, pGroupCount)), "#,##0.00"), pcol())   ' kam  19/8/2547
   Call mVSP.AddTable(pformat, "", "รวมกลุ่มเครื่องจักรกล " & pOldGroup & ":||" & Format$(pDOHCount, "#,##0" & " รายการ") & "|[หน่วยงาน " & Format_Org(pFirstOrg) & " ถึง " & Format_Org(mAgrd.Data(mCurrentIndex, C_ORG_CODE)) & "]|เฉลี่ย:|" & Format$((pSumMeanData2 / IIf(pDOHCount = 0, 1, pDOHCount)), "#,##0.00"), pCol())   ' kam  19/8/2547
'   Call mVSP.AddTable(pformat, "", "รวม " & pOldGroup & ":||" & Format$(pDOHCount, "#,##0" & " รายการ") & "|[หน่วยงาน " & Format_Org(pFirstOrg) & " ถึง " & Format_Org(mAgrd.data(mCurrentIndex, C_ORG_CODE)) & "]|เฉลี่ย:|" & Format$((pSumMeanData / IIf(pDOHCount = 0, 1, pDOHCount)), "#,##0.00"), pcol())
   Call mVSP.AddTable("<40|<10|<10|>40;", "", "รวมเครื่องจักรกลทั้งหมด:" & "||" & Format$(pSumCount, "#,##0" & " รายการ|"), pCol())
   .EndDoc
   End With
   PrintReport = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintReport")
   Err.Raise gErrhandler.LastErrNo, "PrintReport", gErrhandler.LastErrMsg
End Function

