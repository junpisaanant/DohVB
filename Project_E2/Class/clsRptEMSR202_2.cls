VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSR202_2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME As String = "clsRptEMSR202"
Private Const C_REPORT_NO As String = "EMSR202"
Private WithEvents mVSP  As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mParam As clsParameter

Private Const C_ORG_ID = 0
Private Const C_F_ORG_CODE = 1
Private Const C_F_ORG_NAME = 2
Private Const C_YEAR_MONTH = 3
Private Const C_TOT_AMOUNT_W = 4
Private Const C_TOT_AMOUNT_V = 5
Private Const C_TOT_AMOUNT_M = 6
Private Const C_TOT_AMOUNT_C = 7
Private Const C_TOT_AMOUNT_O = 8
Private Const C_TOT_AMOUNT_S = 9

Private mCurrentOrg As Long

Private mBUDGET_YEAR As Long
Private mORG_ID As Long
Private mMONTH_FROM As Long
Private mYEAR_FROM As Long
Private mMONTH_TO As Long
Private mYEAR_TO As Long

Private REPORT_NAME As String

Dim flaglastrec As Boolean
Dim flgsave_pr_Head As Boolean

Public Property Let LET_REPORT_NAME(pValue As String)
   REPORT_NAME = pValue
End Property

Public Property Let BUDGET_YEAR(pValue As Long)
   mBUDGET_YEAR = pValue
End Property

Public Property Let Org_ID(pValue As Long)
   mORG_ID = pValue
End Property

Public Property Let MONTH_FROM(pValue As Long)
   mMONTH_FROM = pValue
End Property

Public Property Let YEAR_FROM(pValue As Long)
   mYEAR_FROM = pValue
End Property

Public Property Let MONTH_TO(pValue As Long)
   mMONTH_TO = pValue
End Property

Public Property Let YEAR_TO(pValue As Long)
   mYEAR_TO = pValue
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


   'If mYEAR_FROM & Format$(mMONTH_FROM, "00") <> mYEAR_TO & Format$(mMONTH_TO, "00") Then
   '   Call .AddTable("^5|^90|^5;", "", "|" & REPORT_NAME & " (" & LongMonthTH(mMONTH_FROM) & " " & mYEAR_FROM & "-" & LongMonthTH(mMONTH_TO) & " " & mYEAR_TO & ")|;", pcol)
   'Else
   '   Call .AddTable("^5|^90|^5;", "", "|" & REPORT_NAME & " (" & LongMonthTH(mMONTH_FROM) & " " & mYEAR_FROM & ")|;", pcol)
   'End If
   'Call .AddTable("^5|^90|^5;", "", "|" & gCurrBudgetEquipDesc & " " & mParam.GetValuesByName("ORG_NAME[" & mCurrentOrg - 1 & "]") & "|;", pcol)

   pformat = "^12|^7|^6|^7|^6|^6|^6|^6|^6|^6|^6|^6|^6|^6|^8;"
   .FontSize = 9
'   .TableBorder = tbColumns
   pCurY = mVSP.currentY
   '.DrawLine .MarginLeft, .currentY, .PageWidth - .MarginRight, .currentY
   
   Call DrawLineHorizonSpecial(mVSP, pCol, pformat, 1, 15)
   
   pData = "สำนักทางหลวง / แขวง|รหัสค่าเช่า"
   For i = 10 To 12
      pData = pData & "|" & LongMonthTH(i) & " " & val(Right$(mBUDGET_YEAR, 2)) - 1
   Next i
   For i = 1 To 9
      pData = pData & "|" & LongMonthTH(i) & " " & val(Right$(mBUDGET_YEAR, 2))
   Next i
   pData = pData & "|รวมเงินที่ใช้ไป;"
   Call .AddTable(pformat, "", pData, pCol)
   For i = 1 To 15
      Call DrawLineVerticalSpecial(mVSP, pCol, pformat, i, CDbl(pCurY), .currentY)
   Next i
   '.DrawLine .MarginLeft, pCurY, .MarginLeft, .currentY
   .DrawLine .PageWidth - .MarginRight, pCurY, .PageWidth - .MarginRight, .currentY
   '.DrawLine .MarginLeft, .currentY, .PageWidth - .MarginRight, .currentY
   Call DrawLineHorizonSpecial(mVSP, pCol, pformat, 1, 15)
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
   Set mParam = New clsParameter
End Sub

Private Sub Class_Terminate()
   Set mParam = Nothing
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
   
'   If mYEAR_FROM & Format$(mMONTH_FROM, "00") <> mYEAR_TO & Format$(mMONTH_TO, "00") Then
'      Call DrawHeaderFooter(mVSP, C_REPORT_NO, REPORT_NAME & " (" & LongMonthTH(mMONTH_FROM) & " " & mYEAR_FROM & "-" & LongMonthTH(mMONTH_TO) & " " & mYEAR_TO & ")", gCurrBudgetEquipDesc & " " & mParam.GetValuesByName("ORG_NAME[" & mCurrentOrg - 1 & "]"), GetServerUserDate(True))
'   Else
'      Call DrawHeaderFooter(mVSP, C_REPORT_NO, REPORT_NAME & " (" & LongMonthTH(mMONTH_FROM) & " " & mYEAR_FROM & ")", gCurrBudgetEquipDesc & " " & mParam.GetValuesByName("ORG_NAME[" & mCurrentOrg - 1 & "]"), GetServerUserDate(True))
'   End If
   
   
   If mYEAR_FROM & Format$(mMONTH_FROM, "00") <> mYEAR_TO & Format$(mMONTH_TO, "00") Then
      REPORT_NAME = REPORT_NAME & " (" & LongMonthTH(mMONTH_FROM) & " " & mYEAR_FROM & "-" & LongMonthTH(mMONTH_TO) & " " & mYEAR_TO & ")"
      Call PrintHeaderReportGlobal(mVSP, REPORT_NAME, gCurrBudgetEquipDesc & " " & mParam.GetValuesByName("ORG_NAME[" & mCurrentOrg - 1 & "]"), mVSP.CurrentPage, GetServerUserDate(True), 12)
   Else
      REPORT_NAME = REPORT_NAME & " (" & LongMonthTH(mMONTH_FROM) & " " & mYEAR_FROM & ")"
      Call PrintHeaderReportGlobal(mVSP, REPORT_NAME, gCurrBudgetEquipDesc & " " & mParam.GetValuesByName("ORG_NAME[" & mCurrentOrg - 1 & "]"), mVSP.CurrentPage, GetServerUserDate(True), 12)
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

Private Function E2_RepEMSR202() As Boolean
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
   E2_RepEMSR202 = False
   pSASDIN = gSASc.SASDAlloc

   If Not SASDClear(gSASc, pSASDIN) Then GoTo BEFORE_EXIT
   'input Data
   If Not SASDAddVar(gSASc, pSASDIN, "BUDGET_YEAR", mBUDGET_YEAR) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASDIN, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If mORG_ID > 0 Then
      If Not SASDAddVar(gSASc, pSASDIN, "ORG_ID", mORG_ID) Then GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, pSASDIN, "YEAR_MONTH_FR", mYEAR_FROM & Format$(mMONTH_FROM, "00")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASDIN, "YEAR_MONTH_TO", mYEAR_TO & Format$(mMONTH_TO, "00")) Then GoTo BEFORE_EXIT

   'If Not AddEXtra_Var(gSASc, pSASDIN) Then GoTo BEFORE_EXIT
'   pSASDOUT = gSASc.CallService("E2_RepEMSR202", pSASDIN, CALL_SERVICE_TIMEOUT)
'
'   If pSASDOUT <= 0 Then
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , gSASc.GetLastError, vbExclamation, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If

   If Not CallService(gSASc, "E2_RepEMSR202", pSASDIN, pSASDOUT, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   sData = gSASc.SASDGetValue(pSASDOUT, "RET_CODE")
   pMsg = gSASc.SASDGetValue(pSASDOUT, "RET_MSG")
   If Not SASDShow_Return_Get(gSASc, pSASDOUT) Then GoTo BEFORE_EXIT
   sRow = val(gSASc.SASDGetValue(pSASDOUT, "ROW_COUNT"))
   mParam.ClearParameter
   
   For i = 1 To sRow
      pData = Split(SASDGetValue_Array(gSASc, pSASDOUT, "RECORD", i - 1), "|")
      If pOldOrg <> pData(C_ORG_ID) Then
         pOldOrg = pData(C_ORG_ID)
         Call mParam.AddParameter(pData(C_F_ORG_CODE), "F_ORG_CODE[" & pOrgCount & "]")
         Call mParam.AddParameter(pData(C_F_ORG_NAME), "F_ORG_NAME[" & pOrgCount & "]")
         pOrgCount = pOrgCount + 1
      End If
      Call mParam.AddParameter(val(pData(C_TOT_AMOUNT_W)), "TOT_AMOUNT_W[" & pOrgCount - 1 & "," & val(Right$(pData(C_YEAR_MONTH), 2)) & "]")
      Call mParam.AddParameter(val(pData(C_TOT_AMOUNT_V)), "TOT_AMOUNT_V[" & pOrgCount - 1 & "," & val(Right$(pData(C_YEAR_MONTH), 2)) & "]")
      Call mParam.AddParameter(val(pData(C_TOT_AMOUNT_M)), "TOT_AMOUNT_M[" & pOrgCount - 1 & "," & val(Right$(pData(C_YEAR_MONTH), 2)) & "]")
      Call mParam.AddParameter(val(pData(C_TOT_AMOUNT_C)), "TOT_AMOUNT_C[" & pOrgCount - 1 & "," & val(Right$(pData(C_YEAR_MONTH), 2)) & "]")
      Call mParam.AddParameter(val(pData(C_TOT_AMOUNT_O)), "TOT_AMOUNT_O[" & pOrgCount - 1 & "," & val(Right$(pData(C_YEAR_MONTH), 2)) & "]")
      Call mParam.AddParameter(val(pData(C_TOT_AMOUNT_S)), "TOT_AMOUNT_S[" & pOrgCount - 1 & "," & val(Right$(pData(C_YEAR_MONTH), 2)) & "]")
   Next i
   Call mParam.AddParameter(CStr(pOrgCount), "ORG_COUNT")
   E2_RepEMSR202 = True
   Call gSASc.SASDFree(pSASDIN)

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "E2_RepEMSR202")
   Err.Raise gErrhandler.LastErrNo, "E2_RepEMSR202", gErrhandler.LastErrMsg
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
   Dim pCurY As Long
   Dim pformat As String
   Dim pData As String
   Dim pCol() As Long
   Dim RecordCount As Long
   Dim dohCount As Long
   Dim pOrgID As Long
   Dim pSumData As Double
   Dim pSumTotal As Double
   PrintReport = False
   Call E2_RepEMSR202
   With mVSP
   .Orientation = orLandscape
   .MarginLeft = G_MARGINLEFT
   .MarginRight = G_MARGINRIGHT
   .MarginBottom = G_MARGINBOTTOM
   .MarginTop = G_MARGINTOP
   .FontSize = 9
   mCurrentOrg = 1
   flaglastrec = False
   flgsave_pr_Head = True
   .StartDoc
   flgsave_pr_Head = False
   
   RecordCount = val(mParam.GetValuesByName("ORG_COUNT"))
   For i = 1 To RecordCount
      pData = mParam.GetValuesByName("F_ORG_NAME[" & i - 1 & "]") & "|รหัส W"
      pSumData = 0
      For j = 10 To 12
         pData = pData & "|" & N02Dash(mParam.GetValuesByName("TOT_AMOUNT_W[" & i - 1 & "," & j & "]"), "#,##0.00")
         pSumData = pSumData + val(mParam.GetValuesByName("TOT_AMOUNT_W[" & i - 1 & "," & j & "]"))
      Next j
      For j = 1 To 9
         pData = pData & "|" & N02Dash(mParam.GetValuesByName("TOT_AMOUNT_W[" & i - 1 & "," & j & "]"), "#,##0.00")
         pSumData = pSumData + val(mParam.GetValuesByName("TOT_AMOUNT_W[" & i - 1 & "," & j & "]"))
      Next j
      pData = pData & "|" & Format$(pSumData, "#,##0.00") & ";"
      mVSP.TableBorder = tbColumns
      pformat = "<12|^7|>6|>7|>6|>6|>6|>6|>6|>6|>6|>6|>6|>6|>8;"
      mVSP.FontBold = False
      '**********************************************************************************************
      pCurY = .currentY
      If Not mVSP.AddTable(pformat, "", pData, pCol(), IgnoreWhenExceedCheckNewPageHeight:=True) Then
         mVSP.NewPage
         pCurY = .currentY
         Call mVSP.AddTable(pformat, "", pData, pCol())
      End If
      .DrawLine .MarginLeft, pCurY, .MarginLeft, .currentY
      .DrawLine .PageWidth - .MarginRight, pCurY, .PageWidth - .MarginRight, .currentY
      .DrawLine .MarginLeft + pCol(0), .currentY, .PageWidth - .MarginRight, .currentY
      pSumTotal = pSumTotal + pSumData
      '**********************************************************************************************
      
      pData = "|รหัส V"
      pSumData = 0
      For j = 10 To 12
         pData = pData & "|" & N02Dash(mParam.GetValuesByName("TOT_AMOUNT_V[" & i - 1 & "," & j & "]"), "#,##0.00")
         pSumData = pSumData + val(mParam.GetValuesByName("TOT_AMOUNT_V[" & i - 1 & "," & j & "]"))
      Next j
      For j = 1 To 9
         pData = pData & "|" & N02Dash(mParam.GetValuesByName("TOT_AMOUNT_V[" & i - 1 & "," & j & "]"), "#,##0.00")
         pSumData = pSumData + val(mParam.GetValuesByName("TOT_AMOUNT_V[" & i - 1 & "," & j & "]"))
      Next j
      pData = pData & "|" & Format$(pSumData, "#,##0.00") & ";"
      mVSP.TableBorder = tbColumns
      mVSP.FontBold = False
      '**********************************************************************************************
      pCurY = .currentY
      If Not mVSP.AddTable(pformat, "", pData, pCol(), IgnoreWhenExceedCheckNewPageHeight:=True) Then
         mVSP.NewPage
         pCurY = .currentY
         Call mVSP.AddTable(pformat, "", pData, pCol())
      End If
      .DrawLine .MarginLeft, pCurY, .MarginLeft, .currentY
      .DrawLine .PageWidth - .MarginRight, pCurY, .PageWidth - .MarginRight, .currentY
      .DrawLine .MarginLeft + pCol(0), .currentY, .PageWidth - .MarginRight, .currentY
      pSumTotal = pSumTotal + pSumData
      '**********************************************************************************************
      
      pData = "|รหัส M"
      pSumData = 0
      For j = 10 To 12
         pData = pData & "|" & N02Dash(mParam.GetValuesByName("TOT_AMOUNT_M[" & i - 1 & "," & j & "]"), "#,##0.00")
         pSumData = pSumData + val(mParam.GetValuesByName("TOT_AMOUNT_M[" & i - 1 & "," & j & "]"))
      Next j
      For j = 1 To 9
         pData = pData & "|" & N02Dash(mParam.GetValuesByName("TOT_AMOUNT_M[" & i - 1 & "," & j & "]"), "#,##0.00")
         pSumData = pSumData + val(mParam.GetValuesByName("TOT_AMOUNT_M[" & i - 1 & "," & j & "]"))
      Next j
      pData = pData & "|" & Format$(pSumData, "#,##0.00") & ";"
      mVSP.TableBorder = tbColumns
      mVSP.FontBold = False
      '**********************************************************************************************
      pCurY = .currentY
      If Not mVSP.AddTable(pformat, "", pData, pCol(), IgnoreWhenExceedCheckNewPageHeight:=True) Then
         mVSP.NewPage
         pCurY = .currentY
         Call mVSP.AddTable(pformat, "", pData, pCol())
      End If
      .DrawLine .MarginLeft, pCurY, .MarginLeft, .currentY
      .DrawLine .PageWidth - .MarginRight, pCurY, .PageWidth - .MarginRight, .currentY
      .DrawLine .MarginLeft + pCol(0), .currentY, .PageWidth - .MarginRight, .currentY
      pSumTotal = pSumTotal + pSumData
      '**********************************************************************************************
      
      pData = "|รหัส C"
      pSumData = 0
      For j = 10 To 12
         pData = pData & "|" & N02Dash(mParam.GetValuesByName("TOT_AMOUNT_C[" & i - 1 & "," & j & "]"), "#,##0.00")
         pSumData = pSumData + val(mParam.GetValuesByName("TOT_AMOUNT_C[" & i - 1 & "," & j & "]"))
      Next j
      For j = 1 To 9
         pData = pData & "|" & N02Dash(mParam.GetValuesByName("TOT_AMOUNT_C[" & i - 1 & "," & j & "]"), "#,##0.00")
         pSumData = pSumData + val(mParam.GetValuesByName("TOT_AMOUNT_C[" & i - 1 & "," & j & "]"))
      Next j
      pData = pData & "|" & Format$(pSumData, "#,##0.00") & ";"
      mVSP.TableBorder = tbColumns
      mVSP.FontBold = False
      '**********************************************************************************************
      pCurY = .currentY
      If Not mVSP.AddTable(pformat, "", pData, pCol(), IgnoreWhenExceedCheckNewPageHeight:=True) Then
         mVSP.NewPage
         pCurY = .currentY
         Call mVSP.AddTable(pformat, "", pData, pCol())
      End If
      .DrawLine .MarginLeft, pCurY, .MarginLeft, .currentY
      .DrawLine .PageWidth - .MarginRight, pCurY, .PageWidth - .MarginRight, .currentY
      .DrawLine .MarginLeft + pCol(0), .currentY, .PageWidth - .MarginRight, .currentY
      pSumTotal = pSumTotal + pSumData
      '**********************************************************************************************
      
      pData = "|รหัส O"
      pSumData = 0
      For j = 10 To 12
         pData = pData & "|" & N02Dash(mParam.GetValuesByName("TOT_AMOUNT_O[" & i - 1 & "," & j & "]"), "#,##0.00")
         pSumData = pSumData + val(mParam.GetValuesByName("TOT_AMOUNT_O[" & i - 1 & "," & j & "]"))
      Next j
      For j = 1 To 9
         pData = pData & "|" & N02Dash(mParam.GetValuesByName("TOT_AMOUNT_O[" & i - 1 & "," & j & "]"), "#,##0.00")
         pSumData = pSumData + val(mParam.GetValuesByName("TOT_AMOUNT_O[" & i - 1 & "," & j & "]"))
      Next j
      pData = pData & "|" & Format$(pSumData, "#,##0.00") & ";"
      mVSP.TableBorder = tbColumns
      mVSP.FontBold = False
      '**********************************************************************************************
      pCurY = .currentY
      If Not mVSP.AddTable(pformat, "", pData, pCol(), IgnoreWhenExceedCheckNewPageHeight:=True) Then
         mVSP.NewPage
         pCurY = .currentY
         Call mVSP.AddTable(pformat, "", pData, pCol())
      End If
      .DrawLine .MarginLeft, pCurY, .MarginLeft, .currentY
      .DrawLine .PageWidth - .MarginRight, pCurY, .PageWidth - .MarginRight, .currentY
      .DrawLine .MarginLeft + pCol(0), .currentY, .PageWidth - .MarginRight, .currentY
      pSumTotal = pSumTotal + pSumData
      '**********************************************************************************************
      
      pformat = ">12|^7|>6|>7|>6|>6|>6|>6|>6|>6|>6|>6|>6|>6|>8;"
      pData = Left$(mParam.GetValuesByName("F_ORG_CODE[" & i - 1 & "]"), 3) & "-" & Right$(mParam.GetValuesByName("F_ORG_CODE[" & i - 1 & "]"), 2) & "|รหัส S"
      pSumData = 0
      For j = 10 To 12
         pData = pData & "|" & N02Dash(mParam.GetValuesByName("TOT_AMOUNT_S[" & i - 1 & "," & j & "]"), "#,##0.00")
         pSumData = pSumData + val(mParam.GetValuesByName("TOT_AMOUNT_S[" & i - 1 & "," & j & "]"))
      Next j
      For j = 1 To 9
         pData = pData & "|" & N02Dash(mParam.GetValuesByName("TOT_AMOUNT_S[" & i - 1 & "," & j & "]"), "#,##0.00")
         pSumData = pSumData + val(mParam.GetValuesByName("TOT_AMOUNT_S[" & i - 1 & "," & j & "]"))
      Next j
      pData = pData & "|" & Format$(pSumData, "#,##0.00") & ";"
      mVSP.TableBorder = tbColumns
      mVSP.FontBold = False
      '**********************************************************************************************
      pCurY = .currentY
      If Not mVSP.AddTable(pformat, "", pData, pCol(), IgnoreWhenExceedCheckNewPageHeight:=True) Then
         mVSP.NewPage
         pCurY = .currentY
         Call mVSP.AddTable(pformat, "", pData, pCol())
      End If
      '**********************************************************************************************
      
      flgsave_pr_Head = True
      .DrawLine .MarginLeft, pCurY, .MarginLeft, .currentY
      .DrawLine .PageWidth - .MarginRight, pCurY, .PageWidth - .MarginRight, .currentY
      .DrawLine .MarginLeft, .currentY, .PageWidth - .MarginRight, .currentY
      pSumTotal = pSumTotal + pSumData
   Next i
   pformat = ">92|>8;"
   
   pData = "รวมเงินที่ใช้ไปทั้งหมดในขณะนี้|" & Format$(pSumTotal, "#,##0.00") & ";"
   mVSP.TableBorder = tbNone
   pCurY = .currentY
   mVSP.FontBold = True
   mVSP.AddTable pformat, "", pData, pCol()
   flaglastrec = True
   .DrawLine .MarginLeft + pCol(0), pCurY, .MarginLeft + pCol(1), pCurY
   .DrawLine .MarginLeft + pCol(0), .currentY, .MarginLeft + pCol(1), .currentY
   .DrawLine .PageWidth - .MarginRight, pCurY, .PageWidth - .MarginRight, .currentY
   .DrawLine .MarginLeft + pCol(0), pCurY, .MarginLeft + pCol(0), .currentY
      
   .EndDoc
   End With
   PrintReport = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintReport")
   Err.Raise gErrhandler.LastErrNo, "PrintReport", gErrhandler.LastErrMsg
End Function
