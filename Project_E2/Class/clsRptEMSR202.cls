VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSR202"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME As String = "clsRptEMSR202"
Private Const C_REPORT_NO As String = "EMSR202"
Private WithEvents mvsp  As SVSP
Attribute mvsp.VB_VarHelpID = -1
Private mParam As clsParameter
Private Const FORMAT_HEADER = "^12|^5|^6|^7|^6|^6|^7|^6|^6|^7|^6|^6|^6|^6|^8;"
Private Const FORMAT_DETAIL = "^12|^5|>6|>7|>6|>6|>7|>6|>6|>7|>6|>6|>6|>6|>8;"
Private Const FORMAT_DETAIL_ADJ = "0|0|0.95|0.95|0.95|0.95|0.95|0.95|0.95|0.95|0.95|0.95|0.95|0.95|0.95"
Private Const FORMAT_DETAIL_SUM = ">12|^5|>6|>7|>6|>6|>7|>6|>6|>7|>6|>6|>6|>6|>8;"
Private Const FORMAT_DETAIL_SUM_ADJ = "0|0|0.95|0.95|0.95|0.95|0.95|0.95|0.95|0.95|0.95|0.95|0.95|0.95|0.95"
Private Const FORMAT_DETAIL_SUM_ALL = ">17|>6|>7|>6|>6|>7|>6|>6|>7|>6|>6|>6|>6|>8;"
Private Const FORMAT_DETAIL_SUM_ALL_ADJ = "0|0.95|0.95|0.95|0.95|0.95|0.95|0.95|0.95|0.95|0.95|0.95|0.95|0.95"

Private Const C_COL_COUNT = 14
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
Private Const C_TOT_AMOUNT_N = 10
Private Const C_RENTER_CODE = 11
Private Const C_RENTER_NAME = 12
Private Const C_RENTER_TYPE = 13

Private mCurrentOrg As Long

Private mBUDGET_YEAR As Long
Private mORG_ID As Long
Private mMONTH_FROM As Long
Private mYEAR_FROM As Long
Private mMONTH_TO As Long
Private mYEAR_TO As Long
Private mORG_CODE_FROM As String
Private mORG_CODE_TO As String
Private mREP_TYPE As String
Private mRENTER_TYPE As String
Private mRENTER_NAME As String
Private mDATA_TYPE As String
Private mDATA_TYPE_NAME As String
Private REPORT_NAME As String
Private mSERVICE_OPTION As String
Private mIncludeRenter As Boolean
Private mOldRenter As String
Private mReportCondition As String
Dim flaglastrec As Boolean
Dim flgsave_pr_Head As Boolean
Dim chkHeader As Boolean

Public Property Let ORG_CODE_FROM(value As String)
   mORG_CODE_FROM = value
End Property

Public Property Let ORG_CODE_TO(value As String)
   mORG_CODE_TO = value
End Property

Public Property Let REP_TYPE(value As String)
   mREP_TYPE = value
End Property

Public Property Let RENTER_TYPE(value As String)
   mRENTER_TYPE = value
End Property

Public Property Let RENTER_NAME(value As String)
   mRENTER_NAME = value
End Property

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

Public Property Let DATA_TYPE(pValue As String)
   mDATA_TYPE = pValue
End Property

Public Property Let DATA_TYPE_NAME(pValue As String)
   mDATA_TYPE_NAME = pValue
End Property

Private Sub cmdClose_Click()
   End
End Sub

Public Property Let LET_VSP(pValue As SVSP)
   Set mvsp = pValue
End Property

Public Property Let SERVICE_OPTION(val As String)
   mSERVICE_OPTION = val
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
Dim pcol() As Long
Dim pformat As String
Dim pData As String
Dim pCurY As Long
Dim i As Long
With mvsp

   lngFSize = .FontSize
   blnFBold = .FontBold
   tblBorder = .TableBorder
   lngstartY = .currentY

   .FontSize = 9
   pCurY = mvsp.currentY

   Call DrawLineHorizonSpecial(mvsp, pcol, FORMAT_HEADER, 1, 15)
   
   pData = "สำนักทางหลวง / แขวง|รหัสค่าเช่า"
   For i = 10 To 12
      pData = pData & "|" & LongMonthTH(i) & " " & val(Right$(mBUDGET_YEAR, 2)) - 1
   Next i
   For i = 1 To 9
      pData = pData & "|" & LongMonthTH(i) & " " & val(Right$(mBUDGET_YEAR, 2))
   Next i
   pData = pData & "|รวมเงินที่ใช้ไป;"
   Call .AddTable(FORMAT_HEADER, "", pData, pcol)
   For i = 1 To 15
      Call DrawLineVerticalSpecial(mvsp, pcol, FORMAT_HEADER, i, CDbl(pCurY), .currentY)
   Next i
   .DrawLine .PageWidth - .MarginRight, pCurY, .PageWidth - .MarginRight, .currentY
   Call DrawLineHorizonSpecial(mvsp, pcol, FORMAT_HEADER, 1, 15)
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

      If mvsp.SaveFile Then
        If mvsp.CancelPrintFile Then mvsp.CancelPrintFile = False
        If Not flaglastrec Then mvsp.CancelPrintFile = True
      End If
            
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
   Dim pcol() As Long
   
   If mYEAR_FROM & Format$(mMONTH_FROM, "00") <> mYEAR_TO & Format$(mMONTH_TO, "00") Then
      If Not chkHeader Then
         chkHeader = True
         REPORT_NAME = REPORT_NAME & " (" & LongMonthTH(mMONTH_FROM) & " " & mYEAR_FROM & "-" & LongMonthTH(mMONTH_TO) & " " & mYEAR_TO & ")"
      End If
      Call PrintHeaderReportGlobal(mvsp, REPORT_NAME, gCurrBudgetEquipDesc & " " & mParam.GetValuesByName("ORG_NAME[" & mCurrentOrg - 1 & "]"), mvsp.CurrentPage, GetServerUserDate(True), 12)
   Else
      If Not chkHeader Then
         chkHeader = True
         REPORT_NAME = REPORT_NAME & " (" & LongMonthTH(mMONTH_FROM) & " " & mYEAR_FROM & ")"
      End If
      Call PrintHeaderReportGlobal(mvsp, REPORT_NAME, gCurrBudgetEquipDesc & " " & mParam.GetValuesByName("ORG_NAME[" & mCurrentOrg - 1 & "]"), mvsp.CurrentPage, GetServerUserDate(True), 12)
   End If
   
   
   mvsp.TableBorder = tbNone
   Call mvsp.AddTable_MAdj("100|;", mReportCondition & "|;", pcol, "")
   mvsp.TableBorder = tbAll
   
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
Dim pRenterCount As Long
Dim pOldOrg As String
Dim pOldRenter As String
Dim pCurRenter As String
Dim pCurRenterName As String
Dim pCurRentType As String
Dim pOrgCount As Long
Dim cls As clsPipeData

   E2_RepEMSR202 = False
   pSASDIN = gSASc.SASDAlloc
   
   mReportCondition = "เงื่อนไข : "
   
   mReportCondition = mReportCondition & "ปีงบประมาณ " & mBUDGET_YEAR
   
'   If LongMonthTH(mMONTH_FROM) <> "" And LongMonthTH(mMONTH_TO) <> "" Then
'      mReportCondition = mReportCondition & " ,เดือน จาก " & LongMonthTH(mMONTH_FROM) & " ปี " & mYEAR_FROM
'      mReportCondition = mReportCondition & " ถึง " & LongMonthTH(mMONTH_TO) & " ปี " & mYEAR_TO
'   ElseIf LongMonthTH(mMONTH_FROM) <> "" Then
'      mReportCondition = mReportCondition & " ,เดือน " & LongMonthTH(mMONTH_FROM) & " ปี " & mYEAR_FROM
'   End If
   
   If mORG_CODE_FROM <> "" And mORG_CODE_TO <> "" Then
      mReportCondition = mReportCondition & " ,ศูนย์เครื่องจักรกล จาก " & Format_Org(mORG_CODE_FROM) & " "
      mReportCondition = mReportCondition & frmEMSS225.txtOrgName(10).Text & " ถึง "
      mReportCondition = mReportCondition & Format_Org(mORG_CODE_TO) & " "
      mReportCondition = mReportCondition & frmEMSS225.txtOrgName(11).Text
   ElseIf mORG_CODE_FROM <> "" Then
      mReportCondition = mReportCondition & " ,ศูนย์เครื่องจักรกล " & Format_Org(mORG_CODE_FROM) & " "
      mReportCondition = mReportCondition & frmEMSS225.txtOrgName(10).Text
   End If
   
   If frmEMSS225.optOrg.value Then
      mReportCondition = mReportCondition & " ,แสดงรายงานตาม ศูนย์เครื่องจักรกล "
   Else
      mReportCondition = mReportCondition & " ,แสดงรายงานตาม ผู้เช่า "
      If frmEMSS225.cboRenterType(1).Text <> "" Then
         mReportCondition = mReportCondition & " ,ประเภทผู้เช่า " & frmEMSS225.cboRenterType(1).Text
      End If
      
      If Trim$(frmEMSS225.txtName.Text) <> "" Then
         mReportCondition = mReportCondition & " ,ชื่อผู้เช่า " & frmEMSS225.txtName.Text
      End If
      mIncludeRenter = True
   End If
   mReportCondition = mReportCondition & ", " & mDATA_TYPE_NAME
   
   If Not SASDClear(gSASc, pSASDIN) Then GoTo BEFORE_EXIT
   'input Data
   If Not SASDAddVar(gSASc, pSASDIN, "BUDGET_YEAR", mBUDGET_YEAR) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASDIN, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSASc, pSASDIN, "SERVICE_OPTION", mSERVICE_OPTION) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSASc, pSASDIN, "ORG_ID", mORG_ID) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSASc, pSASDIN, "YEAR_MONTH_FR", mYEAR_FROM & Format$(mMONTH_FROM, "00")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASDIN, "YEAR_MONTH_TO", mYEAR_TO & Format$(mMONTH_TO, "00")) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSASc, pSASDIN, "ORG_CODE_FR", mORG_CODE_FROM) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASDIN, "ORG_CODE_TO", mORG_CODE_TO) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSASc, pSASDIN, "RENTER_NAME", mRENTER_NAME) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASDIN, "RENTER_TYPE", mRENTER_TYPE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASDIN, "DATA_TYPE", mDATA_TYPE) Then GoTo BEFORE_EXIT

   If Not CallService(gSASc, "E2_RepEMSR202", pSASDIN, pSASDOUT, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_Get(gSASc, pSASDOUT) Then GoTo BEFORE_EXIT
   ReDim pData(C_COL_COUNT) As String
   Set cls = New clsPipeData
   
   sRow = val(gSASc.SASDGetValue(pSASDOUT, "ROW_COUNT"))
   mParam.ClearParameter
   
   If Not cls.init(gSASc, ColumnPipe, sRow, C_COL_COUNT, pSASDOUT) Then GoTo BEFORE_EXIT
   Call cls.SetValue(C_F_ORG_CODE, "F_ORG_CODE")
   Call cls.SetValue(C_F_ORG_NAME, "F_ORG_NAME")
   Call cls.SetValue(C_YEAR_MONTH, "YEAR_MONTH")
   Call cls.SetValue(C_TOT_AMOUNT_W, "TOT_AMOUNT_W")
   Call cls.SetValue(C_TOT_AMOUNT_M, "TOT_AMOUNT_M")
   Call cls.SetValue(C_TOT_AMOUNT_C, "TOT_AMOUNT_C")
   Call cls.SetValue(C_TOT_AMOUNT_V, "TOT_AMOUNT_V")
   Call cls.SetValue(C_TOT_AMOUNT_O, "TOT_AMOUNT_O")
   Call cls.SetValue(C_TOT_AMOUNT_S, "TOT_AMOUNT_S")
   Call cls.SetValue(C_TOT_AMOUNT_N, "TOT_AMOUNT_N")
   
   Call cls.SetValue(C_RENTER_TYPE, "RENT_TYPE")
   Call cls.SetValue(C_RENTER_CODE, "RENTER_CODE")
   Call cls.SetValue(C_RENTER_NAME, "RENTER_NAME")

   For i = 1 To sRow
      pData(C_F_ORG_CODE) = cls.GetValue(C_F_ORG_CODE)
      pData(C_F_ORG_NAME) = cls.GetValue(C_F_ORG_NAME)
      pData(C_YEAR_MONTH) = cls.GetValue(C_YEAR_MONTH)
      pCurRenter = cls.GetValue(C_RENTER_CODE)
      pCurRenterName = cls.GetValue(C_RENTER_NAME)
      pCurRentType = cls.GetValue(C_RENTER_TYPE)
      
      If pOldOrg <> pData(C_F_ORG_CODE) Or pOldRenter <> pCurRenter Then
         pOldOrg = pData(C_F_ORG_CODE)
         Call mParam.AddParameter(pData(C_F_ORG_CODE), "F_ORG_CODE[" & pOrgCount & "]")
         Call mParam.AddParameter(pData(C_F_ORG_NAME), "F_ORG_NAME[" & pOrgCount & "]")
         If pOldRenter <> pCurRenter Then
            pOldRenter = pCurRenter
            Call mParam.AddParameter(pCurRenter, "RENTER_CODE[" & pOrgCount & "]")
            Call mParam.AddParameter(pCurRenterName, "RENTER_NAME[" & pOrgCount & "]")
            Call mParam.AddParameter(pCurRentType, "RENT_TYPE[" & pOrgCount & "]")
         End If
         pOrgCount = pOrgCount + 1
      End If
      
      pData(C_TOT_AMOUNT_W) = cls.GetValue(C_TOT_AMOUNT_W)
      pData(C_TOT_AMOUNT_M) = cls.GetValue(C_TOT_AMOUNT_M)
      pData(C_TOT_AMOUNT_C) = cls.GetValue(C_TOT_AMOUNT_C)
      pData(C_TOT_AMOUNT_V) = cls.GetValue(C_TOT_AMOUNT_V)
      pData(C_TOT_AMOUNT_O) = cls.GetValue(C_TOT_AMOUNT_O)
      pData(C_TOT_AMOUNT_S) = cls.GetValue(C_TOT_AMOUNT_S)
      
      pData(C_TOT_AMOUNT_N) = val(UnFormat_Number(pData(C_TOT_AMOUNT_W))) + _
                              val(UnFormat_Number(pData(C_TOT_AMOUNT_M))) + _
                              val(UnFormat_Number(pData(C_TOT_AMOUNT_C))) + _
                              val(UnFormat_Number(pData(C_TOT_AMOUNT_V))) + _
                              val(UnFormat_Number(pData(C_TOT_AMOUNT_O))) + _
                              val(UnFormat_Number(pData(C_TOT_AMOUNT_S)))
                              
'      Call mParam.AddParameter(cls.GetValue(C_TOT_AMOUNT_W), "TOT_AMOUNT_W[" & pOrgCount - 1 & "," & val(Right$(pData(C_YEAR_MONTH), 2)) & "]")
'      Call mParam.AddParameter(cls.GetValue(C_TOT_AMOUNT_M), "TOT_AMOUNT_M[" & pOrgCount - 1 & "," & val(Right$(pData(C_YEAR_MONTH), 2)) & "]")
'      Call mParam.AddParameter(cls.GetValue(C_TOT_AMOUNT_C), "TOT_AMOUNT_C[" & pOrgCount - 1 & "," & val(Right$(pData(C_YEAR_MONTH), 2)) & "]")
'      Call mParam.AddParameter(cls.GetValue(C_TOT_AMOUNT_V), "TOT_AMOUNT_V[" & pOrgCount - 1 & "," & val(Right$(pData(C_YEAR_MONTH), 2)) & "]")
'      Call mParam.AddParameter(cls.GetValue(C_TOT_AMOUNT_O), "TOT_AMOUNT_O[" & pOrgCount - 1 & "," & val(Right$(pData(C_YEAR_MONTH), 2)) & "]")
'      Call mParam.AddParameter(cls.GetValue(C_TOT_AMOUNT_S), "TOT_AMOUNT_S[" & pOrgCount - 1 & "," & val(Right$(pData(C_YEAR_MONTH), 2)) & "]")
'      Call mParam.AddParameter(cls.GetValue(C_TOT_AMOUNT_N), "TOT_AMOUNT_N[" & pOrgCount - 1 & "," & val(Right$(pData(C_YEAR_MONTH), 2)) & "]")

      Call mParam.AddParameter(pData(C_TOT_AMOUNT_W), "TOT_AMOUNT_W[" & pOrgCount - 1 & "," & val(Right$(pData(C_YEAR_MONTH), 2)) & "]")
      Call mParam.AddParameter(pData(C_TOT_AMOUNT_M), "TOT_AMOUNT_M[" & pOrgCount - 1 & "," & val(Right$(pData(C_YEAR_MONTH), 2)) & "]")
      Call mParam.AddParameter(pData(C_TOT_AMOUNT_C), "TOT_AMOUNT_C[" & pOrgCount - 1 & "," & val(Right$(pData(C_YEAR_MONTH), 2)) & "]")
      Call mParam.AddParameter(pData(C_TOT_AMOUNT_V), "TOT_AMOUNT_V[" & pOrgCount - 1 & "," & val(Right$(pData(C_YEAR_MONTH), 2)) & "]")
      Call mParam.AddParameter(pData(C_TOT_AMOUNT_O), "TOT_AMOUNT_O[" & pOrgCount - 1 & "," & val(Right$(pData(C_YEAR_MONTH), 2)) & "]")
      Call mParam.AddParameter(pData(C_TOT_AMOUNT_S), "TOT_AMOUNT_S[" & pOrgCount - 1 & "," & val(Right$(pData(C_YEAR_MONTH), 2)) & "]")
      Call mParam.AddParameter(pData(C_TOT_AMOUNT_N), "TOT_AMOUNT_N[" & pOrgCount - 1 & "," & val(Right$(pData(C_YEAR_MONTH), 2)) & "]")
      
   Next i
   Call mParam.AddParameter(CStr(pOrgCount), "ORG_COUNT")
   Call mParam.AddParameter(CStr(sRow), "ROW_COUNT")
   E2_RepEMSR202 = True

BEFORE_EXIT:
   Call gSASc.SASDFree(pSASDIN)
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
   Dim pData As String
   Dim pDataRenter As String
   Dim pDataExport As String
   Dim pcol() As Long
   Dim recordCount As Long
   Dim dohCount As Long
   Dim pOrgID As Long
   Dim pSumData As Double
   Dim pSumTotal As Double
   Dim pSumTotalRenter() As Double
   Dim pSumSubTotal As Double
   Dim pSumSubTotalRenter() As Double
   Dim sCurRenter As String
   Dim sCurRenterName As String
   
   PrintReport = False
   Call E2_RepEMSR202
   With mvsp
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
   
   ReDim pSumTotalRenter(1 To 12) As Double
   ReDim pSumSubTotalRenter(1 To 12) As Double
   
   recordCount = val(mParam.GetValuesByName("ORG_COUNT"))
   For i = 1 To recordCount
      sCurRenter = mParam.GetValuesByName("RENTER_CODE[" & i - 1 & "]")
      If mIncludeRenter And mOldRenter <> sCurRenter And sCurRenter <> "" Then
         If i <> 1 Then
            ' Print Summary Renter
            pDataRenter = "รวม" & sCurRenterName
            pDataExport = pDataRenter & "|"
            For j = 10 To 12
               pDataRenter = pDataRenter & "|" & N02Dash(pSumSubTotalRenter(j), "#,##0.00")
               pDataExport = pDataExport & "|" & N02Dash(pSumSubTotalRenter(j), "#,##0.00")
            Next j
            For j = 1 To 9
               pDataRenter = pDataRenter & "|" & N02Dash(pSumSubTotalRenter(j), "#,##0.00")
               pDataExport = pDataExport & "|" & N02Dash(pSumSubTotalRenter(j), "#,##0.00")
            Next j
            pDataRenter = pDataRenter & "|" & Format$(pSumSubTotal, "#,##0.00") & ";"
            pDataExport = pDataExport & "|" & Format$(pSumSubTotal, "#,##0.00") & ";"
            
            mvsp.TableBorder = tbColumns
            pCurY = .currentY
            mvsp.FontBold = True
            If Not mvsp.AddTable(FORMAT_DETAIL_SUM_ALL, "", pDataRenter, pcol(), AddCheckNewPageHeight:=VSP_CHECK_NEWPAGE_ADJ, IgnoreWhenExceedCheckNewPageHeight:=True, AdjFormat:=FORMAT_DETAIL_SUM_ALL_ADJ, pExportData:=pDataExport) Then
               Call DrawLineHorizonSpecial(mvsp, pcol, FORMAT_HEADER, 1, 15)
               mvsp.NewPage
               pCurY = .currentY
               mvsp.TableBorder = tbColumns
               mvsp.FontBold = True
               mvsp.CancelPrintFile = True
               Call mvsp.AddTable(FORMAT_DETAIL_SUM_ALL, "", pDataRenter, pcol(), AdjFormat:=FORMAT_DETAIL_SUM_ALL_ADJ)
               mvsp.CancelPrintFile = False
            End If
            .DrawLine .MarginLeft, pCurY, .MarginLeft, .currentY
            .DrawLine .PageWidth - .MarginRight, pCurY, .PageWidth - .MarginRight, .currentY
            .DrawLine .MarginLeft, .currentY, .PageWidth - .MarginRight, .currentY
         End If
         
         pSumSubTotal = 0#
         ReDim pSumSubTotalRenter(1 To 12) As Double
         mOldRenter = mParam.GetValuesByName("RENTER_CODE[" & i - 1 & "]")
         sCurRenterName = "ผู้เช่า:[" & mParam.GetValuesByName("RENTER_CODE[" & i - 1 & "]") & "] " & mParam.GetValuesByName("RENTER_NAME[" & i - 1 & "]")
         pData = sCurRenterName & "|;"
       
         pCurY = .currentY
         If Not mvsp.AddTable("<100|;", "", pData, pcol(), AddCheckNewPageHeight:=VSP_CHECK_NEWPAGE_ADJ, IgnoreWhenExceedCheckNewPageHeight:=True, AdjFormat:=FORMAT_DETAIL_ADJ) Then
            Call DrawLineHorizonSpecial(mvsp, pcol, FORMAT_HEADER, 1, 15)
            mvsp.NewPage
            pCurY = .currentY
            mvsp.TableBorder = tbColumns
            mvsp.FontBold = False
            mvsp.CancelPrintFile = True
            Call mvsp.AddTable("<100|;", "", pData, pcol(), AdjFormat:=FORMAT_DETAIL_ADJ)
            mvsp.CancelPrintFile = False
         End If
         .DrawLine .MarginLeft, pCurY, .MarginLeft, .currentY
         .DrawLine .PageWidth - .MarginRight, pCurY, .PageWidth - .MarginRight, .currentY
         .DrawLine .MarginLeft + pcol(0), .currentY, .PageWidth - .MarginRight, .currentY
      End If
      
      pData = mParam.GetValuesByName("F_ORG_NAME[" & i - 1 & "]") & "|รหัส W"
      pSumData = 0
      For j = 10 To 12
         pData = pData & "|" & N02Dash(mParam.GetValuesByName("TOT_AMOUNT_W[" & i - 1 & "," & j & "]"), "#,##0.00")
         pSumData = pSumData + val(mParam.GetValuesByName("TOT_AMOUNT_W[" & i - 1 & "," & j & "]"))
         pSumTotalRenter(j) = pSumTotalRenter(j) + val(mParam.GetValuesByName("TOT_AMOUNT_W[" & i - 1 & "," & j & "]"))
         pSumSubTotalRenter(j) = pSumSubTotalRenter(j) + val(mParam.GetValuesByName("TOT_AMOUNT_W[" & i - 1 & "," & j & "]"))
      Next j
      For j = 1 To 9
         pData = pData & "|" & N02Dash(mParam.GetValuesByName("TOT_AMOUNT_W[" & i - 1 & "," & j & "]"), "#,##0.00")
         pSumData = pSumData + val(mParam.GetValuesByName("TOT_AMOUNT_W[" & i - 1 & "," & j & "]"))
         pSumTotalRenter(j) = pSumTotalRenter(j) + val(mParam.GetValuesByName("TOT_AMOUNT_W[" & i - 1 & "," & j & "]"))
         pSumSubTotalRenter(j) = pSumSubTotalRenter(j) + val(mParam.GetValuesByName("TOT_AMOUNT_W[" & i - 1 & "," & j & "]"))
      Next j
      pData = pData & "|" & Format$(pSumData, "#,##0.00") & ";"
      mvsp.TableBorder = tbColumns
      
      mvsp.FontBold = False
      '**********************************************************************************************
      pCurY = .currentY
      If Not mvsp.AddTable(FORMAT_DETAIL, "", pData, pcol(), AddCheckNewPageHeight:=VSP_CHECK_NEWPAGE_ADJ, IgnoreWhenExceedCheckNewPageHeight:=True, AdjFormat:=FORMAT_DETAIL_ADJ) Then
         Call DrawLineHorizonSpecial(mvsp, pcol, FORMAT_HEADER, 1, 15)
         mvsp.NewPage
         pCurY = .currentY
         mvsp.TableBorder = tbColumns
         mvsp.FontBold = False
         mvsp.CancelPrintFile = True
         Call mvsp.AddTable(FORMAT_DETAIL, "", pData, pcol(), AdjFormat:=FORMAT_DETAIL_ADJ)
         mvsp.CancelPrintFile = False
      End If
      .DrawLine .MarginLeft, pCurY, .MarginLeft, .currentY
      .DrawLine .PageWidth - .MarginRight, pCurY, .PageWidth - .MarginRight, .currentY
      .DrawLine .MarginLeft + pcol(0), .currentY, .PageWidth - .MarginRight, .currentY
      pSumTotal = pSumTotal + pSumData
      pSumSubTotal = pSumSubTotal + pSumData
      '**********************************************************************************************

      pData = "|รหัส M"
      pSumData = 0
      For j = 10 To 12
         pData = pData & "|" & N02Dash(mParam.GetValuesByName("TOT_AMOUNT_M[" & i - 1 & "," & j & "]"), "#,##0.00")
         pSumData = pSumData + val(mParam.GetValuesByName("TOT_AMOUNT_M[" & i - 1 & "," & j & "]"))
         pSumTotalRenter(j) = pSumTotalRenter(j) + val(mParam.GetValuesByName("TOT_AMOUNT_M[" & i - 1 & "," & j & "]"))
         pSumSubTotalRenter(j) = pSumSubTotalRenter(j) + val(mParam.GetValuesByName("TOT_AMOUNT_M[" & i - 1 & "," & j & "]"))
      Next j
      For j = 1 To 9
         pData = pData & "|" & N02Dash(mParam.GetValuesByName("TOT_AMOUNT_M[" & i - 1 & "," & j & "]"), "#,##0.00")
         pSumData = pSumData + val(mParam.GetValuesByName("TOT_AMOUNT_M[" & i - 1 & "," & j & "]"))
         pSumTotalRenter(j) = pSumTotalRenter(j) + val(mParam.GetValuesByName("TOT_AMOUNT_M[" & i - 1 & "," & j & "]"))
         pSumSubTotalRenter(j) = pSumSubTotalRenter(j) + val(mParam.GetValuesByName("TOT_AMOUNT_M[" & i - 1 & "," & j & "]"))
      Next j
      pData = pData & "|" & Format$(pSumData, "#,##0.00") & ";"
      mvsp.TableBorder = tbColumns
      mvsp.FontBold = False
'      '**********************************************************************************************
      pCurY = .currentY
      If Not mvsp.AddTable(FORMAT_DETAIL, "", pData, pcol(), AddCheckNewPageHeight:=VSP_CHECK_NEWPAGE_ADJ, IgnoreWhenExceedCheckNewPageHeight:=True, AdjFormat:=FORMAT_DETAIL_ADJ) Then
         Call DrawLineHorizonSpecial(mvsp, pcol, FORMAT_HEADER, 1, 15)
         mvsp.NewPage
         pCurY = .currentY
         mvsp.TableBorder = tbColumns
         mvsp.FontBold = False
         mvsp.CancelPrintFile = True
         Call mvsp.AddTable(FORMAT_DETAIL, "", pData, pcol(), AdjFormat:=FORMAT_DETAIL_ADJ)
         mvsp.CancelPrintFile = False
      End If
      .DrawLine .MarginLeft, pCurY, .MarginLeft, .currentY
      .DrawLine .PageWidth - .MarginRight, pCurY, .PageWidth - .MarginRight, .currentY
      .DrawLine .MarginLeft + pcol(0), .currentY, .PageWidth - .MarginRight, .currentY
      pSumTotal = pSumTotal + pSumData
      pSumSubTotal = pSumSubTotal + pSumData
'      '**********************************************************************************************
      
      pData = "|รหัส C"
      pSumData = 0
      For j = 10 To 12
         pData = pData & "|" & N02Dash(mParam.GetValuesByName("TOT_AMOUNT_C[" & i - 1 & "," & j & "]"), "#,##0.00")
         pSumData = pSumData + val(mParam.GetValuesByName("TOT_AMOUNT_C[" & i - 1 & "," & j & "]"))
         pSumTotalRenter(j) = pSumTotalRenter(j) + val(mParam.GetValuesByName("TOT_AMOUNT_C[" & i - 1 & "," & j & "]"))
         pSumSubTotalRenter(j) = pSumSubTotalRenter(j) + val(mParam.GetValuesByName("TOT_AMOUNT_C[" & i - 1 & "," & j & "]"))
      Next j
      For j = 1 To 9
         pData = pData & "|" & N02Dash(mParam.GetValuesByName("TOT_AMOUNT_C[" & i - 1 & "," & j & "]"), "#,##0.00")
         pSumData = pSumData + val(mParam.GetValuesByName("TOT_AMOUNT_C[" & i - 1 & "," & j & "]"))
         pSumTotalRenter(j) = pSumTotalRenter(j) + val(mParam.GetValuesByName("TOT_AMOUNT_C[" & i - 1 & "," & j & "]"))
         pSumSubTotalRenter(j) = pSumSubTotalRenter(j) + val(mParam.GetValuesByName("TOT_AMOUNT_C[" & i - 1 & "," & j & "]"))
      Next j
      pData = pData & "|" & Format$(pSumData, "#,##0.00") & ";"
      mvsp.TableBorder = tbColumns
      mvsp.FontBold = False
      '**********************************************************************************************
      pCurY = .currentY
      If Not mvsp.AddTable(FORMAT_DETAIL, "", pData, pcol(), AddCheckNewPageHeight:=VSP_CHECK_NEWPAGE_ADJ, IgnoreWhenExceedCheckNewPageHeight:=True, AdjFormat:=FORMAT_DETAIL_ADJ) Then
         Call DrawLineHorizonSpecial(mvsp, pcol, FORMAT_HEADER, 1, 15)
         mvsp.NewPage
         pCurY = .currentY
         mvsp.TableBorder = tbColumns
         mvsp.FontBold = False
         mvsp.CancelPrintFile = True
         Call mvsp.AddTable(FORMAT_DETAIL, "", pData, pcol(), AdjFormat:=FORMAT_DETAIL_ADJ)
         mvsp.CancelPrintFile = False
      End If
      .DrawLine .MarginLeft, pCurY, .MarginLeft, .currentY
      .DrawLine .PageWidth - .MarginRight, pCurY, .PageWidth - .MarginRight, .currentY
      .DrawLine .MarginLeft + pcol(0), .currentY, .PageWidth - .MarginRight, .currentY
      pSumTotal = pSumTotal + pSumData
      pSumSubTotal = pSumSubTotal + pSumData
      '**********************************************************************************************
      
      pData = "|รหัส V"
      pSumData = 0
      For j = 10 To 12
         pData = pData & "|" & N02Dash(mParam.GetValuesByName("TOT_AMOUNT_V[" & i - 1 & "," & j & "]"), "#,##0.00")
         pSumData = pSumData + val(mParam.GetValuesByName("TOT_AMOUNT_V[" & i - 1 & "," & j & "]"))
         pSumTotalRenter(j) = pSumTotalRenter(j) + val(mParam.GetValuesByName("TOT_AMOUNT_V[" & i - 1 & "," & j & "]"))
         pSumSubTotalRenter(j) = pSumSubTotalRenter(j) + val(mParam.GetValuesByName("TOT_AMOUNT_V[" & i - 1 & "," & j & "]"))
      Next j
      For j = 1 To 9
         pData = pData & "|" & N02Dash(mParam.GetValuesByName("TOT_AMOUNT_V[" & i - 1 & "," & j & "]"), "#,##0.00")
         pSumData = pSumData + val(mParam.GetValuesByName("TOT_AMOUNT_V[" & i - 1 & "," & j & "]"))
         pSumTotalRenter(j) = pSumTotalRenter(j) + val(mParam.GetValuesByName("TOT_AMOUNT_V[" & i - 1 & "," & j & "]"))
         pSumSubTotalRenter(j) = pSumSubTotalRenter(j) + val(mParam.GetValuesByName("TOT_AMOUNT_V[" & i - 1 & "," & j & "]"))
      Next j
      pData = pData & "|" & Format$(pSumData, "#,##0.00") & ";"
      mvsp.TableBorder = tbColumns
      mvsp.FontBold = False
      '**********************************************************************************************
      pCurY = .currentY
      If Not mvsp.AddTable(FORMAT_DETAIL, "", pData, pcol(), AddCheckNewPageHeight:=VSP_CHECK_NEWPAGE_ADJ, IgnoreWhenExceedCheckNewPageHeight:=True, AdjFormat:=FORMAT_DETAIL_ADJ) Then
         Call DrawLineHorizonSpecial(mvsp, pcol, FORMAT_HEADER, 1, 15)
         mvsp.NewPage
         pCurY = .currentY
         mvsp.TableBorder = tbColumns
         mvsp.FontBold = False
         mvsp.CancelPrintFile = True
         Call mvsp.AddTable(FORMAT_DETAIL, "", pData, pcol(), AdjFormat:=FORMAT_DETAIL_ADJ)
         mvsp.CancelPrintFile = False
      End If
      .DrawLine .MarginLeft, pCurY, .MarginLeft, .currentY
      .DrawLine .PageWidth - .MarginRight, pCurY, .PageWidth - .MarginRight, .currentY
      .DrawLine .MarginLeft + pcol(0), .currentY, .PageWidth - .MarginRight, .currentY
      pSumTotal = pSumTotal + pSumData
      pSumSubTotal = pSumSubTotal + pSumData
      '**********************************************************************************************
      
      pData = "|รหัส O"
      pSumData = 0
      For j = 10 To 12
         pData = pData & "|" & N02Dash(mParam.GetValuesByName("TOT_AMOUNT_O[" & i - 1 & "," & j & "]"), "#,##0.00")
         pSumData = pSumData + val(mParam.GetValuesByName("TOT_AMOUNT_O[" & i - 1 & "," & j & "]"))
         pSumTotalRenter(j) = pSumTotalRenter(j) + val(mParam.GetValuesByName("TOT_AMOUNT_O[" & i - 1 & "," & j & "]"))
         pSumSubTotalRenter(j) = pSumSubTotalRenter(j) + val(mParam.GetValuesByName("TOT_AMOUNT_O[" & i - 1 & "," & j & "]"))
      Next j
      For j = 1 To 9
         pData = pData & "|" & N02Dash(mParam.GetValuesByName("TOT_AMOUNT_O[" & i - 1 & "," & j & "]"), "#,##0.00")
         pSumData = pSumData + val(mParam.GetValuesByName("TOT_AMOUNT_O[" & i - 1 & "," & j & "]"))
         pSumTotalRenter(j) = pSumTotalRenter(j) + val(mParam.GetValuesByName("TOT_AMOUNT_O[" & i - 1 & "," & j & "]"))
         pSumSubTotalRenter(j) = pSumSubTotalRenter(j) + val(mParam.GetValuesByName("TOT_AMOUNT_O[" & i - 1 & "," & j & "]"))
      Next j
      pData = pData & "|" & Format$(pSumData, "#,##0.00") & ";"
      mvsp.TableBorder = tbColumns
      mvsp.FontBold = False
      '**********************************************************************************************
      pCurY = .currentY
      If Not mvsp.AddTable(FORMAT_DETAIL, "", pData, pcol(), AddCheckNewPageHeight:=VSP_CHECK_NEWPAGE_ADJ, IgnoreWhenExceedCheckNewPageHeight:=True, AdjFormat:=FORMAT_DETAIL_ADJ) Then
         Call DrawLineHorizonSpecial(mvsp, pcol, FORMAT_HEADER, 1, 15)
         mvsp.NewPage
         pCurY = .currentY
         mvsp.TableBorder = tbColumns
         mvsp.FontBold = False
         mvsp.CancelPrintFile = True
         Call mvsp.AddTable(FORMAT_DETAIL, "", pData, pcol(), AdjFormat:=FORMAT_DETAIL_ADJ)
         mvsp.CancelPrintFile = False
      End If
      .DrawLine .MarginLeft, pCurY, .MarginLeft, .currentY
      .DrawLine .PageWidth - .MarginRight, pCurY, .PageWidth - .MarginRight, .currentY
      .DrawLine .MarginLeft + pcol(0), .currentY, .PageWidth - .MarginRight, .currentY
      pSumTotal = pSumTotal + pSumData
      pSumSubTotal = pSumSubTotal + pSumData
      '**********************************************************************************************
      
      pData = "|รหัส S"
      pSumData = 0
      For j = 10 To 12
         pData = pData & "|" & N02Dash(mParam.GetValuesByName("TOT_AMOUNT_S[" & i - 1 & "," & j & "]"), "#,##0.00")
         pSumData = pSumData + val(mParam.GetValuesByName("TOT_AMOUNT_S[" & i - 1 & "," & j & "]"))
         pSumTotalRenter(j) = pSumTotalRenter(j) + val(mParam.GetValuesByName("TOT_AMOUNT_S[" & i - 1 & "," & j & "]"))
         pSumSubTotalRenter(j) = pSumSubTotalRenter(j) + val(mParam.GetValuesByName("TOT_AMOUNT_S[" & i - 1 & "," & j & "]"))
      Next j
      For j = 1 To 9
         pData = pData & "|" & N02Dash(mParam.GetValuesByName("TOT_AMOUNT_S[" & i - 1 & "," & j & "]"), "#,##0.00")
         pSumData = pSumData + val(mParam.GetValuesByName("TOT_AMOUNT_S[" & i - 1 & "," & j & "]"))
         pSumTotalRenter(j) = pSumTotalRenter(j) + val(mParam.GetValuesByName("TOT_AMOUNT_S[" & i - 1 & "," & j & "]"))
         pSumSubTotalRenter(j) = pSumSubTotalRenter(j) + val(mParam.GetValuesByName("TOT_AMOUNT_S[" & i - 1 & "," & j & "]"))
      Next j
      pData = pData & "|" & Format$(pSumData, "#,##0.00") & ";"
      mvsp.TableBorder = tbColumns
      mvsp.FontBold = False
      '**********************************************************************************************
      pCurY = .currentY
      If Not mvsp.AddTable(FORMAT_DETAIL, "", pData, pcol(), AddCheckNewPageHeight:=VSP_CHECK_NEWPAGE_ADJ, IgnoreWhenExceedCheckNewPageHeight:=True, AdjFormat:=FORMAT_DETAIL_ADJ) Then
         Call DrawLineHorizonSpecial(mvsp, pcol, FORMAT_HEADER, 1, 15)
         mvsp.NewPage
         pCurY = .currentY
         mvsp.TableBorder = tbColumns
         mvsp.FontBold = False
         mvsp.CancelPrintFile = True
         Call mvsp.AddTable(FORMAT_DETAIL, "", pData, pcol(), AdjFormat:=FORMAT_DETAIL_ADJ)
         mvsp.CancelPrintFile = False
      End If
      .DrawLine .MarginLeft, pCurY, .MarginLeft, .currentY
      .DrawLine .PageWidth - .MarginRight, pCurY, .PageWidth - .MarginRight, .currentY
      .DrawLine .MarginLeft + pcol(0), .currentY, .PageWidth - .MarginRight, .currentY
      pSumTotal = pSumTotal + pSumData
      pSumSubTotal = pSumSubTotal + pSumData
      
      
            
      
      '**********************************************************************************************
      
'      pData = Left$(mParam.GetValuesByName("F_ORG_CODE[" & i - 1 & "]"), 3) & "-" & Right$(mParam.GetValuesByName("F_ORG_CODE[" & i - 1 & "]"), 2) & "|รหัส N"
      pData = Left$(mParam.GetValuesByName("F_ORG_CODE[" & i - 1 & "]"), 3) & "-" & Right$(mParam.GetValuesByName("F_ORG_CODE[" & i - 1 & "]"), 2) & "|รวม"
      pSumData = 0
      For j = 10 To 12
         pData = pData & "|" & N02Dash(mParam.GetValuesByName("TOT_AMOUNT_N[" & i - 1 & "," & j & "]"), "#,##0.00")
         pSumData = pSumData + val(mParam.GetValuesByName("TOT_AMOUNT_N[" & i - 1 & "," & j & "]"))
'         pSumTotalRenter(j) = pSumTotalRenter(j) + val(mParam.GetValuesByName("TOT_AMOUNT_N[" & i - 1 & "," & j & "]"))
      Next j
      For j = 1 To 9
         pData = pData & "|" & N02Dash(mParam.GetValuesByName("TOT_AMOUNT_N[" & i - 1 & "," & j & "]"), "#,##0.00")
         pSumData = pSumData + val(mParam.GetValuesByName("TOT_AMOUNT_N[" & i - 1 & "," & j & "]"))
'         pSumTotalRenter(j) = pSumTotalRenter(j) + val(mParam.GetValuesByName("TOT_AMOUNT_N[" & i - 1 & "," & j & "]"))
      Next j
      pData = pData & "|" & Format$(pSumData, "#,##0.00") & ";"
      mvsp.TableBorder = tbColumns
      mvsp.FontBold = True
      '**********************************************************************************************
      pCurY = .currentY
      If Not mvsp.AddTable(FORMAT_DETAIL_SUM, "", pData, pcol(), AddCheckNewPageHeight:=VSP_CHECK_NEWPAGE_ADJ, IgnoreWhenExceedCheckNewPageHeight:=True, AdjFormat:=FORMAT_DETAIL_SUM_ADJ) Then
         Call DrawLineHorizonSpecial(mvsp, pcol, FORMAT_HEADER, 1, 15)
         mvsp.NewPage
         pCurY = .currentY
         mvsp.TableBorder = tbColumns
         mvsp.FontBold = False
         mvsp.CancelPrintFile = True
         Call mvsp.AddTable(FORMAT_DETAIL_SUM, "", pData, pcol(), AdjFormat:=FORMAT_DETAIL_SUM_ADJ)
         mvsp.CancelPrintFile = False
      End If
      '**********************************************************************************************
      .DrawLine .MarginLeft, pCurY, .MarginLeft, .currentY
      .DrawLine .PageWidth - .MarginRight, pCurY, .PageWidth - .MarginRight, .currentY
      .DrawLine .MarginLeft, .currentY, .PageWidth - .MarginRight, .currentY
      'pSumTotal = pSumTotal + pSumData
   Next i
   'FORMAT_DETAIL = ">92|>8;"
   
   ' Print Summary Renter
   If mIncludeRenter = True Then
      If (mParam.GetValuesByName("RENTER_CODE[" & i - 2 & "]") <> "") Then
         pDataRenter = "รวมผู้เช่า:[" & mParam.GetValuesByName("RENTER_CODE[" & i - 2 & "]") & "] " & mParam.GetValuesByName("RENTER_NAME[" & i - 2 & "]")
      Else
         pDataRenter = "รวมผู้เช่า"
      End If
      pDataExport = pDataRenter & "|"
      For j = 10 To 12
         pDataRenter = pDataRenter & "|" & N02Dash(pSumSubTotalRenter(j), "#,##0.00")
         pDataExport = pDataExport & "|" & N02Dash(pSumSubTotalRenter(j), "#,##0.00")
      Next j
      For j = 1 To 9
         pDataRenter = pDataRenter & "|" & N02Dash(pSumSubTotalRenter(j), "#,##0.00")
         pDataExport = pDataExport & "|" & N02Dash(pSumSubTotalRenter(j), "#,##0.00")
      Next j
      pDataRenter = pDataRenter & "|" & Format$(pSumSubTotal, "#,##0.00") & ";"
      pDataExport = pDataExport & "|" & Format$(pSumSubTotal, "#,##0.00") & ";"
      
      mvsp.TableBorder = tbColumns
      pCurY = .currentY
      mvsp.FontBold = True
      If Not mvsp.AddTable(FORMAT_DETAIL_SUM_ALL, "", pDataRenter, pcol(), AddCheckNewPageHeight:=VSP_CHECK_NEWPAGE_ADJ, IgnoreWhenExceedCheckNewPageHeight:=True, AdjFormat:=FORMAT_DETAIL_SUM_ALL_ADJ, pExportData:=pDataExport) Then
         Call DrawLineHorizonSpecial(mvsp, pcol, FORMAT_HEADER, 1, 15)
         mvsp.NewPage
         pCurY = .currentY
         mvsp.TableBorder = tbColumns
         mvsp.FontBold = True
         mvsp.CancelPrintFile = True
         Call mvsp.AddTable(FORMAT_DETAIL_SUM_ALL, "", pDataRenter, pcol(), AdjFormat:=FORMAT_DETAIL_SUM_ALL_ADJ)
         mvsp.CancelPrintFile = False
      End If
      .DrawLine .MarginLeft, pCurY, .MarginLeft, .currentY
      .DrawLine .PageWidth - .MarginRight, pCurY, .PageWidth - .MarginRight, .currentY
      .DrawLine .MarginLeft, .currentY, .PageWidth - .MarginRight, .currentY
   End If
   
   pData = "รวมเงินที่ใช้ไปทั้งหมดในขณะนี้"
   pDataExport = pData & "|"
   
   For j = 10 To 12
      pData = pData & "|" & N02Dash(pSumTotalRenter(j), "#,##0.00")
      pDataExport = pDataExport & "|" & N02Dash(pSumTotalRenter(j), "#,##0.00")
   Next j
   For j = 1 To 9
      pData = pData & "|" & N02Dash(pSumTotalRenter(j), "#,##0.00")
      pDataExport = pDataExport & "|" & N02Dash(pSumTotalRenter(j), "#,##0.00")
   Next
   
   pData = pData & "|" & Format$(pSumTotal, "#,##0.00") & ";"
   pDataExport = pDataExport & "|" & Format$(pSumTotal, "#,##0.00") & ";"
   
   mvsp.TableBorder = tbColumns
   pCurY = .currentY
   mvsp.FontBold = True
   If Not mvsp.AddTable(FORMAT_DETAIL_SUM_ALL, "", pData, pcol(), AddCheckNewPageHeight:=VSP_CHECK_NEWPAGE_ADJ, IgnoreWhenExceedCheckNewPageHeight:=True, AdjFormat:=FORMAT_DETAIL_SUM_ALL_ADJ, pExportData:=pDataExport) Then
      Call DrawLineHorizonSpecial(mvsp, pcol, FORMAT_HEADER, 1, 15)
      mvsp.NewPage
      pCurY = .currentY
      mvsp.TableBorder = tbColumns
      mvsp.FontBold = True
      mvsp.CancelPrintFile = True
      Call mvsp.AddTable(FORMAT_DETAIL_SUM_ALL, "", pData, pcol(), AdjFormat:=FORMAT_DETAIL_SUM_ALL_ADJ)
      mvsp.CancelPrintFile = False
   End If
   .DrawLine .MarginLeft, pCurY, .MarginLeft, .currentY
   .DrawLine .PageWidth - .MarginRight, pCurY, .PageWidth - .MarginRight, .currentY
   .DrawLine .MarginLeft, .currentY, .PageWidth - .MarginRight, .currentY
   
   
'   mvsp.TableBorder = tbNone
'   pCurY = .currentY
'   mvsp.FontBold = True
'   mvsp.AddTable FORMAT_DETAIL_SUM_ALL, "", pData, pcol()
'   flaglastrec = True
'   .DrawLine .MarginLeft + pcol(0), pCurY, .MarginLeft + pcol(1), pCurY
'   .DrawLine .MarginLeft + pcol(0), .currentY, .MarginLeft + pcol(1), .currentY
'   .DrawLine .PageWidth - .MarginRight, pCurY, .PageWidth - .MarginRight, .currentY
'   .DrawLine .MarginLeft + pcol(0), pCurY, .MarginLeft + pcol(0), .currentY
      
   .EndDoc
   
   Call modUtil.PrintOverlayPageNo(mvsp)
   
   End With
   PrintReport = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintReport")
   Err.Raise gErrhandler.LastErrNo, "PrintReport", gErrhandler.LastErrMsg
End Function
