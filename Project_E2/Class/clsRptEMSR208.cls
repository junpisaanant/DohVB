VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSR208"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME As String = "clsRptEMSR208"
Private Const C_REPORT_NO As String = "EMSR208"
Private WithEvents mvsp  As SVSP
Attribute mvsp.VB_VarHelpID = -1
Private mAgrd As CgrdArray
Private mReportCondition As String
Private Enum COL_OUT
   EQ_TYPE_CODE
   RENT_GROUP_CODE
   RENT_GROUP_NAME
   OWN_ORG_ID
   ORG_FULLCODE
   ORG_NAME
   COUNT_DOH
   STD_TIME
   TOT_W
   TOT_M
   TOT_C
   TOT_V
   TOT_O
   TOT_F
   TOT_R
   TOT_S
   TOT_N
   TOT_U
   UTILIZATION
   TOTAL_HOUR
   PERCENT_W
   PERCENT_F
   PERCENT_R
   PERCENT_S
   PERCENT_N
   PERCENT_U
   UTILIZATION_STD_DAY
   TOT_Y
   PERCENT_Y
   COL_COUNT
End Enum

Private mCurrentIndex As Long

Private mBUDGET_YEAR As Long
Private mORG_CODE_FROM As String
Private mORG_CODE_TO As String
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

Public Property Let ORG_CODE_FROM(pValue As String)
   mORG_CODE_FROM = pValue
End Property

Public Property Let ORG_CODE_TO(pValue As String)
   mORG_CODE_TO = pValue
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
   Set mvsp = pValue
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
   
   .FontBold = G_FONTBOLDHEADER
   .FontName = G_FONTNAMEHEADER
   .FontSize = 12
   .FontBold = True
       
   .TableBorder = tbNone
   .FontSize = 10
   
   Call .AddTable("<100|;", "", "ศูนย์เครื่องจักรกล : " & Format_Org(mAgrd.data(mCurrentIndex, COL_OUT.ORG_FULLCODE), True) & "[" & mAgrd.data(mCurrentIndex, COL_OUT.ORG_NAME) & "]|;", pcol)
  
   .TableBorder = tbColumns
   .DrawLine .MarginLeft, .currentY, .PageWidth - .MarginRight, .currentY
   pCurY = mvsp.currentY
   
   .FontSize = 10
   pformat = "^16|^7|^10|^8|^8|^9|^8|^9|^11|^9|^9|^10|^9|^8|^8|^7|^8|^8|^10|^9|^9|^8;"
   pData = "รหัส - กลุ่ม|จำ|งานตาม|งาน|ฉุกเฉิน|งาน|งาน|อุปสรรค|ชำรุด/|รองาน|รอสนับ|ความผิด|รอ|%|%|%|%|%|%|%|เวลา|UTILIZ"
   Call .AddExportCol("ศูนย์|")
   Call .AddTable(pformat, "", pData, pcol)
   
   pData = "เครื่องจักรกล|นวน|หน้าที่|ของผู้|/ สาธา|อื่น ๆ|นอก|ธรรม|บริการ|ระหว่าง|สนุน|ของผู้|เช่า|ใช้งาน|อุป|จอด|รองาน|รอสนับ|ความผิด|รอ|มาตร|ATION"
   Call .AddExportCol("เครื่องจักรกล|")
   Call .AddTable(pformat, "", pData, pcol)
      
   pData = "|(คัน)|ปกติ|ให้เช่า|รณะ|ของ|กรมฯ|ชาติ|หล่อลื่น|เช่า|งาน|ให้เช่า|ใช้||สรรค|เสีย|ระหว่าง|สนุน|ของผู้|เช่าใช้|ฐาน|(%)"
   Call .AddExportCol("|")
   Call .AddTable(pformat, "", pData, pcol)
   
   pData = "||W|M|C|กรมฯ V|O|F|R|S|N|U|Y||||เช่า|งาน|ให้เช่า||ต่อปี|"
   Call .AddExportCol("|")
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
   Call mAgrd.init(COL_OUT.COL_COUNT)
End Sub

Private Sub Class_Terminate()
   Set mAgrd = Nothing
End Sub

Private Sub mVSP_EndPage()
On Error GoTo ErrHandle

   mvsp.CancelPrintFile = mvsp.SaveFile And Not flaglastrec
      
   Call PrintFooterGlobal(mvsp, C_REPORT_NO)
   
   mvsp.CancelPrintFile = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_EndPage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_EndPage", gErrhandler.LastErrMsg

End Sub
Private Sub mVSP_NewPage()
On Error GoTo ErrHandle
Dim oldTableBorder As Integer
Dim bFontBold As Boolean
oldTableBorder = mvsp.TableBorder
bFontBold = mvsp.FontBold
   
   mvsp.FontBold = False
   mvsp.CancelPrintFile = mvsp.SaveFile And IIf(mvsp.CurrentPage > 1, True, False)
   
   Dim pcol() As Long
   
   If mYEAR_FROM & Format$(mMONTH_FROM, "00") <> mYEAR_TO & Format$(mMONTH_TO, "00") Then
      Call PrintHeaderGlobal(mvsp, REPORT_NAME, gCurrBudgetEquipDesc & " ปีงบประมาณ " & mBUDGET_YEAR & " (" & LongMonthTH(mMONTH_FROM) & " " & mYEAR_FROM & "-" & LongMonthTH(mMONTH_TO) & " " & mYEAR_TO & ")", GetServerUserDate(True), , , "<10|^80|>10;", C_REPORT_HEADER_FORMAT_LINE1)
   Else
      Call PrintHeaderGlobal(mvsp, REPORT_NAME, gCurrBudgetEquipDesc & " ปีงบประมาณ " & mBUDGET_YEAR & " (" & LongMonthTH(mMONTH_FROM) & " " & mYEAR_FROM & ")", GetServerUserDate(True), , , "<15|^70|>15;")
   End If
   
   mvsp.TableBorder = tbNone
   Call mvsp.AddTable_MAdj("100|;", mReportCondition & "|;", pcol, "")
   mvsp.TableBorder = tbAll
   
   Call PrintHeaderTable
   
   mvsp.CancelPrintFile = False
   mvsp.TableBorder = oldTableBorder
   mvsp.FontBold = bFontBold
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_NewPage")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function E2_RepEMSR208() As Boolean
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
   E2_RepEMSR208 = False
   pSASDIN = gSASc.SASDAlloc

   If Not SASDClear(gSASc, pSASDIN) Then GoTo BEFORE_EXIT
   mReportCondition = "เงื่อนไข : " 'ปีงบประมาณ " & mBUDGET_YEAR
   
   With frmEMSS225
      
'      If .cboMonth(0).Text <> "" And .cboMonth(1).Text <> "" And .cboMonth(0).Text <> .cboMonth(1).Text Then
'         mReportCondition = mReportCondition & " ,เดือน จาก " & .cboMonth(0).Text & " ปี " & .txtYear(14).Text
'         mReportCondition = mReportCondition & " ถึง " & .cboMonth(1).Text & " ปี " & .txtYear(15).Text
'      ElseIf .cboMonth(8).Text <> "" Then
'         mReportCondition = mReportCondition & " ,เดือน " & .cboMonth(0).Text & " ปี " & .txtYear(14).Text
'      End If
            
      If .mskOrgCode(6).Text <> ClearMskEd(.mskOrgCode(6)) And .mskOrgCode(7).Text <> ClearMskEd(.mskOrgCode(7)) And .mskOrgCode(6).Text <> .mskOrgCode(7).Text Then
         mReportCondition = mReportCondition & "ศูนย์เครื่องจักรกล จาก " & .mskOrgCode(6).Text & " "
         mReportCondition = mReportCondition & " " & .txtOrgName(6).Text & " ถึง "
         mReportCondition = mReportCondition & .mskOrgCode(7).Text & " " & .txtOrgName(7).Text
      ElseIf .mskOrgCode(6).Text <> ClearMskEd(.mskOrgCode(6)) Then
         mReportCondition = mReportCondition & "ศูนย์เครื่องจักรกล " & .mskOrgCode(6).Text & " "
         mReportCondition = mReportCondition & " " & .txtOrgName(6).Text
      End If
      
   End With
   'input Data
   If Not SASDAddVar(gSASc, pSASDIN, "BUDGET_YEAR", mBUDGET_YEAR) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASDIN, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   
   If Len(Trim$(mORG_CODE_FROM)) > 0 Then
      If Not SASDAddVar(gSASc, pSASDIN, "ORG_CODE_FR", mORG_CODE_FROM) Then GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(mORG_CODE_TO)) > 0 Then
      If Not SASDAddVar(gSASc, pSASDIN, "ORG_CODE_TO", mORG_CODE_TO) Then GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, pSASDIN, "YEAR_MONTH_FR", mYEAR_FROM & Format$(mMONTH_FROM, "00")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASDIN, "YEAR_MONTH_TO", mYEAR_TO & Format$(mMONTH_TO, "00")) Then GoTo BEFORE_EXIT

   If Not CallService(gSASc, "E2_RepEMSR208", pSASDIN, pSASDOUT, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   sData = gSASc.SASDGetValue(pSASDOUT, "RET_CODE")
   pMsg = gSASc.SASDGetValue(pSASDOUT, "RET_MSG")
   If Not SASDShow_Return_Get(gSASc, pSASDOUT) Then GoTo BEFORE_EXIT
   sRow = val(gSASc.SASDGetValue(pSASDOUT, "ROW_COUNT"))
   
  ReDim pData(COL_OUT.COL_COUNT - 1) As String

   Dim cls As clsPipeData
   Set cls = New clsPipeData

   If Not cls.init(gSASc, Enum_PipeType.ColumnPipe, sRow, COL_OUT.COL_COUNT, pSASDOUT) Then
      GoTo BEFORE_EXIT
   End If

   Call cls.SetValue(COL_OUT.EQ_TYPE_CODE, "EQ_TYPE_CODE")
   Call cls.SetValue(COL_OUT.RENT_GROUP_CODE, "RENT_GROUP_CODE")
   Call cls.SetValue(COL_OUT.RENT_GROUP_NAME, "RENT_GROUP_NAME")
   Call cls.SetValue(COL_OUT.OWN_ORG_ID, "OWN_ORG_ID")
   Call cls.SetValue(COL_OUT.ORG_FULLCODE, "ORG_FULLCODE")
   Call cls.SetValue(COL_OUT.ORG_NAME, "ORG_NAME")
   Call cls.SetValue(COL_OUT.COUNT_DOH, "COUNT_DOH")
   Call cls.SetValue(COL_OUT.STD_TIME, "STD_TIME")
   Call cls.SetValue(COL_OUT.TOT_W, "TOT_W")
   Call cls.SetValue(COL_OUT.TOT_M, "TOT_M")
   Call cls.SetValue(COL_OUT.TOT_C, "TOT_C")
   Call cls.SetValue(COL_OUT.TOT_V, "TOT_V")
   Call cls.SetValue(COL_OUT.TOT_O, "TOT_O")
   Call cls.SetValue(COL_OUT.TOT_F, "TOT_F")
   Call cls.SetValue(COL_OUT.TOT_R, "TOT_R")
   Call cls.SetValue(COL_OUT.TOT_S, "TOT_S")
   Call cls.SetValue(COL_OUT.TOT_N, "TOT_N")
   Call cls.SetValue(COL_OUT.TOT_U, "TOT_U")
   Call cls.SetValue(COL_OUT.TOT_Y, "TOT_Y")
   Call cls.SetValue(COL_OUT.UTILIZATION, "UTILIZATION")
   Call cls.SetValue(COL_OUT.UTILIZATION_STD_DAY, "UTILIZATION_STD_DAY")
   
   mAgrd.Clear
   
   For i = 0 To sRow - 1
      ReDim pData(COL_OUT.COL_COUNT - 1) As String
      
      pData(COL_OUT.EQ_TYPE_CODE) = cls.GetValue(COL_OUT.EQ_TYPE_CODE)
      pData(COL_OUT.RENT_GROUP_CODE) = cls.GetValue(COL_OUT.RENT_GROUP_CODE)
      pData(COL_OUT.RENT_GROUP_NAME) = cls.GetValue(COL_OUT.RENT_GROUP_NAME)
      pData(COL_OUT.OWN_ORG_ID) = cls.GetValue(COL_OUT.OWN_ORG_ID)
      pData(COL_OUT.ORG_FULLCODE) = cls.GetValue(COL_OUT.ORG_FULLCODE)
      pData(COL_OUT.ORG_NAME) = cls.GetValue(COL_OUT.ORG_NAME)
      pData(COL_OUT.COUNT_DOH) = cls.GetValue(COL_OUT.COUNT_DOH)
      pData(COL_OUT.STD_TIME) = cls.GetValue(COL_OUT.STD_TIME)
      pData(COL_OUT.TOT_W) = cls.GetValue(COL_OUT.TOT_W)
      pData(COL_OUT.TOT_M) = cls.GetValue(COL_OUT.TOT_M)
      pData(COL_OUT.TOT_C) = cls.GetValue(COL_OUT.TOT_C)
      pData(COL_OUT.TOT_V) = cls.GetValue(COL_OUT.TOT_V)
      pData(COL_OUT.TOT_O) = cls.GetValue(COL_OUT.TOT_O)
      pData(COL_OUT.TOT_F) = cls.GetValue(COL_OUT.TOT_F)
      pData(COL_OUT.TOT_R) = cls.GetValue(COL_OUT.TOT_R)
      pData(COL_OUT.TOT_S) = cls.GetValue(COL_OUT.TOT_S)
      pData(COL_OUT.TOT_N) = cls.GetValue(COL_OUT.TOT_N)
      pData(COL_OUT.TOT_U) = cls.GetValue(COL_OUT.TOT_U)
      pData(COL_OUT.TOT_Y) = cls.GetValue(COL_OUT.TOT_Y)
      pData(COL_OUT.UTILIZATION) = cls.GetValue(COL_OUT.UTILIZATION)
      pData(COL_OUT.UTILIZATION_STD_DAY) = cls.GetValue(COL_OUT.UTILIZATION_STD_DAY)
      
      pData(COL_OUT.TOTAL_HOUR) = val(pData(COL_OUT.TOT_W)) + _
                                  val(pData(COL_OUT.TOT_M)) + _
                                  val(pData(COL_OUT.TOT_C)) + _
                                  val(pData(COL_OUT.TOT_V)) + _
                                  val(pData(COL_OUT.TOT_O)) + _
                                  val(pData(COL_OUT.TOT_F)) + _
                                  val(pData(COL_OUT.TOT_R)) + _
                                  val(pData(COL_OUT.TOT_S)) + _
                                  val(pData(COL_OUT.TOT_N)) + _
                                  val(pData(COL_OUT.TOT_U)) + _
                                  val(pData(COL_OUT.TOT_Y))
                                     
      If val(pData(COL_OUT.TOTAL_HOUR)) > 0 Then
         pData(COL_OUT.PERCENT_F) = Math.Round((val(pData(COL_OUT.TOT_F)) * 100) / val(pData(COL_OUT.TOTAL_HOUR)), 2)
         pData(COL_OUT.PERCENT_R) = Math.Round((val(pData(COL_OUT.TOT_R)) * 100) / val(pData(COL_OUT.TOTAL_HOUR)), 2)
         pData(COL_OUT.PERCENT_S) = Math.Round((val(pData(COL_OUT.TOT_S)) * 100) / val(pData(COL_OUT.TOTAL_HOUR)), 2)
         pData(COL_OUT.PERCENT_N) = Math.Round((val(pData(COL_OUT.TOT_N)) * 100) / val(pData(COL_OUT.TOTAL_HOUR)), 2)
         pData(COL_OUT.PERCENT_U) = Math.Round((val(pData(COL_OUT.TOT_U)) * 100) / val(pData(COL_OUT.TOTAL_HOUR)), 2)
         pData(COL_OUT.PERCENT_Y) = Math.Round((val(pData(COL_OUT.TOT_Y)) * 100) / val(pData(COL_OUT.TOTAL_HOUR)), 2)
      Else
         pData(COL_OUT.PERCENT_F) = "0"
         pData(COL_OUT.PERCENT_R) = "0"
         pData(COL_OUT.PERCENT_S) = "0"
         pData(COL_OUT.PERCENT_N) = "0"
         pData(COL_OUT.PERCENT_U) = "0"
         pData(COL_OUT.PERCENT_Y) = "0"
      End If
      
      pData(COL_OUT.PERCENT_W) = 100 - val(pData(COL_OUT.PERCENT_F)) - _
                              val(pData(COL_OUT.PERCENT_R)) - _
                              val(pData(COL_OUT.PERCENT_S)) - _
                              val(pData(COL_OUT.PERCENT_N)) - _
                              val(pData(COL_OUT.PERCENT_U)) - _
                              val(pData(COL_OUT.PERCENT_Y))
                              
      Call mAgrd.Add(pData())
   Next i
   
   E2_RepEMSR208 = True
   Call gSASc.SASDFree(pSASDIN)

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "E2_RepEMSR208")
   Err.Raise gErrhandler.LastErrNo, "E2_RepEMSR208", gErrhandler.LastErrMsg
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
   Dim pcol() As Long
   Dim pDOHCount As Long
   Dim pSumCount As Long
   Dim pOldDoh As String
   Dim pOldOrg As String
   Dim iPage As Integer
   
   Dim sumStdUtiliza As Double
   Dim totalStdUtiliza As Double
   Dim texHi As Double
   PrintReport = False
   Call E2_RepEMSR208
   
   With mvsp
      .Orientation = orLandscape
      .MarginLeft = G_MARGINLEFT
      .MarginRight = G_MARGINRIGHT
      .MarginBottom = G_MARGINBOTTOM
      .MarginTop = G_MARGINTOP
      flaglastrec = False
      flgsave_pr_Head = True
      .FontSize = 10
      mCurrentIndex = 1
      
      .StartDoc
      flgsave_pr_Head = False
      For i = 1 To mAgrd.ItemCount
         mCurrentIndex = i
         If i > 1 Then
            If pOldDoh <> Format_Org(mAgrd.data(i, COL_OUT.ORG_FULLCODE), True) & " [" & mAgrd.data(i, COL_OUT.ORG_NAME) & "]" Then
               mvsp.FontBold = True
               .TableBorder = tbNone
               
               .ForceExportData = False
               Call PrintSum(sumStdUtiliza, pDOHCount, Format_Org(mAgrd.data(i - 1, COL_OUT.ORG_FULLCODE)), i)
               .ForceExportData = True
               
               'Call mVSP.AddTable("<35|<65;", "", "รวมเครื่องจักรกลศูนย์เครื่องจักรกล " & pOldDoh & ":|" & Format$(pDOHCount, "#,##0" & " รายการ"), pCol())
               pOldDoh = Format_Org(mAgrd.data(i, COL_OUT.ORG_FULLCODE), True) & " [" & mAgrd.data(i, COL_OUT.ORG_NAME) & "]"
               pDOHCount = 0
               pOldOrg = ""
               mvsp.NewPage
            End If
         Else
            pOldDoh = Format_Org(mAgrd.data(i, COL_OUT.ORG_FULLCODE), True) & " [" & mAgrd.data(i, COL_OUT.ORG_NAME) & "]"
         End If

         pformat = "<16|>7|>10|>8|>8|>9|>8|>9|>11|>9|>9|>10|>9|>8|>8|>7|>8|>8|>10|>9|>9|>8;"
         
         pData = mAgrd.data(i, COL_OUT.EQ_TYPE_CODE) & "-" & mAgrd(i, COL_OUT.RENT_GROUP_CODE) & "[" & mAgrd(i, COL_OUT.RENT_GROUP_NAME) & "]|" & _
         modUtil.FormatNumberEx(mAgrd.data(i, COL_OUT.COUNT_DOH), 0, True, "-") & "|" & _
         modUtil.FormatNumberEx(mAgrd.data(i, COL_OUT.TOT_W), 0, True, "-") & "|" & _
         modUtil.FormatNumberEx(mAgrd.data(i, COL_OUT.TOT_M), 0, True, "-") & "|" & _
         modUtil.FormatNumberEx(mAgrd.data(i, COL_OUT.TOT_C), 0, True, "-") & "|" & _
         modUtil.FormatNumberEx(mAgrd.data(i, COL_OUT.TOT_V), 0, True, "-") & "|" & _
         modUtil.FormatNumberEx(mAgrd.data(i, COL_OUT.TOT_O), 0, True, "-") & "|" & _
         modUtil.FormatNumberEx(mAgrd.data(i, COL_OUT.TOT_F), 0, True, "-") & "|" & _
         modUtil.FormatNumberEx(mAgrd.data(i, COL_OUT.TOT_R), 0, True, "-") & "|" & _
         modUtil.FormatNumberEx(mAgrd.data(i, COL_OUT.TOT_S), 0, True, "-") & "|" & _
         modUtil.FormatNumberEx(mAgrd.data(i, COL_OUT.TOT_N), 0, True, "-") & "|" & _
         modUtil.FormatNumberEx(mAgrd.data(i, COL_OUT.TOT_U), 0, True, "-") & "|" & _
         modUtil.FormatNumberEx(mAgrd.data(i, COL_OUT.TOT_Y), 0, True, "-") & "|" & _
         modUtil.FormatNumberEx(mAgrd.data(i, COL_OUT.PERCENT_W), 2, True, "-") & "|" & _
         modUtil.FormatNumberEx(mAgrd.data(i, COL_OUT.PERCENT_F), 2, True, "-") & "|" & _
         modUtil.FormatNumberEx(mAgrd.data(i, COL_OUT.PERCENT_R), 2, True, "-") & "|" & _
         modUtil.FormatNumberEx(mAgrd.data(i, COL_OUT.PERCENT_S), 2, True, "-") & "|" & _
         modUtil.FormatNumberEx(mAgrd.data(i, COL_OUT.PERCENT_N), 2, True, "-") & "|" & _
         modUtil.FormatNumberEx(mAgrd.data(i, COL_OUT.PERCENT_U), 2, True, "-") & "|" & _
         modUtil.FormatNumberEx(mAgrd.data(i, COL_OUT.PERCENT_Y), 2, True, "-") & "|" & _
         mAgrd.data(i, COL_OUT.STD_TIME) & "|" & _
         modUtil.FormatNumberEx(mAgrd.data(i, COL_OUT.UTILIZATION), 2, True, "-") & ";"
         
         sumStdUtiliza = sumStdUtiliza + CDbl(UnFormat_Number(mAgrd.data(i, COL_OUT.UTILIZATION_STD_DAY)))
         'sumStdUtiliza = sumStdUtiliza + mAgrd.data(i, C_UTILIZATION_STD_DAY)
         totalStdUtiliza = totalStdUtiliza + CDbl(UnFormat_Number(mAgrd.data(i, COL_OUT.UTILIZATION_STD_DAY)))
          sumStdUtiliza = 0
         
         pCurY = .currentY
         .TableBorder = tbBoxColumns
         mvsp.FontBold = False
         If i + 1 <= mAgrd.ItemCount And pOldDoh <> mAgrd.data(i + 1, COL_OUT.EQ_TYPE_CODE) & "-" & mAgrd.data(i + 1, COL_OUT.RENT_GROUP_CODE) Then
            texHi = 0
            Call CalTable(mvsp, pcol(), pformat, pData, texHi)
            Call ChkNewPage(texHi * 2)
         ElseIf i = mAgrd.ItemCount Then
            texHi = 0
            Call CalTable(mvsp, pcol(), pformat, pData, texHi)
            Call ChkNewPage(texHi * 3)
         End If
         
         Call .AddExportCol(Format_Org(mAgrd.data(mCurrentIndex, COL_OUT.ORG_FULLCODE), True) & "[" & mAgrd.data(mCurrentIndex, COL_OUT.ORG_NAME) & "]")
         'Call .AddTable_MAdj(pformat, pData, pcol(), "0.86|0|0|0|0|0|0|0|0|0|0|0|0|0|0|0|0|0|0|0|0|0")
         Call .AddTable_MAdj(pformat, pData, pcol(), "0.86|0|0|0|0|0|0|0|0|0|0|0|0|0.8|0.8|0.8|0.8|0.8|0.8|0.8|0|0.8|;")
         flgsave_pr_Head = True
         pDOHCount = pDOHCount + 1
         pSumCount = pSumCount + 1
      Next i
      
      mvsp.FontBold = True
      
      .TableBorder = tbNone
'      Call mVSP.AddTable("<35|<65;", "", "รวมเครื่องจักรกลศูนย์เครื่องจักรกล " & pOldDoh & ":|" & Format$(pDOHCount, "#,##0" & " รายการ"), pCol())
'      Call mVSP.AddTable("<35|<65;", "", "รวมเครื่องจักรกลทั้งหมด:" & "|" & Format$(pSumCount, "#,##0" & " รายการ"), pCol())
      
      .ForceExportData = False
      Call PrintSum(sumStdUtiliza, pDOHCount, Format_Org(mAgrd.data(i - 1, COL_OUT.ORG_FULLCODE)), mAgrd.ItemCount)
      .ForceExportData = True
      
      If pSumCount > 0 Then
         'Call mvsp.AddTable("<35|<15|>53|>5;", "", "รวมเครื่องจักรกลทั้งหมด:" & "|" & Format_Number(pSumCount, 0) & " รายการ|" & _
                         "โดยรวมทั้งหมด(%)|" & FormatNumberEx(sumStdUtiliza / pSumCount, , , "-") & ";", pcol())
         Call mvsp.AddTable("<36|<14|>53|>5;", "", "รวมเครื่องจักรกลทั้งหมด:" & "|" & Format_Number(pSumCount, 0) & " รายการ|" & _
                         "โดยรวมทั้งหมด(%)|" & FormatNumberEx(sumStdUtiliza / pSumCount, , , "-") & ";", pcol())
      Else
         'Call mvsp.AddTable("<35|<15|>53|>5;", "", "รวมเครื่องจักรกลทั้งหมด:|0 รายการ|โดยรวมทั้งหมด(%)|0;", pcol())
         Call mvsp.AddTable("<36|<14|>53|>5;", "", "รวมเครื่องจักรกลทั้งหมด:|0 รายการ|โดยรวมทั้งหมด(%)|0;", pcol())
      End If
      
      flaglastrec = True
      
      .EndDoc


      Call modUtil.PrintOverlayPageNo(mvsp, , 580)
      
   End With
   
   PrintReport = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintReport")
   Err.Raise gErrhandler.LastErrNo, "PrintReport", gErrhandler.LastErrMsg
End Function


Private Sub PrintSum(sumUtil As Double, count As Long, pOldDoh As String, row As Long)
On Error GoTo ErrHandle
Dim strPrint As String
Dim pformat  As String
Dim tmpY As Double
Dim pcol() As Long
Dim texHi As Double
   'pformat = "<35|<15|>53|>5;"
   pformat = "<36|<14|>53|>5;"
   If count > 0 Then
      strPrint = "รวมเครื่องจักรกลรหัส-กลุ่ม " & pOldDoh & ":|" & Format_Number(count, 0) & " รายการ|" & _
             "โดยรวม " & pOldDoh & "(%)|" & FormatNumberEx(sumUtil / count, , , "-") & ";"
   Else
      strPrint = "รวมเครื่องจักรกลรหัส-กลุ่ม :|0 รายการ|โดยรวม (%)|0;"
   End If
   mvsp.TableBorder = tbNone
   
   If row = mAgrd.ItemCount Then
      texHi = 0
      Call CalTable(mvsp, pcol(), pformat, strPrint, texHi)
      Call ChkNewPage(texHi * 4)
   End If
   
   Call mvsp.AddTable(pformat, "", strPrint, pcol())
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintSum")
   Err.Raise gErrhandler.LastErrNo, "PrintSum", gErrhandler.LastErrMsg
End Sub
Private Function ChkNewPage(texHi As Double)
On Error GoTo ErrHandle
   
   With mvsp
      If .currentY + texHi > .PageHeight - .MarginBottom - 200 Then
         Call .NewPage
      End If
   End With
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ChkNewPage")
   Err.Raise gErrhandler.LastErrNo, "ChkNewPage", gErrhandler.LastErrMsg
End Function

