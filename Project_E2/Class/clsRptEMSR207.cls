VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSR207"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME As String = "clsRptEMSR207"
Private Const C_REPORT_NO As String = "EMSR207"
Private WithEvents mvsp  As SVSP
Attribute mvsp.VB_VarHelpID = -1
Private mAgrd As CgrdArray
Private mReportCondition As String

Private Enum COL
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
Private mEQ_TYPE_CODE_FROM As String
Private mEQ_TYPE_CODE_TO As String
Private mMONTH_FROM As Long
Private mYEAR_FROM As Long
Private mMONTH_TO As Long
Private mYEAR_TO As Long
Private mRENT_TYPE As String
Private mRENT_GROUP_CODE_FR As String
Private mRENT_GROUP_CODE_TO As String

Private REPORT_NAME As String

Dim flaglastrec As Boolean
Dim flgsave_pr_Head As Boolean

Public Property Let LET_REPORT_NAME(pValue As String)
   REPORT_NAME = pValue
End Property

Public Property Let BUDGET_YEAR(pValue As Long)
   mBUDGET_YEAR = pValue
End Property

Public Property Let EQ_TYPE_CODE_FROM(pValue As String)
   mEQ_TYPE_CODE_FROM = pValue
End Property

Public Property Let EQ_TYPE_CODE_TO(pValue As String)
   mEQ_TYPE_CODE_TO = pValue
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

Public Property Let RENT_TYPE(pValue As String)
   mRENT_TYPE = pValue
End Property

Public Property Let RENT_GROUP_CODE_FR(pValue As String)
   mRENT_GROUP_CODE_FR = pValue
End Property

Public Property Let RENT_GROUP_CODE_TO(pValue As String)
   mRENT_GROUP_CODE_TO = pValue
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
   
   .ForceExportData = False
   Call .AddTable("<100;", "", "รหัส-กลุ่มเครื่องจักรกล: " & mAgrd.data(mCurrentIndex, COL.EQ_TYPE_CODE) & "-" & mAgrd.data(mCurrentIndex, COL.RENT_GROUP_CODE) & "[" & mAgrd.data(mCurrentIndex, COL.RENT_GROUP_NAME) & "]|;", pcol)
   .ForceExportData = True
  
   .TableBorder = tbColumns
   .DrawLine .MarginLeft, .currentY, .PageWidth - .MarginRight, .currentY
   pCurY = mvsp.currentY
   
   .FontSize = 10
   pformat = "^11|^5|^7|^6|^7|^7|^6|^7|^8|^7|^6|^7|^6|^5|^5|^5|^6|^6|^7|^6|^7|^6;"
   pData = "ศูนย์เครื่องจักรกล|จำ|งานตาม|งานของ|ฉุกเฉิน /|งานอื่น ๆ|งาน|อุปสรรค|ชำรุด/|รองาน|รอสนับ|ความผิด|รอ|%|%|%|%|%|%|%|เวลา|UTILIZ"
   Call .AddExportCol("รหัส-กลุ่ม|")
   Call .AddTable(pformat, "", pData, pcol)
   
   pData = "|นวน|หน้าที่|ผู้ให้|สาธารณะ|ของกรมฯ|นอก|ธรรมชาติ|บริการ|ระหว่าง|สนุน|ของผู้|เช่าใช้|ใช้งาน|อุป|จอด|รองาน|รอสนับ|ความผิด|รอ|มาตรฐาน|ATION"
   Call .AddExportCol("เครื่องจักรกล|")
   Call .AddTable(pformat, "", pData, pcol)
      
   pData = "|(คัน)|ปกติ W|เช่า M|C|V|กรมฯ O|F|หล่อลื่น R|เช่า S|งาน N|ให้เช่า U|Y||สรรค|เสีย|ระหว่างเช่า|สนุนงาน|ของผู้ให้เช่า|เช่าใช้|ต่อปี|(%)"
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
   Call mAgrd.init(COL.COL_COUNT)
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
Dim oldTbBorder As Integer
Dim bFontBold As Boolean
oldTbBorder = mvsp.TableBorder
bFontBold = mvsp.FontBold
   
   mvsp.CancelPrintFile = mvsp.SaveFile And IIf(mvsp.CurrentPage > 1, True, False)
   mvsp.FontBold = False
   
   Dim pcol() As Long
   
   If mYEAR_FROM & Format$(mMONTH_FROM, "00") <> mYEAR_TO & Format$(mMONTH_TO, "00") Then
      Call PrintHeaderGlobal(mvsp, REPORT_NAME, gCurrBudgetEquipDesc & " ปีงบประมาณ " & mBUDGET_YEAR & " (" & LongMonthTH(mMONTH_FROM) & " " & mYEAR_FROM & "-" & LongMonthTH(mMONTH_TO) & " " & mYEAR_TO & ")", GetServerUserDate(True), , , "<10|^60|>10;", C_REPORT_HEADER_FORMAT_LINE1)
   Else
      Call PrintHeaderGlobal(mvsp, REPORT_NAME, gCurrBudgetEquipDesc & " ปีงบประมาณ " & mBUDGET_YEAR & " (" & LongMonthTH(mMONTH_FROM) & " " & mYEAR_FROM & ")", GetServerUserDate(True), , , "<10|^60|>10;", C_REPORT_HEADER_FORMAT_LINE1)
   End If
   
   mvsp.TableBorder = tbNone
   Call mvsp.AddTable_MAdj("100|;", mReportCondition & "|;", pcol, "")
   mvsp.TableBorder = tbAll
   
   Call PrintHeaderTable
   
   mvsp.CancelPrintFile = False
   mvsp.TableBorder = oldTbBorder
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

Private Function E2_RepEMSR207() As Boolean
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

Dim blnHaveData As Boolean

   E2_RepEMSR207 = False
   pSASDIN = gSASc.SASDAlloc

   mReportCondition = "เงื่อนไข : " 'ปีงบประมาณ " & mBUDGET_YEAR
   
   With frmEMSS225
      
'      If .cboMonth(6).Text <> "" And .cboMonth(7).Text <> "" And .cboMonth(6).Text <> .cboMonth(7).Text Then
'         mReportCondition = mReportCondition & " ,เดือน จาก " & .cboMonth(6).Text & " ปี " & .txtYear(10).Text
'         mReportCondition = mReportCondition & " ถึง " & .cboMonth(7).Text & " ปี " & .txtYear(11).Text
'      ElseIf .cboMonth(6).Text <> "" Then
'         mReportCondition = mReportCondition & " ,เดือน " & .cboMonth(6).Text & " ปี " & .txtYear(10).Text
'      End If
            
      If .txtEqTypeCode(4).Text <> "" And .txtEqTypeCode(5).Text <> "" And .txtEqTypeCode(4).Text <> .txtEqTypeCode(5).Text Then
         blnHaveData = True
         mReportCondition = mReportCondition & "รหัสเครื่องจักรกล จาก " & .txtEqTypeCode(4).Text & " "
         mReportCondition = mReportCondition & " " & .txtEqTypeName(4).Text & " ถึง "
         mReportCondition = mReportCondition & .txtEqTypeCode(5).Text & " " & .txtEqTypeName(5).Text
      ElseIf .txtEqTypeCode(4).Text <> "" Then
         blnHaveData = True
         mReportCondition = mReportCondition & "รหัสเครื่องจักรกล " & .txtEqTypeCode(4).Text & " "
         mReportCondition = mReportCondition & " " & .txtEqTypeName(4).Text
      End If
      
      
      If .txtEqGroupCode(4).Text <> "" And .txtEqGroupCode(5).Text <> "" And .txtEqGroupCode(4).Text <> .txtEqGroupCode(5).Text Then
         mReportCondition = mReportCondition & IIf(blnHaveData, ", ", "") & "กลุ่มเครื่องจักรกล จาก " & .txtEqGroupCode(5).Text & " "
         mReportCondition = mReportCondition & " " & .txtEqGroupName(5).Text & " ถึง "
         mReportCondition = mReportCondition & .txtEqGroupCode(4).Text & " " & .txtEqGroupName(4).Text
      ElseIf .txtEqGroupCode(5).Text <> "" Then
         mReportCondition = mReportCondition & IIf(blnHaveData, ", ", "") & "กลุ่มเครื่องจักรกล " & .txtEqGroupCode(5).Text & " "
         mReportCondition = mReportCondition & " " & .txtEqGroupName(5).Text
      End If
      
   End With
   
   If Not SASDClear(gSASc, pSASDIN) Then GoTo BEFORE_EXIT
   'input Data
   If Not SASDAddVar(gSASc, pSASDIN, "BUDGET_YEAR", mBUDGET_YEAR) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASDIN, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   
   If Len(Trim$(mEQ_TYPE_CODE_FROM)) > 0 Then
      If Not SASDAddVar(gSASc, pSASDIN, "EQ_TYPE_CODE_FR", mEQ_TYPE_CODE_FROM) Then GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(mEQ_TYPE_CODE_TO)) > 0 Then
      If Not SASDAddVar(gSASc, pSASDIN, "EQ_TYPE_CODE_TO", mEQ_TYPE_CODE_TO) Then GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(mRENT_GROUP_CODE_FR)) > 0 Then
      If Not SASDAddVar(gSASc, pSASDIN, "RENT_GROUP_CODE_FR", mRENT_GROUP_CODE_FR) Then GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(mRENT_GROUP_CODE_TO)) > 0 Then
      If Not SASDAddVar(gSASc, pSASDIN, "RENT_GROUP_CODE_TO", mRENT_GROUP_CODE_TO) Then GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, pSASDIN, "YEAR_MONTH_FR", mYEAR_FROM & Format$(mMONTH_FROM, "00")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASDIN, "YEAR_MONTH_TO", mYEAR_TO & Format$(mMONTH_TO, "00")) Then GoTo BEFORE_EXIT

   If Not CallService(gSASc, "E2_RepEMSR207", pSASDIN, pSASDOUT, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   sData = gSASc.SASDGetValue(pSASDOUT, "RET_CODE")
   pMsg = gSASc.SASDGetValue(pSASDOUT, "RET_MSG")
   If Not SASDShow_Return_Get(gSASc, pSASDOUT) Then GoTo BEFORE_EXIT
   sRow = val(gSASc.SASDGetValue(pSASDOUT, "ROW_COUNT"))
   
   ReDim pData(COL.COL_COUNT - 1) As String

   Dim cls As clsPipeData
   Set cls = New clsPipeData

   If Not cls.init(gSASc, Enum_PipeType.ColumnPipe, sRow, COL.COL_COUNT, pSASDOUT) Then
      GoTo BEFORE_EXIT
   End If

   Call cls.SetValue(COL.EQ_TYPE_CODE, "EQ_TYPE_CODE")
   Call cls.SetValue(COL.RENT_GROUP_CODE, "RENT_GROUP_CODE")
   Call cls.SetValue(COL.RENT_GROUP_NAME, "RENT_GROUP_NAME")
   Call cls.SetValue(COL.OWN_ORG_ID, "OWN_ORG_ID")
   Call cls.SetValue(COL.ORG_FULLCODE, "ORG_FULLCODE")
   Call cls.SetValue(COL.ORG_NAME, "ORG_NAME")
   Call cls.SetValue(COL.COUNT_DOH, "COUNT_DOH")
   Call cls.SetValue(COL.STD_TIME, "STD_TIME")
   Call cls.SetValue(COL.TOT_W, "TOT_W")
   Call cls.SetValue(COL.TOT_M, "TOT_M")
   Call cls.SetValue(COL.TOT_C, "TOT_C")
   Call cls.SetValue(COL.TOT_V, "TOT_V")
   Call cls.SetValue(COL.TOT_O, "TOT_O")
   Call cls.SetValue(COL.TOT_F, "TOT_F")
   Call cls.SetValue(COL.TOT_R, "TOT_R")
   Call cls.SetValue(COL.TOT_S, "TOT_S")
   Call cls.SetValue(COL.TOT_N, "TOT_N")
   Call cls.SetValue(COL.TOT_U, "TOT_U")
   Call cls.SetValue(COL.TOT_Y, "TOT_Y")
   Call cls.SetValue(COL.UTILIZATION, "UTILIZATION")
   Call cls.SetValue(COL.UTILIZATION_STD_DAY, "UTILIZATION_STD_DAY")
   
   mAgrd.Clear
   
   For i = 0 To sRow - 1
      ReDim pData(COL.COL_COUNT - 1) As String
      
      pData(COL.EQ_TYPE_CODE) = cls.GetValue(COL.EQ_TYPE_CODE)
      pData(COL.RENT_GROUP_CODE) = cls.GetValue(COL.RENT_GROUP_CODE)
      pData(COL.RENT_GROUP_NAME) = cls.GetValue(COL.RENT_GROUP_NAME)
      pData(COL.OWN_ORG_ID) = cls.GetValue(COL.OWN_ORG_ID)
      pData(COL.ORG_FULLCODE) = cls.GetValue(COL.ORG_FULLCODE)
      pData(COL.ORG_NAME) = cls.GetValue(COL.ORG_NAME)
      pData(COL.COUNT_DOH) = cls.GetValue(COL.COUNT_DOH)
      pData(COL.STD_TIME) = cls.GetValue(COL.STD_TIME)
      pData(COL.TOT_W) = cls.GetValue(COL.TOT_W)
      pData(COL.TOT_M) = cls.GetValue(COL.TOT_M)
      pData(COL.TOT_C) = cls.GetValue(COL.TOT_C)
      pData(COL.TOT_V) = cls.GetValue(COL.TOT_V)
      pData(COL.TOT_O) = cls.GetValue(COL.TOT_O)
      pData(COL.TOT_F) = cls.GetValue(COL.TOT_F)
      pData(COL.TOT_R) = cls.GetValue(COL.TOT_R)
      pData(COL.TOT_S) = cls.GetValue(COL.TOT_S)
      pData(COL.TOT_N) = cls.GetValue(COL.TOT_N)
      pData(COL.TOT_U) = cls.GetValue(COL.TOT_U)
      pData(COL.TOT_Y) = cls.GetValue(COL.TOT_Y)
      pData(COL.UTILIZATION) = cls.GetValue(COL.UTILIZATION)
      pData(COL.UTILIZATION_STD_DAY) = cls.GetValue(COL.UTILIZATION_STD_DAY)
      
      pData(COL.TOTAL_HOUR) = val(pData(COL.TOT_W)) + _
                                  val(pData(COL.TOT_M)) + _
                                  val(pData(COL.TOT_C)) + _
                                  val(pData(COL.TOT_V)) + _
                                  val(pData(COL.TOT_O)) + _
                                  val(pData(COL.TOT_F)) + _
                                  val(pData(COL.TOT_R)) + _
                                  val(pData(COL.TOT_S)) + _
                                  val(pData(COL.TOT_N)) + _
                                  val(pData(COL.TOT_U)) + _
                                  val(pData(COL.TOT_Y))
                                     
      If val(pData(COL.TOTAL_HOUR)) > 0 Then
         pData(COL.PERCENT_F) = Math.Round((val(pData(COL.TOT_F)) * 100) / val(pData(COL.TOTAL_HOUR)), 2)
         pData(COL.PERCENT_R) = Math.Round((val(pData(COL.TOT_R)) * 100) / val(pData(COL.TOTAL_HOUR)), 2)
         pData(COL.PERCENT_S) = Math.Round((val(pData(COL.TOT_S)) * 100) / val(pData(COL.TOTAL_HOUR)), 2)
         pData(COL.PERCENT_N) = Math.Round((val(pData(COL.TOT_N)) * 100) / val(pData(COL.TOTAL_HOUR)), 2)
         pData(COL.PERCENT_U) = Math.Round((val(pData(COL.TOT_U)) * 100) / val(pData(COL.TOTAL_HOUR)), 2)
         pData(COL.PERCENT_Y) = Math.Round((val(pData(COL.TOT_Y)) * 100) / val(pData(COL.TOTAL_HOUR)), 2)
         
      Else
         pData(COL.PERCENT_F) = "0"
         pData(COL.PERCENT_R) = "0"
         pData(COL.PERCENT_S) = "0"
         pData(COL.PERCENT_N) = "0"
         pData(COL.PERCENT_U) = "0"
         pData(COL.PERCENT_Y) = "0"
      End If
      
      pData(COL.PERCENT_W) = 100 - val(pData(COL.PERCENT_F)) - _
                              val(pData(COL.PERCENT_R)) - _
                              val(pData(COL.PERCENT_S)) - _
                              val(pData(COL.PERCENT_N)) - _
                              val(pData(COL.PERCENT_U)) - _
                              val(pData(COL.PERCENT_Y))
                              
      Call mAgrd.Add(pData())
   Next i
   
   E2_RepEMSR207 = True
   Call gSASc.SASDFree(pSASDIN)

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "E2_RepEMSR207")
   Err.Raise gErrhandler.LastErrNo, "E2_RepEMSR207", gErrhandler.LastErrMsg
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
   
   Dim sumUtiliza As Double
   Dim sumStdUtiliza As Double
   Dim totalStdUtiliza As Double
   Dim texHi As Double
   
   PrintReport = False
   Call E2_RepEMSR207
   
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
            If pOldDoh <> mAgrd.data(i, COL.EQ_TYPE_CODE) & "-" & mAgrd.data(i, COL.RENT_GROUP_CODE) Then
               mvsp.FontBold = True
               .TableBorder = tbNone
               
               .ForceExportData = False
               Call PrintSum(sumUtiliza, pDOHCount, pOldDoh, i)
               .ForceExportData = True
               
               'Call mVSP.AddTable("<15|<85;", "", "รวมเครื่องจักรกลรหัส-กลุ่ม " & pOldDoh & ":|" & Format$(pDOHCount, "#,##0" & " รายการ"), pCol())
               pOldDoh = mAgrd.data(i, COL.EQ_TYPE_CODE) & "-" & mAgrd.data(i, COL.RENT_GROUP_CODE)
               pDOHCount = 0
               sumUtiliza = 0
               pOldOrg = ""
               mvsp.NewPage
            End If
         Else
            pOldDoh = mAgrd.data(i, COL.EQ_TYPE_CODE) & "-" & mAgrd.data(i, COL.RENT_GROUP_CODE)
         End If
         
         pformat = "<11|>5|>7|>6|>7|>7|>6|>7|>8|>7|>6|>7|>6|>5|>5|>5|>6|>6|>7|>6|>7|>6;"
         
         pData = Format_Org(mAgrd.data(i, COL.ORG_FULLCODE), True) & " " & mAgrd(i, COL.ORG_NAME) & "|" & _
         modUtil.FormatNumberEx(mAgrd.data(i, COL.COUNT_DOH), 0, True, "-") & "|" & _
         modUtil.FormatNumberEx(mAgrd.data(i, COL.TOT_W), 0, True, "-") & "|" & _
         modUtil.FormatNumberEx(mAgrd.data(i, COL.TOT_M), 0, True, "-") & "|" & _
         modUtil.FormatNumberEx(mAgrd.data(i, COL.TOT_C), 0, True, "-") & "|" & _
         modUtil.FormatNumberEx(mAgrd.data(i, COL.TOT_V), 0, True, "-") & "|" & _
         modUtil.FormatNumberEx(mAgrd.data(i, COL.TOT_O), 0, True, "-") & "|" & _
         modUtil.FormatNumberEx(mAgrd.data(i, COL.TOT_F), 0, True, "-") & "|" & _
         modUtil.FormatNumberEx(mAgrd.data(i, COL.TOT_R), 0, True, "-") & "|" & _
         modUtil.FormatNumberEx(mAgrd.data(i, COL.TOT_S), 0, True, "-") & "|" & _
         modUtil.FormatNumberEx(mAgrd.data(i, COL.TOT_N), 0, True, "-") & "|" & _
         modUtil.FormatNumberEx(mAgrd.data(i, COL.TOT_U), 0, True, "-") & "|" & _
         modUtil.FormatNumberEx(mAgrd.data(i, COL.TOT_Y), 0, True, "-") & "|" & _
         modUtil.FormatNumberEx(mAgrd.data(i, COL.PERCENT_W), 2, True, "-") & "|" & _
         modUtil.FormatNumberEx(mAgrd.data(i, COL.PERCENT_F), 2, True, "-") & "|" & _
         modUtil.FormatNumberEx(mAgrd.data(i, COL.PERCENT_R), 2, True, "-") & "|" & _
         modUtil.FormatNumberEx(mAgrd.data(i, COL.PERCENT_S), 2, True, "-") & "|" & _
         modUtil.FormatNumberEx(mAgrd.data(i, COL.PERCENT_N), 2, True, "-") & "|" & _
         modUtil.FormatNumberEx(mAgrd.data(i, COL.PERCENT_U), 2, True, "-") & "|" & _
         modUtil.FormatNumberEx(mAgrd.data(i, COL.PERCENT_Y), 2, True, "-") & "|" & _
         mAgrd.data(i, COL.STD_TIME) & "|" & _
         modUtil.FormatNumberEx(mAgrd.data(i, COL.UTILIZATION), 2, True, "-") & ";"
         
         sumUtiliza = sumUtiliza + CDbl(UnFormat_Number(mAgrd.data(i, COL.UTILIZATION)))
         'sumStdUtiliza = sumStdUtiliza + mAgrd.data(i, C_UTILIZATION_STD_DAY)
         totalStdUtiliza = totalStdUtiliza + CDbl(UnFormat_Number(mAgrd.data(i, COL.UTILIZATION_STD_DAY)))
          sumStdUtiliza = 0
         pCurY = .currentY
         .TableBorder = tbBoxColumns
         mvsp.FontBold = False
         
         If i + 1 <= mAgrd.ItemCount And pOldDoh <> mAgrd.data(i + 1, COL.EQ_TYPE_CODE) & "-" & mAgrd.data(i + 1, COL.RENT_GROUP_CODE) Then
            texHi = 0
            Call CalTable(mvsp, pcol(), pformat, pData, texHi)
            Call ChkNewPage(texHi * 2)
         ElseIf i = mAgrd.ItemCount Then
            texHi = 0
            Call CalTable(mvsp, pcol(), pformat, pData, texHi)
            Call ChkNewPage(texHi * 3)
         End If
         
         Call .AddExportCol(mAgrd.data(mCurrentIndex, COL.EQ_TYPE_CODE) & "-" & mAgrd.data(mCurrentIndex, COL.RENT_GROUP_CODE) & "[" & mAgrd.data(mCurrentIndex, COL.RENT_GROUP_NAME) & "]")
         'Call .AddTable(pformat, "", pData, pcol(), , , , , , , True)
         Call .AddTable_MAdj(pformat, pData, pcol(), "0.9|0|0|0|0|0|0|0|0|0|0|0|0|0.8|0.8|0.8|0.8|0.8|0.8|0.8|0|0.8|;")
         flgsave_pr_Head = True
         pDOHCount = pDOHCount + 1
         pSumCount = pSumCount + 1
      Next i

      mvsp.FontBold = True
      
      .TableBorder = tbNone
'      Call mVSP.AddTable("<15|<85;", "", "รวมเครื่องจักรกลรหัส-กลุ่ม " & pOldDoh & ":|" & Format$(pDOHCount, "#,##0" & " รายการ"), pCol())
'      Call mVSP.AddTable("<15|<85;", "", "รวมเครื่องจักรกลทั้งหมด:" & "|" & Format$(pSumCount, "#,##0" & " รายการ"), pCol())
      
      .ForceExportData = False
      
      Call PrintSum(sumUtiliza, pDOHCount, pOldDoh, mAgrd.ItemCount)
      
      .ForceExportData = True
      
      If pSumCount > 0 Then
         Call mvsp.AddTable("<19|<15|>80|>5;", "", "รวมเครื่องจักรกลทั้งหมด:" & "|" & Format_Number(pSumCount, 0) & " รายการ|" & _
                         "โดยรวมทั้งหมด(%)|" & FormatNumberEx(sumStdUtiliza / pSumCount, , , "-") & ";", pcol())
      Else
         Call mvsp.AddTable("<19|<15|>80|>5;", "", "รวมเครื่องจักรกลทั้งหมด:|0 รายการ|โดยรวมทั้งหมด(%)|0;", pcol())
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
   'pformat = "<15|<15|>73|>5;"
   pformat = "<19|<15|>80|>5;"
   If count > 0 Then
      strPrint = "รวมเครื่องจักรกลรหัส-กลุ่ม " & pOldDoh & ":|" & Format_Number(count, 0) & " รายการ|" & _
             "เฉลี่ย " & pOldDoh & "(%)|" & FormatNumberEx(sumUtil / count, , , "-") & ";"
   Else
      strPrint = "รวมเครื่องจักรกลรหัส-กลุ่ม :|0 รายการ|เฉลี่ย (%)|0;"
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


