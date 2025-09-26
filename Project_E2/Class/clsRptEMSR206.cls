VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSR206"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME As String = "clsRptEMSR206"
Private Const C_REPORT_NO As String = "EMSR206"
Private WithEvents mvsp  As SVSP
Attribute mvsp.VB_VarHelpID = -1
Private mAgrd As CgrdArray
Private mReportCondition As String

'##### Return column from Service #####'
Private Const C_DOH_ID = 0
Private Const C_DOH_NO = 1
Private Const C_EQ_TYPE_CODE = 2
Private Const C_RENT_GROUP_CODE = 3
Private Const C_RENT_GROUP_NAME = 4
Private Const C_EQ_TYPE_NAME = 5
Private Const C_STD_TIME = 6
Private Const C_ORG_ID = 7
Private Const C_ORG_CODE = 8
Private Const C_ORG_NAME = 9
Private Const C_DISPOSAL_STATUS = 10
Private Const C_TOTAL_W = 11
Private Const C_TOTAL_M = 12
Private Const C_TOTAL_C = 13
Private Const C_TOTAL_V = 14
Private Const C_TOTAL_O = 15
Private Const C_TOTAL_F = 16
Private Const C_TOTAL_R = 17
Private Const C_TOTAL_S = 18
Private Const C_TOTAL_N = 19
Private Const C_TOTAL_U = 20
Private Const C_UTILIZATION = 21

'##### Additional column (use/calculate in VB) #####'
Private Const C_TOTAL_HOUR = 22
Private Const C_PERCENT_F = 23
Private Const C_PERCENT_R = 24
Private Const C_PERCENT_S = 25
Private Const C_PERCENT_N = 26
Private Const C_PERCENT_U = 27
Private Const C_PERCENT_W = 28
Private Const C_UTILIZATION_STD_DAY = 29
Private Const C_TOTAL_Y = 30
Private Const C_PERCENT_Y = 31
Private Const C_COLUMN_COUNT = 32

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
          
      .FontSize = 10
      .TableBorder = tbNone
      
      .ForceExportData = False
      Call .AddTable("<100;", "", "รหัส-กลุ่มเครื่องจักรกล: " & mAgrd.data(mCurrentIndex, C_EQ_TYPE_CODE) & "-" & mAgrd.data(mCurrentIndex, C_RENT_GROUP_CODE) & "[" & mAgrd.data(mCurrentIndex, C_RENT_GROUP_NAME) & "]|;", pcol)
      .ForceExportData = True
      
      .TableBorder = tbColumns
      .DrawLine .MarginLeft, .currentY, .PageWidth - .MarginRight, .currentY
      pCurY = mvsp.currentY
      
      .FontSize = 10
      pformat = "^8|^6|^5|^6|^6|^5|^6|^7|^6|^5|^6|^6|^5|^5|^5|^5|^5|^6|^6|^6|^5;"
      
      pData = "รหัสหมายเลข|งานตาม|งานของ|ฉุกเฉิน /|งานอื่น ๆ|งาน|อุปสรรค|ชำรุด/|รองาน|รอสนับ|ความผิด|รอ|%|%|%|%|%|%|%|เวลา|UTILIZ"
      Call .AddExportCol("รหัส-กลุ่ม|")
      Call .AddTable(pformat, "", pData, pcol)
      
      pData = "กรม|หน้าที่|ผู้ให้|สาธารณะ|ของกรมฯ|นอก|ธรรมชาติ|บริการ|ระหว่าง|สนุน|ของผู้|เช่าใช้|ใช้งาน|อุป|จอด|รองาน|รอสนับ|ความผิด|รอ|มาตรฐาน|ATION"
      Call .AddExportCol("เครื่องจักรกล|")
      Call .AddTable(pformat, "", pData, pcol)
      
      pData = "|ปกติ W|เช่า M|C|V|กรมฯ O|F|หล่อลื่น R|เช่า S|งาน N|ให้เช่า U|Y||สรรค|เสีย|ระหว่างเช่า|สนุนงาน|ของผู้ให้เช่า|เช่าใช้|ต่อปี|(%)"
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
   Call mAgrd.init(C_COLUMN_COUNT)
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

   mvsp.FontBold = False
   mvsp.CancelPrintFile = mvsp.SaveFile And IIf(mvsp.CurrentPage > 1, True, False)
   
   Dim pcol() As Long
   
   If mYEAR_FROM & Format$(mMONTH_FROM, "00") <> mYEAR_TO & Format$(mMONTH_TO, "00") Then
      Call PrintHeaderGlobal(mvsp, REPORT_NAME, gCurrBudgetEquipDesc & " ปีงบประมาณ " & mBUDGET_YEAR & " (" & LongMonthTH(mMONTH_FROM) & " " & mYEAR_FROM & "-" & LongMonthTH(mMONTH_TO) & " " & mYEAR_TO & ")", GetServerUserDate(True), , , "<10|^80|>10;", "<20|^60|>20;")
   Else
      Call PrintHeaderGlobal(mvsp, REPORT_NAME, gCurrBudgetEquipDesc & " ปีงบประมาณ " & mBUDGET_YEAR & " (" & LongMonthTH(mMONTH_FROM) & " " & mYEAR_FROM & ")", GetServerUserDate(True), , , "<10|^80|>10;", "<20|^60|>20;")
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

Private Function GetData() As Boolean
On Error GoTo ErrHandle
   GetData = False
   
   Dim pSASDIN As Long
   Dim pSASDOUT As Long
   Dim sData As String
   Dim sOutput As String
   Dim i As Long
   Dim pData() As String
   Dim pMsg As String
   Dim pOldOrg As Long
   Dim pOrgCount As Long
   Dim pNumMonth As Long
   Dim lngRowCount As Long
   Dim lngColCount As Long
   
   Dim blnHaveData As Boolean
   
   pSASDIN = gSASc.SASDAlloc

   If Not SASDClear(gSASc, pSASDIN) Then GoTo BEFORE_EXIT
   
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
   
   '##### input Data #####'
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

   If Not CallService(gSASc, "E2_RepEMSR206", pSASDIN, pSASDOUT, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT


   '##### Check Data #####'
   sData = gSASc.SASDGetValue(pSASDOUT, "RET_CODE")
   pMsg = gSASc.SASDGetValue(pSASDOUT, "RET_MSG")
   If Not SASDShow_Return_Get(gSASc, pSASDOUT) Then GoTo BEFORE_EXIT
   
   lngRowCount = val(SASDGetValue(gSASc, pSASDOUT, "ROW_COUNT"))
   lngColCount = val(SASDGetValue(gSASc, pSASDOUT, "COL_COUNT"))
   ReDim pData(C_COLUMN_COUNT - 1) As String

   Dim cls As clsPipeData
   Set cls = New clsPipeData

   If Not cls.init(gSASc, Enum_PipeType.ColumnPipe, lngRowCount, C_COLUMN_COUNT, pSASDOUT) Then
      GoTo BEFORE_EXIT
   End If

   Call cls.SetValue(C_DOH_ID, "DOH_ID")
   Call cls.SetValue(C_DOH_NO, "DOH_NO")
   Call cls.SetValue(C_EQ_TYPE_CODE, "EQ_TYPE_CODE")
   Call cls.SetValue(C_EQ_TYPE_NAME, "EQ_TYPE_NAME")
   Call cls.SetValue(C_RENT_GROUP_CODE, "RENT_GROUP_CODE")
   Call cls.SetValue(C_RENT_GROUP_NAME, "RENT_GROUP_NAME")
   Call cls.SetValue(C_STD_TIME, "STD_TIME")
   Call cls.SetValue(C_ORG_ID, "OWNER_ORG_ID")
   Call cls.SetValue(C_ORG_CODE, "ORG_FULLCODE")
   Call cls.SetValue(C_ORG_NAME, "ORG_NAME")
   Call cls.SetValue(C_DISPOSAL_STATUS, "DISPOSAL_STATUS")
   Call cls.SetValue(C_TOTAL_W, "TOT_W")
   Call cls.SetValue(C_TOTAL_M, "TOT_M")
   Call cls.SetValue(C_TOTAL_C, "TOT_C")
   Call cls.SetValue(C_TOTAL_V, "TOT_V")
   Call cls.SetValue(C_TOTAL_O, "TOT_O")
   Call cls.SetValue(C_TOTAL_F, "TOT_F")
   Call cls.SetValue(C_TOTAL_R, "TOT_R")
   Call cls.SetValue(C_TOTAL_S, "TOT_S")
   Call cls.SetValue(C_TOTAL_N, "TOT_N")
   Call cls.SetValue(C_TOTAL_U, "TOT_U")
   Call cls.SetValue(C_TOTAL_Y, "TOT_Y")
   Call cls.SetValue(C_UTILIZATION, "UTILIZATION")
   Call cls.SetValue(C_UTILIZATION_STD_DAY, "UTILIZATION_STD_DAY")

   mAgrd.Clear
   For i = 0 To lngRowCount - 1
      ReDim pData(C_COLUMN_COUNT - 1) As String

      pData(C_DOH_ID) = cls.GetValue(C_DOH_ID)
      pData(C_DOH_NO) = cls.GetValue(C_DOH_NO)
      pData(C_EQ_TYPE_CODE) = cls.GetValue(C_EQ_TYPE_CODE)
      pData(C_EQ_TYPE_NAME) = cls.GetValue(C_EQ_TYPE_NAME)
      pData(C_RENT_GROUP_CODE) = cls.GetValue(C_RENT_GROUP_CODE)
      pData(C_RENT_GROUP_NAME) = cls.GetValue(C_RENT_GROUP_NAME)
      pData(C_STD_TIME) = cls.GetValue(C_STD_TIME)
      pData(C_ORG_ID) = cls.GetValue(C_ORG_ID)
      pData(C_ORG_CODE) = cls.GetValue(C_ORG_CODE)
      pData(C_ORG_NAME) = cls.GetValue(C_ORG_NAME)
      pData(C_DISPOSAL_STATUS) = cls.GetValue(C_DISPOSAL_STATUS)
      pData(C_TOTAL_W) = cls.GetValue(C_TOTAL_W)
      pData(C_TOTAL_M) = cls.GetValue(C_TOTAL_M)
      pData(C_TOTAL_C) = cls.GetValue(C_TOTAL_C)
      pData(C_TOTAL_V) = cls.GetValue(C_TOTAL_V)
      pData(C_TOTAL_O) = cls.GetValue(C_TOTAL_O)
      pData(C_TOTAL_F) = cls.GetValue(C_TOTAL_F)
      pData(C_TOTAL_R) = cls.GetValue(C_TOTAL_R)
      pData(C_TOTAL_S) = cls.GetValue(C_TOTAL_S)
      pData(C_TOTAL_N) = cls.GetValue(C_TOTAL_N)
      pData(C_TOTAL_U) = cls.GetValue(C_TOTAL_U)
      pData(C_TOTAL_Y) = cls.GetValue(C_TOTAL_Y)
      pData(C_UTILIZATION) = cls.GetValue(C_UTILIZATION)
      pData(C_UTILIZATION_STD_DAY) = cls.GetValue(C_UTILIZATION_STD_DAY)

      pData(C_TOTAL_HOUR) = val(pData(C_TOTAL_W)) + _
                                     val(pData(C_TOTAL_M)) + _
                                     val(pData(C_TOTAL_C)) + _
                                     val(pData(C_TOTAL_V)) + _
                                     val(pData(C_TOTAL_O)) + _
                                     val(pData(C_TOTAL_F)) + _
                                     val(pData(C_TOTAL_R)) + _
                                     val(pData(C_TOTAL_S)) + _
                                     val(pData(C_TOTAL_N)) + _
                                     val(pData(C_TOTAL_U)) + _
                                     val(pData(C_TOTAL_Y))

      If val(pData(C_TOTAL_HOUR)) > 0 Then
         pData(C_PERCENT_F) = Math.Round((val(pData(C_TOTAL_F)) * 100) / val(pData(C_TOTAL_HOUR)), 2)
         pData(C_PERCENT_R) = Math.Round((val(pData(C_TOTAL_R)) * 100) / val(pData(C_TOTAL_HOUR)), 2)
         pData(C_PERCENT_S) = Math.Round((val(pData(C_TOTAL_S)) * 100) / val(pData(C_TOTAL_HOUR)), 2)
         pData(C_PERCENT_N) = Math.Round((val(pData(C_TOTAL_N)) * 100) / val(pData(C_TOTAL_HOUR)), 2)
         pData(C_PERCENT_U) = Math.Round((val(pData(C_TOTAL_U)) * 100) / val(pData(C_TOTAL_HOUR)), 2)
         pData(C_PERCENT_Y) = Math.Round((val(pData(C_TOTAL_Y)) * 100) / val(pData(C_TOTAL_HOUR)), 2)
      Else
         pData(C_PERCENT_F) = "0"
         pData(C_PERCENT_R) = "0"
         pData(C_PERCENT_S) = "0"
         pData(C_PERCENT_N) = "0"
         pData(C_PERCENT_U) = "0"
         pData(C_PERCENT_Y) = "0"
      End If
      
      pData(C_PERCENT_W) = 100 - val(pData(C_PERCENT_F)) - _
                                 val(pData(C_PERCENT_R)) - _
                                 val(pData(C_PERCENT_S)) - _
                                 val(pData(C_PERCENT_N)) - _
                                 val(pData(C_PERCENT_U)) - _
                                 val(pData(C_PERCENT_Y))

      Call mAgrd.Add(pData())
   Next i
   
   GetData = True
   Call gSASc.SASDFree(pSASDIN)

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   Err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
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

Private Sub PrintSum(sumUtil As Double, count As Long, pOldDoh As String, row As Long)
On Error GoTo ErrHandle
Dim strPrint As String
Dim pformat  As String
Dim tmpY As Double
Dim pcol() As Long
Dim texHi As Double
   'pformat = "<15|<15|>73|>5;"
   pformat = "<19|<15|>80|>5;"
   
   If count = 0 Then
      strPrint = "รวมเครื่องจักรกลรหัส-กลุ่ม " & pOldDoh & ":|0 รายการ|เฉลี่ย (%)|0;"
   Else
    'strPrint = "รวมเครื่องจักรกลรหัส-กลุ่ม " & pOldDoh & ":|" & Format_Number(count, 0) & " รายการ|" & _
    '           "เฉลี่ย" & pOldDoh & "(%)|" & FormatNumberEx(sumUtil / count) & ";"
    strPrint = "รวมเครื่องจักรกลรหัส-กลุ่ม " & pOldDoh & ":|" & Format_Number(count, 0) & " รายการ|" & _
               "เฉลี่ย" & pOldDoh & "(%)|" & FormatNumberEx(sumUtil / count, , , "-") & ";"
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
   Call GetData
   
   sumUtiliza = 0: totalStdUtiliza = 0: sumStdUtiliza = 0
   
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
            If pOldDoh <> mAgrd.data(i, C_EQ_TYPE_CODE) & "-" & mAgrd.data(i, C_RENT_GROUP_CODE) Then
               mvsp.FontBold = True
               
               .ForceExportData = False
               Call PrintSum(sumUtiliza, pDOHCount, pOldDoh, i)
               .ForceExportData = True
               
               pOldDoh = mAgrd.data(i, C_EQ_TYPE_CODE) & "-" & mAgrd.data(i, C_RENT_GROUP_CODE)
               pDOHCount = 0
               sumUtiliza = 0
               pOldOrg = ""
               mvsp.NewPage
            End If
         Else
            pOldDoh = mAgrd.data(i, C_EQ_TYPE_CODE) & "-" & mAgrd.data(i, C_RENT_GROUP_CODE)
         End If
         
         If pOldOrg <> mAgrd.data(i, C_ORG_CODE) Then
            pOldOrg = mAgrd.data(i, C_ORG_CODE)
            .TableBorder = tbNone
            mvsp.FontBold = False
            pCurY = .currentY
            
            .ForceExportData = False
            Call mvsp.AddTable("<100;", "", "ศูนย์เครื่องจักรกล: " & Format_Org(mAgrd.data(i, C_ORG_CODE)) & "[" & mAgrd.data(i, C_ORG_NAME) & "]", pcol())
            .ForceExportData = True
         End If
         
         'pformat = "^8|>6|>5|>6|>6|>5|>6|>7|>6|>5|>6|>5|>5|>5|>5|>5|>6|>6|>5;"
         pformat = "^8|>6|>5|>6|>6|>5|>6|>7|>6|>5|>6|>6|>5|>5|>5|>5|>5|>6|>6|>6|>5;"
         pData = Format_Machine(mAgrd.data(i, C_DOH_NO)) & "|" & _
         modUtil.FormatNumberEx(mAgrd.data(i, C_TOTAL_W), 0, True, "-") & "|" & _
         modUtil.FormatNumberEx(mAgrd.data(i, C_TOTAL_M), 0, True, "-") & "|" & _
         modUtil.FormatNumberEx(mAgrd.data(i, C_TOTAL_C), 0, True, "-") & "|" & _
         modUtil.FormatNumberEx(mAgrd.data(i, C_TOTAL_V), 0, True, "-") & "|" & _
         modUtil.FormatNumberEx(mAgrd.data(i, C_TOTAL_O), 0, True, "-") & "|" & _
         modUtil.FormatNumberEx(mAgrd.data(i, C_TOTAL_F), 0, True, "-") & "|" & _
         modUtil.FormatNumberEx(mAgrd.data(i, C_TOTAL_R), 0, True, "-") & "|" & _
         modUtil.FormatNumberEx(mAgrd.data(i, C_TOTAL_S), 0, True, "-") & "|" & _
         modUtil.FormatNumberEx(mAgrd.data(i, C_TOTAL_N), 0, True, "-") & "|" & _
         modUtil.FormatNumberEx(mAgrd.data(i, C_TOTAL_U), 0, True, "-") & "|" & _
         modUtil.FormatNumberEx(mAgrd.data(i, C_TOTAL_Y), 0, True, "-") & "|" & _
         modUtil.FormatNumberEx(mAgrd.data(i, C_PERCENT_W), 2, True, "-") & "|" & _
         modUtil.FormatNumberEx(mAgrd.data(i, C_PERCENT_F), 2, True, "-") & "|" & _
         modUtil.FormatNumberEx(mAgrd.data(i, C_PERCENT_R), 2, True, "-") & "|" & _
         modUtil.FormatNumberEx(mAgrd.data(i, C_PERCENT_S), 2, True, "-") & "|" & _
         modUtil.FormatNumberEx(mAgrd.data(i, C_PERCENT_N), 2, True, "-") & "|" & _
         modUtil.FormatNumberEx(mAgrd.data(i, C_PERCENT_U), 2, True, "-") & "|" & _
         modUtil.FormatNumberEx(mAgrd.data(i, C_PERCENT_Y), 2, True, "-") & "|" & _
         mAgrd.data(i, C_STD_TIME) & "|" & _
         modUtil.FormatNumberEx(mAgrd.data(i, C_UTILIZATION), 2, True, "-") & ";"
         sumUtiliza = sumUtiliza + mAgrd.data(i, C_UTILIZATION)
         'sumStdUtiliza = sumStdUtiliza + mAgrd.data(i, C_UTILIZATION_STD_DAY)
         totalStdUtiliza = totalStdUtiliza + CDbl(UnFormat_Number(mAgrd.data(i, C_UTILIZATION_STD_DAY)))
          sumStdUtiliza = 0
         pCurY = .currentY
         .TableBorder = tbBoxColumns
         mvsp.FontBold = False
         
         If i + 1 <= mAgrd.ItemCount And pOldDoh <> mAgrd.data(i + 1, C_EQ_TYPE_CODE) & "-" & mAgrd.data(i + 1, C_RENT_GROUP_CODE) Then
            texHi = 0
            Call CalTable(mvsp, pcol(), pformat, pData, texHi)
            Call ChkNewPage(texHi * 2)
         ElseIf i = mAgrd.ItemCount Then
            texHi = 0
            Call CalTable(mvsp, pcol(), pformat, pData, texHi)
            Call ChkNewPage(texHi * 3)
         End If
         
         Call mvsp.AddExportCol(mAgrd.data(mCurrentIndex, C_EQ_TYPE_CODE) & "-" & mAgrd.data(mCurrentIndex, C_RENT_GROUP_CODE) & "[" & mAgrd.data(mCurrentIndex, C_RENT_GROUP_NAME) & "]")
         'Call mvsp.AddTable(pformat, "", pData, pcol())
         Call .AddTable_MAdj(pformat, pData, pcol(), "0|0|0|0|0|0|0|0|0|0|0|0|0.8|0.8|0.8|0.8|0.8|0.8|0.8|0|0.8|;")
         flgsave_pr_Head = True
         pDOHCount = pDOHCount + 1
         pSumCount = pSumCount + 1
      Next i
   
      mvsp.FontBold = True
      
      .TableBorder = tbNone
      
      .ForceExportData = False
      
      Call PrintSum(sumUtiliza, pDOHCount, pOldDoh, mAgrd.ItemCount)
      If pSumCount > 0 Then
         Call mvsp.AddTable("<19|<15|>80|>5;", "", "รวมเครื่องจักรกลทั้งหมด:" & "|" & Format_Number(pSumCount, 0) & " รายการ|" & _
                         "โดยรวมทั้งหมด(%)|" & FormatNumberEx(sumStdUtiliza / pSumCount, , , "-") & ";", pcol())
      Else
         Call mvsp.AddTable("<19|<15|>80|>5;", "", "รวมเครื่องจักรกลทั้งหมด:|0 รายการ|โดยรวมทั้งหมด(%)|0;", pcol())
      End If
      
      .ForceExportData = True
      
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

