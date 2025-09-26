VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSR205"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME As String = "clsRptEMSR205"
Private Const C_REPORT_NO As String = "EMSR205"
Private WithEvents mVSP  As SVSP
Attribute mVSP.VB_VarHelpID = -1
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
      .FontSize = 9
      
      .ForceExportData = False
      Call .AddTable("<100|;", "", "ศูนย์เครื่องจักรกล: " & modUtil.Format_OrgAddress(mAgrd.data(mCurrentIndex, C_ORG_CODE)) & " [" & mAgrd.data(mCurrentIndex, C_ORG_NAME) & "]|;", pcol)
      .ForceExportData = True
        
        
      .TableBorder = tbColumns
      .DrawLine .MarginLeft, .currentY, .PageWidth - .MarginRight, .currentY
      pCurY = mVSP.currentY
      
      .FontSize = 9
      
      pformat = "^8|^6|^5|^6|^6|^5|^6|^7|^6|^5|^6|^6|^5|^5|^5|^5|^5|^6|^5|^6|^5;"
      
      pData = "รหัสหมายเลข|งานตาม|งานของ|ฉุกเฉิน /|งานอื่น ๆ|งาน|อุปสรรค|ชำรุด/บริการ|รองาน|รอสนับ|ความผิด|รอ|%|%|%|%|%|%|%|เวลา|UTILIZ"
      Call .AddExportCol("ศูนย์")
      Call .AddTable(pformat, "", pData, pcol)
      
      pData = "กรม|หน้าที่ปกติ|ผู้ให้เช่า|สาธารณะ|ของกรมฯ|นอก|ธรรมชาติ|หล่อลื่น|ระหว่าง|สนุน|ของผู้ให้|เช่าใช้|ใช้งาน|อุป|จอด|รองาน|รอสนับ|ความผิด|รอ|มาตรฐาน|ATION"
      Call .AddExportCol("เครื่อง")
      Call .AddTable(pformat, "", pData, pcol)
      
      pData = "|W|M|C|V|กรมฯ O|F|R|เช่า S|งาน N|เช่า U|Y||สรรค|เสีย|ระหว่างเช่า|สนุนงาน|ของผู้ให้เช่า|เช่าใช้|ต่อปี|(%)"
      Call .AddExportCol("จักรกล")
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

   mVSP.CancelPrintFile = mVSP.SaveFile And Not flaglastrec
      
   Call PrintFooterGlobal(mVSP, C_REPORT_NO)
   
   mVSP.CancelPrintFile = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_EndPage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_EndPage", gErrhandler.LastErrMsg

End Sub
Private Sub mVSP_NewPage()
On Error GoTo ErrHandle
Dim pcol() As Long
Dim oldTbBorder As Integer
oldTbBorder = mVSP.TableBorder

   mVSP.CancelPrintFile = mVSP.SaveFile And IIf(mVSP.CurrentPage > 1, True, False)
   
   If mYEAR_FROM & Format$(mMONTH_FROM, "00") <> mYEAR_TO & Format$(mMONTH_TO, "00") Then
      Call PrintHeaderGlobal(mVSP, REPORT_NAME, gCurrBudgetEquipDesc & " ปีงบประมาณ " & mBUDGET_YEAR & " (" & LongMonthTH(mMONTH_FROM) & " " & mYEAR_FROM & "-" & LongMonthTH(mMONTH_TO) & " " & mYEAR_TO & ")", GetServerUserDate(True), , , "<10|^80|>10;", "<20|^60|>20;")
   Else
      Call PrintHeaderGlobal(mVSP, REPORT_NAME, gCurrBudgetEquipDesc & " ปีงบประมาณ " & mBUDGET_YEAR & " (" & LongMonthTH(mMONTH_FROM) & " " & mYEAR_FROM & ")", GetServerUserDate(True), , , "<10|^80|>10;", "<20|^60|>20;")
   End If
   
   mVSP.TableBorder = tbNone
   Call mVSP.AddTable_MAdj("100|;", mReportCondition & "|;", pcol, "")
   mVSP.TableBorder = tbAll
   
   Call PrintHeaderTable
   
   mVSP.CancelPrintFile = False
   mVSP.TableBorder = oldTbBorder
   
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
   
   pSASDIN = gSASc.SASDAlloc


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
   
   
   If Not SASDClear(gSASc, pSASDIN) Then GoTo BEFORE_EXIT
   
   '##### input Data #####'
   If Not SASDAddVar(gSASc, pSASDIN, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASDIN, "BUDGET_YEAR", mBUDGET_YEAR) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSASc, pSASDIN, "YEAR_MONTH_FR", mYEAR_FROM & Format$(mMONTH_FROM, "00")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASDIN, "YEAR_MONTH_TO", mYEAR_TO & Format$(mMONTH_TO, "00")) Then GoTo BEFORE_EXIT
   
   If Len(Trim$(mORG_CODE_FROM)) > 0 Then
      If Not SASDAddVar(gSASc, pSASDIN, "ORG_CODE_FR", mORG_CODE_FROM) Then GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(mORG_CODE_TO)) > 0 Then
      If Not SASDAddVar(gSASc, pSASDIN, "ORG_CODE_TO", mORG_CODE_TO) Then GoTo BEFORE_EXIT
   End If

   If Not CallService(gSASc, "E2_RepEMSR205", pSASDIN, pSASDOUT, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT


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
Private Sub PrintNewGroup(row As Long, sumUtil As Double, count As Long, pOldDoh As String)
On Error GoTo ErrHandle

Dim GroupName As String
Dim groupCode As String
Dim strPrint As String
Dim pformat  As String
Dim tmpY As Double
Dim pcol() As Long
Dim texHi As Double
   groupCode = mAgrd.data(row, C_EQ_TYPE_CODE) & "-" & mAgrd.data(row, C_RENT_GROUP_CODE)
   GroupName = mAgrd.data(row, C_RENT_GROUP_NAME)
   If sumUtil > 0 And count > 0 Then
      Call PrintSum(row, sumUtil, count, pOldDoh)
   End If
   strPrint = "รหัส-กลุ่มเครื่องจักรกล: " & groupCode & "[" & GroupName & "]|"
   mVSP.TableBorder = tbNone
   
   If row = mAgrd.ItemCount Then
      texHi = 0
      Call CalTable(mVSP, pcol(), "<100|;", strPrint, texHi)
      Call ChkNewPage(texHi * 4)
   End If
   Call mVSP.AddTable("<100|;", "", strPrint, pcol())
  
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintNewGroup")
   Err.Raise gErrhandler.LastErrNo, "PrintNewGroup", gErrhandler.LastErrMsg
End Sub
Private Sub PrintSum(row As Long, sumUtil As Double, count As Long, pOldDoh As String)
On Error GoTo ErrHandle
Dim strPrint As String
Dim pformat  As String
Dim tmpY As Double
Dim pcol() As Long

   'pformat = ">97|>6|>5;"
   pformat = ">108|>6|>5;"
   If count > 0 Then
      strPrint = "|เฉลี่ย" & pOldDoh & "|" & Format_Number(sumUtil / count) & ";"
   Else
      strPrint = "|เฉลี่ย" & pOldDoh & "|0;"
   End If
   mVSP.TableBorder = tbNone
   tmpY = mVSP.currentY
   Call mVSP.AddTable(pformat, "", strPrint, pcol())
   Call DrawLineHorizonSpecial(mVSP, pcol(), pformat, 2, 3)
   Call DrawLineVerticalSpecial(mVSP, pcol(), pformat, 2, tmpY, mVSP.currentY)
   Call DrawLineVerticalSpecial(mVSP, pcol(), pformat, 3, tmpY, mVSP.currentY)
   Call DrawLineVerticalSpecial(mVSP, pcol(), pformat, 4, tmpY, mVSP.currentY)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintSum")
   Err.Raise gErrhandler.LastErrNo, "PrintSum", gErrhandler.LastErrMsg
End Sub
Private Sub PrintSumOrg(Index As Long, pOrgCount As Long, sumStdUtil As Double)
On Error GoTo ErrHandle
Dim strPrint As String
Dim pformat  As String
Dim tmpY As Double
Dim pcol() As Long
   
   'pformat = "<18|<58|>27|>5;"
   pformat = "<23|<64|>27|>5;"
'   strPrint = "รวมเครื่องจักรกลศูนย์เครื่องจักรกล " & modUtil.Format_OrgAddress(mAgrd.data(index, C_ORG_CODE)) & ":|" & Format_Number(pOrgCount, 0) & " รายการ|" & _
'              "โดยรวมเครื่องจักรกลศูนย์เครื่องจักรกล " & modUtil.Format_OrgAddress(mAgrd.data(index, C_ORG_CODE)) & "(%)|" & Format_Number(sumStdUtil / pOrgCount) & ";"
 
   strPrint = "รวมเครื่องจักรกลศูนย์เครื่องจักรกล " & modUtil.Format_OrgAddress(mAgrd.data(Index, C_ORG_CODE)) & ":|" & Format_Number(pOrgCount, 0) & " รายการ|" & _
              "โดยรวม " & modUtil.Format_OrgAddress(mAgrd.data(Index, C_ORG_CODE)) & "(%)|-;"
              
   Call mVSP.AddTable(pformat, "", strPrint, pcol())

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintSumOrg")
   Err.Raise gErrhandler.LastErrNo, "PrintSumOrg", gErrhandler.LastErrMsg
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
   Dim lDohCount As Long
   Dim pOrgCount As Long
   Dim pSumCount As Long
   Dim pOldDoh As String
   Dim pOldOrg As String
   Dim sumUtil As Double
   Dim sumStdUtil As Double
   Dim totalStdUtil As Double
   Dim texHi As Double
   Dim iPage As Integer
   
   PrintReport = False
   
   Call GetData
   
   With mVSP
      .Orientation = orLandscape
      .MarginLeft = G_MARGINLEFT
      .MarginRight = G_MARGINRIGHT
      .MarginBottom = G_MARGINBOTTOM
      .MarginTop = G_MARGINTOP
      .FontSize = 9
      flaglastrec = False
      flgsave_pr_Head = True
      mCurrentIndex = 1
      pOldOrg = mAgrd.data(1, C_ORG_CODE)
      .StartDoc
      flgsave_pr_Head = False
      sumUtil = 0
      lDohCount = 0
      sumStdUtil = 0: totalStdUtil = 0
      
      For i = 1 To mAgrd.ItemCount
         mCurrentIndex = i
         
         If pOldOrg <> mAgrd.data(i, C_ORG_CODE) Then
            mVSP.FontBold = True
            .TableBorder = tbNone
            mVSP.FontBold = True
            
            .ForceExportData = False
            Call PrintSumOrg(mCurrentIndex - 1, pOrgCount, sumStdUtil)
            .ForceExportData = True
            
            pOldOrg = mAgrd.data(i, C_ORG_CODE)
            pOrgCount = 0
            lDohCount = 0
            sumUtil = 0
            sumStdUtil = 0
            pOldDoh = ""
            mVSP.NewPage
         End If
         
         If pOldDoh <> mAgrd.data(i, C_EQ_TYPE_CODE) & "-" & mAgrd.data(i, C_RENT_GROUP_CODE) Then
            .TableBorder = tbNone
            mVSP.FontBold = False
            pCurY = .currentY
            
            .ForceExportData = False
            Call PrintNewGroup(i, sumUtil, lDohCount, pOldDoh)
            .ForceExportData = True
            
            pOldDoh = mAgrd.data(i, C_EQ_TYPE_CODE) & "-" & mAgrd.data(i, C_RENT_GROUP_CODE)

            lDohCount = 0
            sumUtil = 0
            'Call mVSP.AddTable("<1|<99;", "", "|รหัส-กลุ่มเครื่องจักรกล: " & mAgrd.data(i, C_EQ_TYPE_CODE) & "-" & mAgrd.data(i, C_RENT_GROUP_CODE) & "[" & mAgrd.data(i, C_RENT_GROUP_NAME) & "]", pCol())
            
         End If
         
         'pformat = "^8|>6|>5|>6|>6|>5|>6|>7|>6|>5|>6|>5|>5|>5|>5|>5|>6|>6|>5;"
         pformat = "^8|>6|>5|>6|>6|>5|>6|>7|>6|>5|>6|>6|>5|>5|>5|>5|>5|>6|>5|>6|>5;"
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
         pCurY = .currentY
         .TableBorder = tbBoxColumns
         mVSP.FontBold = False
         
         If i + 1 <= mAgrd.ItemCount And pOldDoh <> mAgrd.data(i + 1, C_EQ_TYPE_CODE) & "-" & mAgrd.data(i + 1, C_RENT_GROUP_CODE) Then
            texHi = 0
            Call CalTable(mVSP, pcol(), pformat, pData, texHi)
            Call ChkNewPage(texHi * 2)
         ElseIf i = mAgrd.ItemCount Then
            texHi = 0
            Call CalTable(mVSP, pcol(), pformat, pData, texHi)
            Call ChkNewPage(texHi * 3)
         End If
         
         Call mVSP.AddExportCol(modUtil.Format_OrgAddress(mAgrd.data(mCurrentIndex, C_ORG_CODE)) & " [" & mAgrd.data(mCurrentIndex, C_ORG_NAME) & "]")
         'Call mvsp.AddTable(pformat, "", pData, pcol())
         Call .AddTable_MAdj(pformat, pData, pcol(), "0|0|0|0|0|0|0|0|0|0|0|0|0.8|0.8|0.8|0.8|0.8|0.8|0.8|0|0.8|;")
         sumUtil = sumUtil + CDbl(mAgrd.data(i, C_UTILIZATION))
         flgsave_pr_Head = True
         pOrgCount = pOrgCount + 1
         pSumCount = pSumCount + 1
         lDohCount = lDohCount + 1
         sumStdUtil = sumStdUtil + Format_Number(mAgrd.data(i, C_UTILIZATION_STD_DAY))
         totalStdUtil = totalStdUtil + Format_Number(mAgrd.data(i, C_UTILIZATION_STD_DAY))
      Next i
   
      mVSP.ForceExportData = False
      
      Call PrintSum(mAgrd.ItemCount, sumUtil, lDohCount, pOldDoh)
      
      mVSP.FontBold = True
      
      .TableBorder = tbNone
      Call PrintSumOrg(mCurrentIndex - 1, pOrgCount, sumStdUtil)
      
      mVSP.ForceExportData = True
      
      'Call mVSP.AddTable("<18|<60|>17|>5;", "", "รวมเครื่องจักรกลทั้งหมด:" & "|" & Format_Number(pSumCount, 0) & " รายการ|โดยรวมทั้งหมด(%)|" & Format_Number(totalStdUtil / pSumCount) & ";", pCol())
      'Call mVSP.AddTable("<18|<68|>17|>5;", "", "รวมเครื่องจักรกลทั้งหมด:" & "|" & Format_Number(pSumCount, 0) & " รายการ|โดยรวมทั้งหมด(%)|-;", pCol())
      'Call mvsp.AddTable("<18|<68|>17|>5;", "", "รวมเครื่องจักรกลทั้งหมด:" & "|" & Format_Number(pSumCount, 0) & " รายการ|โดยรวมทั้งหมด(%)|-;", pcol())
      Call mVSP.AddTable("<23|<74|>17|>5;", "", "รวมเครื่องจักรกลทั้งหมด:" & "|" & Format_Number(pSumCount, 0) & " รายการ|โดยรวมทั้งหมด(%)|-;", pcol())
      
      flaglastrec = True
      
      .EndDoc
      

       Call modUtil.PrintOverlayPageNo(mVSP, , 580)
      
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
   
   With mVSP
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
