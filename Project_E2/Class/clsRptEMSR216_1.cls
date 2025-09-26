VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSR216_1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME As String = "clsRptEMSR216_1"
Private Const C_REPORT_NO As String = "EMSR216_1"
Private WithEvents mVSP  As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mParam As clsParameter
Private Const C_ORIENTATION = orLandscape

Private Const C_DOH_NO = 0
Private Const C_ORG_NAME = 1
Private Const C_TOT_WORK_W = 2
Private Const C_TOT_WORK_M = 3
Private Const C_TOT_WORK_C = 4
Private Const C_TOT_WORK_V = 5
Private Const C_TOT_WORK_O = 6
Private Const C_TOT_WORK_F = 7
Private Const C_TOT_WORK_R = 8
Private Const C_TOT_WORK_S = 9
Private Const C_TOT_WORK_N = 10
Private Const C_TOT_WORK_U = 11

Private Const C_TOT_RENT_W = 11
Private Const C_TOT_RENT_M = 12
Private Const C_TOT_RENT_C = 13
Private Const C_TOT_RENT_V = 14
Private Const C_TOT_RENT_O = 15
Private Const C_TOT_RENT_S = 18
Private Const C_TOT_RENT_N = 19

Private Const TOT_DRIVE_W = 19
Private Const TOT_DRIVE_M = 20
Private Const TOT_DRIVE_C = 21
Private Const TOT_DRIVE_V = 22
Private Const TOT_DRIVE_O = 23
Private Const TOT_DRIVE_S = 24
Private Const TOT_DRIVE_N = 25

Private Const TOT_DISCOUNT_W = 26
Private Const TOT_DISCOUNT_C = 27
Private Const TOT_DISCOUNT_V = 28
Private Const TOT_DISCOUNT_O = 29
Private Const TOT_DISCOUNT_S = 30

Private Const TOT_VAT_W = 31
Private Const TOT_VAT_C = 32
Private Const TOT_VAT_V = 33
Private Const TOT_VAT_O = 34
Private Const TOT_VAT_S = 35
 
Private Const TOT_EXC_VAT_W = 35
Private Const TOT_EXC_VAT_M = 36
Private Const TOT_EXC_VAT_C = 37
Private Const TOT_EXC_VAT_V = 38
Private Const TOT_EXC_VAT_O = 39
Private Const TOT_EXC_VAT_S = 40
Private Const TOT_EXC_VAT_N = 41

Private Const COL_COUNT = 49
Private Type tEquip
   GatherFlag As String
   DOHNO As String
   RentOrgId As String
   RentOrgCode As String
   RentOrgName As String
   OwnOrgId As String
   OwnOrgCode As String
   OwnOrgName As String
   TotWorkW As String
   TotWorkM  As String
   TotWorkC  As String
   TotWorkV  As String
   TotWorkO As String
   TotWorkF  As String
   TotWorkR As String
   TotWorkS As String
   TotWorkN As String
   TotWorkU As String
   TotWorkY As String
   TotWorkOT As String
   OTAmt As String
   TotRentW As Double
   TotRentM As Double
   TotRentC As Double
   TotRentV As Double
   TotRentO As Double
   TotRentS As Double
   TotRentN As Double
   TotDriveW As Double
   TotDriveM As Double
   TotDriveC As Double
   TotDriveV As Double
   TotDriveO As Double
   TotDriveS As Double
   TotDriveN As Double
   TotDiscountW As Double
   TotDiscountC As Double
   TotDiscountV As Double
   TotDiscountO As Double
   TotDiscountS   As Double
   TotVatW As Double
   TotVatC As Double
   TotVatV As Double
   TotVatO As Double
   TotVatS As Double
   TotExcVatW As Double
   TotExcVatM As Double
   TotExcVatC As Double
   TotExcVatV As Double
   TotExcVatO As Double
   TotExcVatS As Double
   TotExcVatN As Double
End Type

Private Type tEquipRentInfo
   nRowCount As Long
   aEquip() As tEquip
End Type

Private mEquipRent As tEquipRentInfo

Private mCurrentOrg As Long

Private mSERVICE_OPTION_1 As String
Private mSERVICE_OPTION_2 As String
Private mBUDGET_EQUIP_TYPE As String
Private mBUDGET_YEAR As String
Private mORG_CODE_FR As String
Private mORG_CODE_TO As String
Private mYEAR_MONTH_FR As String
Private mYEAR_MONTH_TO As String
Private mORDER_BY_ORG As String
Private mORDER_BY_RENTER As String
Private mRENTER_TYPE As String
Private mRENTER_NAME As String
Private mDATA_TYPE As String
Private mDATA_TYPE_NAME As String

Private REPORT_NAME As String
Dim flaglastrec As Boolean
Dim flgsave_pr_Head As Boolean
Private mOverleyY As Double
Private mStartY As Long
Private mReportCondition As String

Public Property Let LET_REPORT_NAME(pValue As String)
   REPORT_NAME = pValue
   'REPORT_NAME = "รายงานค่าเช่าเครื่องจักรกลที่ยืมมาให้เช่า  แยกตามเครื่องจักรกล"
End Property

Public Property Let SERVICE_OPTION_1(pValue As String)
   mSERVICE_OPTION_1 = pValue
End Property

Public Property Let SERVICE_OPTION_2(pValue As String)
   mSERVICE_OPTION_2 = pValue
End Property

Public Property Let BUDGET_EQUIP_TYPE(pValue As String)
   mBUDGET_EQUIP_TYPE = pValue
End Property

Public Property Let BUDGET_YEAR(pValue As String)
   mBUDGET_YEAR = pValue
End Property

Public Property Let ORG_CODE_FR(pValue As String)
   mORG_CODE_FR = pValue
End Property

Public Property Let ORG_CODE_TO(pValue As String)
   mORG_CODE_TO = pValue
End Property

Public Property Let YEAR_MONTH_FR(pValue As String)
   mYEAR_MONTH_FR = pValue
End Property

Public Property Let YEAR_MONTH_TO(pValue As String)
   mYEAR_MONTH_TO = pValue
End Property

Public Property Let ORDER_BY_ORG(pValue As String)
   mORDER_BY_ORG = pValue
End Property

Public Property Let ORDER_BY_RENTER(pValue As String)
   mORDER_BY_RENTER = pValue
End Property

Public Property Let RENTER_TYPE(pValue As String)
   mRENTER_TYPE = pValue
End Property

Public Property Let RENTER_NAME(pValue As String)
   mRENTER_NAME = pValue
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
   
   pformat = "^!0|^100|^68|^50|^50|^50|^50|^50|^50|^50|^57|^50|^50         |^50|^54|^74|^2          |^93|^90|^81|^81|^93|^81|^100|^!75;"
   
   pCurY = mVSP.currentY
   .TableBorder = tbColumns
   .DrawLine .MarginLeft, .currentY, .PageWidth - .MarginRight, .currentY
   
   .FontSize = 10
   pData = "|หมายเลข" & vbCrLf & "เครื่องจักรกล|ศูนย์เครื่อง" & vbCrLf & "จักรกลต้นสังกัด|งานตาม" & vbCrLf & "หน้าที่ปกติ|งานของผู้ให้เช่า|ฉุกเฉิน/" & vbCrLf & "สาธารณะ|งานอื่นๆ" & vbCrLf & "ของ" & vbCrLf & "กรมฯ|งาน" & vbCrLf & "นอก" & vbCrLf & "กรมฯ|อุป" & vbCrLf & "สรรค" & vbCrLf & "ธรรม" & vbCrLf & "ชาติ|ชำรุด/บริการหล่อลื่น|รองานระหว่างเช่า|รอสนับสนุนงาน|ความผิดของผู้ให้เช่า|รอเช่าใช้|ชั่วโมงที่ทำงานเกิน|ค่าเช่าที่ทำงานเกินเวลา||ค่าเช่างานตามหน้าที่ปกติ|ค่าเช่างานของผู้ให้เช่า|ค่าเช่า" & vbCrLf & "ฉุกเฉิน/" & vbCrLf & "สาธารณะ|ค่าเช่างานอื่นๆ ของกรม|ค่าเช่างานนอกกรมฯ|ค่าเช่ารองานระหว่างเช่า|รวมค่าเช่า|คำนวณค่าพนักงานขับ/ควบคุม;"
   Call .AddTable(pformat, "", pData, pcol, , , , , , , True)
   
   pData = "|||W|M|C|V|O|F|R|S|N|U|Y|เวลา|||W|M|C|V|O|S||;"
   Call .AddTable(pformat, "", pData, pcol, , , , , , , True)
   
   .DrawLine .PageWidth - .MarginRight, pCurY, .PageWidth - .MarginRight, .currentY
   .DrawLine .MarginLeft, .currentY, .PageWidth - .MarginRight, .currentY
    
   .FontSize = lngFSize
   .FontBold = blnFBold
   .TableBorder = tblBorder
   mStartY = .currentY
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
      
      With mVSP
         .DrawLine .MarginLeft, mStartY, .MarginLeft, .currentY
         .DrawLine .PageWidth - .MarginRight, mStartY, .PageWidth - .MarginRight, .currentY
         .DrawLine .MarginLeft, .currentY, .PageWidth - .MarginRight, .currentY
      End With
   
         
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
   Dim pcol() As Long
   mOverleyY = mVSP.currentY
   If frmEMSS225.cboMonth(53).Text <> "" And frmEMSS225.cboMonth(54).Text <> "" And frmEMSS225.cboMonth(53).Text <> frmEMSS225.cboMonth(54).Text Then
      Call PrintHeaderGlobal(mVSP, REPORT_NAME, gCurrBudgetEquipDesc & " " & "ปีงบประมาณ " & mBUDGET_YEAR & " ( " & frmEMSS225.cboMonth(53).Text & " " & frmEMSS225.txtYear(53).Text & " - " & frmEMSS225.cboMonth(54).Text & " " & frmEMSS225.txtYear(54).Text & " )", GetServerUserDate(True), , , "<10|^80|>10;", "<25|^50|>25;")
   ElseIf frmEMSS225.cboMonth(53).Text <> "" Then
      Call PrintHeaderGlobal(mVSP, REPORT_NAME, gCurrBudgetEquipDesc & " " & "ปีงบประมาณ " & mBUDGET_YEAR & " ( " & frmEMSS225.cboMonth(53).Text & " " & frmEMSS225.txtYear(53).Text & " )", GetServerUserDate(True))
   Else
      Call PrintHeaderGlobal(mVSP, REPORT_NAME, gCurrBudgetEquipDesc & " " & "ปีงบประมาณ " & mBUDGET_YEAR & " ( ตุลาคม " & CStr(val(mBUDGET_YEAR) - 1) & " - กันยายน" & CStr(val(mBUDGET_YEAR)) & " )", GetServerUserDate(True), , , , "<25|^50|>25;")
   End If
   mVSP.TableBorder = tbNone
   Call mVSP.AddTable_MAdj("<100|;", mReportCondition & "|;", pcol(), "")
   mVSP.TableBorder = tbAll
   Call PrintHeaderTable
   If Not flgsave_pr_Head Then
      If mVSP.SaveFile Then
         If mVSP.CancelPrintFile Then mVSP.CancelPrintFile = False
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

Private Function E2_RepEMSR216_1() As Boolean
On Error GoTo ErrHandle
Dim pSASDIN As Long
Dim pSASDOUT As Long
Dim sData As String
Dim sOutput As String
Dim sRow As Long
Dim i As Long
Dim pMsg As String
Dim cls As clsPipeData

   E2_RepEMSR216_1 = False

   pSASDIN = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASDIN) Then GoTo BEFORE_EXIT
   
   mReportCondition = "เงื่อนไข : "
   
   If mORG_CODE_FR <> gConstOrgFormat And mORG_CODE_TO <> gConstOrgFormat And mORG_CODE_FR <> mORG_CODE_TO Then
      mReportCondition = mReportCondition & "ศูนย์เครื่องจักรกล จาก " & mORG_CODE_FR & " " & frmEMSS225.txtOrgName(53).Text
      mReportCondition = mReportCondition & " ถึง " & mORG_CODE_TO & " " & frmEMSS225.txtOrgName(54).Text & ", "
   ElseIf mORG_CODE_FR <> gConstOrgFormat Then
      mReportCondition = mReportCondition & "ศูนย์เครื่องจักรกล " & mORG_CODE_FR & " " & frmEMSS225.txtOrgName(53).Text & ", "
   End If
   
   mReportCondition = mReportCondition & "แสดงรายงานตาม เครื่องจักรกล"
   mReportCondition = mReportCondition & mDATA_TYPE_NAME
   
   
   ' *** input Data ***
   mSERVICE_OPTION_1 = "1" ' Hard Code
   mSERVICE_OPTION_2 = "2" ' Hard Code
   If Not SASDAddVar(gSASc, pSASDIN, "SERVICE_OPTION1", mSERVICE_OPTION_1) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASDIN, "SERVICE_OPTION2", mSERVICE_OPTION_2) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASDIN, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASDIN, "BUDGET_YEAR", mBUDGET_YEAR) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASDIN, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASDIN, "DATA_TYPE", mDATA_TYPE) Then GoTo BEFORE_EXIT
    
   If mYEAR_MONTH_FR <> "" Then
      If Not SASDAddVar(gSASc, pSASDIN, "YEAR_MONTH_FR", mYEAR_MONTH_FR) Then GoTo BEFORE_EXIT
   End If
   If mYEAR_MONTH_TO <> "" Then
      If Not SASDAddVar(gSASc, pSASDIN, "YEAR_MONTH_TO", mYEAR_MONTH_TO) Then GoTo BEFORE_EXIT
   End If
   If mORG_CODE_FR <> gConstOrgFormat Then
      If Not SASDAddVar(gSASc, pSASDIN, "ORG_CODE_FR", Format_Org(mORG_CODE_FR, False)) Then GoTo BEFORE_EXIT
   End If
   If mORG_CODE_TO <> gConstOrgFormat Then
      If Not SASDAddVar(gSASc, pSASDIN, "ORG_CODE_TO", Format_Org(mORG_CODE_TO, False)) Then GoTo BEFORE_EXIT
   End If

   If mSERVICE_OPTION_1 = "2" Or mSERVICE_OPTION_2 = "2" Then
      If mRENTER_TYPE <> "" Then
         If Not SASDAddVar(gSASc, pSASDIN, "RENTER_TYPE", mRENTER_TYPE) Then GoTo BEFORE_EXIT
      End If
      If mRENTER_NAME <> "" Then
         If Not SASDAddVar(gSASc, pSASDIN, "RENTER_NAME", mRENTER_NAME) Then GoTo BEFORE_EXIT
      End If
   End If

   ' *** Call Service ***
   If Not CallService(gSASc, "E2_RepEMSR215_216", pSASDIN, pSASDOUT, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   'Check data
   sData = gSASc.SASDGetValue(pSASDOUT, "RET_CODE")
   pMsg = gSASc.SASDGetValue(pSASDOUT, "RET_MSG")

'   mParam.ClearParameter

   If Not SASDShow_Return_Get(gSASc, pSASDOUT) Then GoTo BEFORE_EXIT
   sRow = val(gSASc.SASDGetValue(pSASDOUT, "ROW_COUNT"))

   If sRow = 0 Then
      Call MsgBox(GetMsg(No_Data_Found), vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If

   Set cls = New clsPipeData
   If Not cls.init(gSASc, RowPipe, sRow, COL_COUNT, pSASDOUT) Then GoTo BEFORE_EXIT
   
   mEquipRent.nRowCount = sRow
      
   For i = 0 To sRow - 1
      Call cls.SetValue(i, "RECORD")
      ReDim Preserve mEquipRent.aEquip(i)
      With mEquipRent.aEquip(i)
         .GatherFlag = cls.GetValue(i)
         .DOHNO = cls.GetValue(i)
         .RentOrgId = cls.GetValue(i)
         .RentOrgCode = cls.GetValue(i)
         .RentOrgName = cls.GetValue(i)
         .OwnOrgId = cls.GetValue(i)
         .OwnOrgCode = cls.GetValue(i)
         .OwnOrgName = cls.GetValue(i)
         .TotWorkW = Format_Work_Report(cls.GetValue(i))
         .TotWorkM = Format_Work_Report(cls.GetValue(i))
         .TotWorkC = Format_Work_Report(cls.GetValue(i))
         .TotWorkV = Format_Work_Report(cls.GetValue(i))
         .TotWorkO = Format_Work_Report(cls.GetValue(i))
         .TotWorkF = Format_Work_Report(cls.GetValue(i))
         .TotWorkR = Format_Work_Report(cls.GetValue(i))
         .TotWorkS = Format_Work_Report(cls.GetValue(i))
         .TotWorkN = Format_Work_Report(cls.GetValue(i))
         .TotWorkU = Format_Work_Report(cls.GetValue(i))
         .TotWorkY = Format_Work_Report(cls.GetValue(i))
         .TotWorkOT = Format_Work_Report(cls.GetValue(i))
         .OTAmt = cls.GetValue(i)
         .TotRentW = cls.GetValue(i)
         .TotRentM = cls.GetValue(i)
         .TotRentC = cls.GetValue(i)
         .TotRentV = cls.GetValue(i)
         .TotRentO = cls.GetValue(i)
         .TotRentS = cls.GetValue(i)
         .TotRentN = cls.GetValue(i)
         .TotDriveW = cls.GetValue(i)
         .TotDriveM = cls.GetValue(i)
         .TotDriveC = cls.GetValue(i)
         .TotDriveV = cls.GetValue(i)
         .TotDriveO = cls.GetValue(i)
         .TotDriveS = cls.GetValue(i)
         .TotDriveN = cls.GetValue(i)
         .TotDiscountW = cls.GetValue(i)
         .TotDiscountC = cls.GetValue(i)
         .TotDiscountV = cls.GetValue(i)
         .TotDiscountO = cls.GetValue(i)
         .TotDiscountS = cls.GetValue(i)
         .TotVatW = cls.GetValue(i)
         .TotVatC = cls.GetValue(i)
         .TotVatV = cls.GetValue(i)
         .TotVatO = cls.GetValue(i)
         .TotVatS = cls.GetValue(i)
         .TotExcVatW = cls.GetValue(i)
         .TotExcVatM = cls.GetValue(i)
         .TotExcVatC = cls.GetValue(i)
         .TotExcVatV = cls.GetValue(i)
         .TotExcVatO = cls.GetValue(i)
         .TotExcVatS = cls.GetValue(i)
         .TotExcVatN = cls.GetValue(i)
      
      End With
   
   Next i

   E2_RepEMSR216_1 = True
   
BEFORE_EXIT:
   Call gSASc.SASDFree(pSASDIN)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "E2_RepEMSR216_1")
   Err.Raise gErrhandler.LastErrNo, "E2_RepEMSR216_1", gErrhandler.LastErrMsg
   Resume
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
   Dim recordCount As Long
   Dim dohCount As Long
   Dim pOrgID As Long
   Dim pSumData As Double
   Dim pSumperOrg As Double
   
   '  *** ค่าเช่า
   Dim pTotRentW As Double
   Dim pTotRentM As Double
   Dim pTotRentC As Double
   Dim pTotRentV As Double
   Dim pTotRentO As Double
   Dim pTotRentS As Double
   Dim pSumTotRent As Double 'รวมค่าเช่า (รวมเล็ก)
   
   ' *** ค่าเช่าพนักงานขับ/ควบคุม
   Dim pTotDriveW As Double
   Dim pTotDriveM As Double
   Dim pTotDriveC As Double
   Dim pTotDriveV As Double
   Dim pTotDriveO As Double
   Dim pTotDriveS As Double
   Dim pSumTotDrive As Double ' รวมค่าเช่าพนักงานขับควบคุม
   
   ' *** รวมเฉพาะค่าเช่าพนักงานขับควบคุมแต่ละประเภท
   Dim pTotDriveWonly As Double
   Dim pTotDriveMonly As Double
   Dim pTotDriveConly As Double
   Dim pTotDriveVonly As Double
   Dim pTotDriveOonly As Double
   Dim pTotDriveSonly As Double
   
   Dim pSumTotRentW As Double
   Dim pSumTotRentM As Double
   Dim pSumTotRentC As Double
   Dim pSumTotRentV As Double
   Dim pSumTotRentO As Double
   Dim pSumTotRentS As Double
   Dim pBigSumTotRent As Double 'รวมใหญ่ ค่าเช่า (รวมใหญ่)

   Dim pBigSumTotDrive As Double ' รวมใหญ่ ค่าเช่าพนักงานขับควบคุม (รวมใหญ่)
   
   ' รวม ค่าเช่าแต่ล่ะประเภท + พนักงานขับควบคุมแต่ละประเภท
   Dim pSumTotRentW_TotDriveW As Double
   Dim pSumTotRentM_TotDriveM As Double
   Dim pSumTotRentC_TotDriveC As Double
   Dim pSumTotRentV_TotDriveV As Double
   Dim pSumTotRentO_TotDriveO As Double
   Dim pSumTotRentS_TotDriveS As Double
   Dim pBigSumTotRent_TotDrive As Double
   
      ' *** รวมเฉพาะ ยอดรวม ส่วนลด แต่ละประเภท ***
   Dim pTotDiscountW As Double
   Dim pTotDiscountM As Double
   Dim pTotDiscountC As Double
   Dim pTotDiscountV As Double
   Dim pTotDiscountO As Double
   Dim pTotDiscountS As Double
   
   Dim pSumDiscountW As Double
   Dim pSumDiscountM As Double
   Dim pSumDiscountC As Double
   Dim pSumDiscountV As Double
   Dim pSumDiscountO As Double
   Dim pSumDiscountS As Double
   Dim pSumDiscount As Double ' รวมทุกรหัส
   
   ' *** รวมเฉพาะ ยอดรวม Vat แต่ละประเภท ***
   Dim pTotVatW As Double
   Dim pTotVatM As Double
   Dim pTotVatC As Double
   Dim pTotVatV As Double
   Dim pTotVatO As Double
   Dim pTotVatS As Double
   
   Dim pSumTotVatW As Double
   Dim pSumTotVatM As Double
   Dim pSumTotVatC As Double
   Dim pSumTotVatV As Double
   Dim pSumTotVatO As Double
   Dim pSumTotVatS As Double
   
   ' *** รวมเฉพาะ ยอดรวมค่าเช่า (ไม่รวม Vat) แต่ละประเภท ***
   Dim pTotExcVatW As Double
   Dim pTotExcVatM As Double
   Dim pTotExcVatC As Double
   Dim pTotExcVatV As Double
   Dim pTotExcVatO As Double
   Dim pTotExcVatS As Double
   Dim pSumTotExcVat As Double
   
   Dim pSumTotExcVatW As Double
   Dim pSumTotExcVatM As Double
   Dim pSumTotExcVatC As Double
   Dim pSumTotExcVatV As Double
   Dim pSumTotExcVatO As Double
   Dim pSumTotExcVatS As Double
   
   
   PrintReport = False
   If Not E2_RepEMSR216_1 Then
      GoTo BEFORE_EXIT
   End If
   
   With mVSP
   .Orientation = orLandscape
   .MarginLeft = 650
   .MarginRight = 650
   .MarginBottom = G_MARGINBOTTOM
   .MarginTop = G_MARGINTOP
   .TableBorder = tbAll
   flaglastrec = False
   flgsave_pr_Head = True
   mCurrentOrg = 1
   .FontSize = 10
   .StartDoc
   flgsave_pr_Head = False

   recordCount = mEquipRent.nRowCount
      
   If recordCount < 1 Then GoTo BEFORE_EXIT

   For i = 0 To recordCount - 1
      pData = "|" & Format_Machine(mEquipRent.aEquip(i).DOHNO, True)
      pData = pData & "|" & Format_Org(mEquipRent.aEquip(i).OwnOrgCode, True)
      pData = pData & "|" & mEquipRent.aEquip(i).TotWorkW
      pData = pData & "|" & mEquipRent.aEquip(i).TotWorkM
      pData = pData & "|" & mEquipRent.aEquip(i).TotWorkC
      pData = pData & "|" & mEquipRent.aEquip(i).TotWorkV
      pData = pData & "|" & mEquipRent.aEquip(i).TotWorkO
      pData = pData & "|" & mEquipRent.aEquip(i).TotWorkF
      pData = pData & "|" & mEquipRent.aEquip(i).TotWorkR
      pData = pData & "|" & mEquipRent.aEquip(i).TotWorkS
      pData = pData & "|" & mEquipRent.aEquip(i).TotWorkN
      pData = pData & "|" & mEquipRent.aEquip(i).TotWorkU
      pData = pData & "|" & mEquipRent.aEquip(i).TotWorkY
      pData = pData & "|" & mEquipRent.aEquip(i).TotWorkOT
      pData = pData & "|" & Format_Number(mEquipRent.aEquip(i).OTAmt)
      pData = pData & "|"

      pTotExcVatW = Format_Number(mEquipRent.aEquip(i).TotExcVatW, 2, False)
      pData = pData & "|" & Format_Number(pTotExcVatW)
      pSumTotExcVatW = pSumTotExcVatW + pTotExcVatW
      pTotExcVatM = Format_Number(mEquipRent.aEquip(i).TotExcVatM, 2, False)
      pData = pData & "|" & Format_Number(pTotExcVatM)
      pSumTotExcVatM = pSumTotExcVatM + pTotExcVatM
      pTotExcVatC = Format_Number(mEquipRent.aEquip(i).TotExcVatC, 2, False)
      pData = pData & "|" & Format_Number(pTotExcVatC)
      pSumTotExcVatC = pSumTotExcVatC + pTotExcVatC
      pTotExcVatV = Format_Number(mEquipRent.aEquip(i).TotExcVatV, 2, False)
      pData = pData & "|" & Format_Number(pTotExcVatV)
      pSumTotExcVatV = pSumTotExcVatV + pTotExcVatV
      pTotExcVatO = Format_Number(mEquipRent.aEquip(i).TotExcVatO, 2, False)
      pData = pData & "|" & Format_Number(pTotExcVatO)
      pSumTotExcVatO = pSumTotExcVatO + pTotExcVatO
      pTotExcVatS = Format_Number(mEquipRent.aEquip(i).TotExcVatS, 2, False)
      pData = pData & "|" & Format_Number(pTotExcVatS)
      pSumTotExcVatS = pSumTotExcVatS + pTotExcVatS
      
      pSumTotExcVat = pTotExcVatW + pTotExcVatM + pTotExcVatC + pTotExcVatV + pTotExcVatO + pTotExcVatS
      pData = pData & "|" & Format_Number(pSumTotExcVat)

      pTotRentW = CDbl(Format_Number(mEquipRent.aEquip(i).TotRentW, 2, False))
      pSumTotRentW = pSumTotRentW + pTotRentW
      pTotRentM = CDbl(Format_Number(mEquipRent.aEquip(i).TotRentM, 2, False))
      pSumTotRentM = pSumTotRentM + pTotRentM
      pTotRentC = CDbl(Format_Number(mEquipRent.aEquip(i).TotRentC, 2, False))
      pSumTotRentC = pSumTotRentC + pTotRentC
      pTotRentV = CDbl(Format_Number(mEquipRent.aEquip(i).TotRentV, 2, False))
      pSumTotRentV = pSumTotRentV + pTotRentV
      pTotRentO = CDbl(Format_Number(mEquipRent.aEquip(i).TotRentO, 2, False))
      pSumTotRentO = pSumTotRentO + pTotRentO
      pTotRentS = CDbl(Format_Number(mEquipRent.aEquip(i).TotRentS, 2, False))
      pSumTotRentS = pSumTotRentS + pTotRentS
      
      ' ****************************** TOT_DRIVE (รวมค่าพนักงานขับ/ควบคุม) ******************************
      pTotDriveW = CDbl(Format_Number(mEquipRent.aEquip(i).TotDriveW, 2, False))
      pTotDriveM = CDbl(Format_Number(mEquipRent.aEquip(i).TotDriveM, 2, False))
      pTotDriveC = CDbl(Format_Number(mEquipRent.aEquip(i).TotDriveC, 2, False))
      pTotDriveV = CDbl(Format_Number(mEquipRent.aEquip(i).TotDriveV, 2, False))
      pTotDriveO = CDbl(Format_Number(mEquipRent.aEquip(i).TotDriveO, 2, False))
      pTotDriveS = CDbl(Format_Number(mEquipRent.aEquip(i).TotDriveS, 2, False))
      
      ' *** รวมค่าพนักงานขับ/ควบคุม แต่ละประเภท เพื่อไปใช้ต่อ ***
      pTotDriveWonly = pTotDriveWonly + pTotDriveW
      pTotDriveMonly = pTotDriveMonly + pTotDriveM
      pTotDriveConly = pTotDriveConly + pTotDriveC
      pTotDriveVonly = pTotDriveVonly + pTotDriveV
      pTotDriveOonly = pTotDriveOonly + pTotDriveO
      pTotDriveSonly = pTotDriveSonly + pTotDriveS
      
      pSumTotDrive = pTotDriveW + pTotDriveM + pTotDriveC + pTotDriveV + pTotDriveO + pTotDriveS
      pBigSumTotDrive = pBigSumTotDrive + pSumTotDrive
      pData = pData & "|" & Format_Number(pSumTotDrive)
          
      pData = pData & ";"
      
      pCurY = .currentY
      
      pformat = "!0|^100|^68|>50|>50|>50|>50|>50|>50|>50|>57|>50|>50          |>50|>54|>74|>2            |>93|>90|>81|>81|>93|>81|>100|>75;"
      
      mVSP.AddTable pformat, "", pData, pcol(), , , , , False
'      flgsave_pr_Head = True

      ' *** วนเก็บส่วนลด ***
      pTotDiscountW = Format_Number(mEquipRent.aEquip(i).TotDiscountW, 2)
      pTotDiscountM = 0
      pTotDiscountC = Format_Number(mEquipRent.aEquip(i).TotDiscountC, 2)
      pTotDiscountV = Format_Number(mEquipRent.aEquip(i).TotDiscountV, 2)
      pTotDiscountO = Format_Number(mEquipRent.aEquip(i).TotDiscountO, 2)
      pTotDiscountS = Format_Number(mEquipRent.aEquip(i).TotDiscountS, 2)

      pSumDiscountW = pSumDiscountW + pTotDiscountW
      pSumDiscountM = pSumDiscountM + pTotDiscountM
      pSumDiscountC = pSumDiscountC + pTotDiscountC
      pSumDiscountV = pSumDiscountV + pTotDiscountV
      pSumDiscountO = pSumDiscountO + pTotDiscountO
      pSumDiscountS = pSumDiscountS + pTotDiscountS
      
      ' *** เก็บค่า ยอดรวม Vat และ ค่าเช่า(ไม่รวม Vat) ***
      pTotVatW = Format_Number(mEquipRent.aEquip(i).TotVatW, 2, False)
      pSumTotVatW = pSumTotVatW + pTotVatW
      pTotVatM = 0
      pSumTotVatM = pSumTotVatM + 0
      pTotVatC = Format_Number(mEquipRent.aEquip(i).TotVatC, 2, False)
      pSumTotVatC = pSumTotVatC + pTotVatC
      pTotVatV = Format_Number(mEquipRent.aEquip(i).TotVatV, 2, False)
      pSumTotVatV = pSumTotVatV + pTotVatV
      pTotVatO = Format_Number(mEquipRent.aEquip(i).TotVatO, 2, False)
      pSumTotVatO = pSumTotVatO + pTotVatO
      pTotVatS = Format_Number(mEquipRent.aEquip(i).TotVatS, 2, False)
      pSumTotVatS = pSumTotVatS + pTotVatS
   Next i


' ****  บรรทัด รวมรายการ  ****
      pBigSumTotRent = pSumTotRentW + pSumTotRentM + pSumTotRentC + pSumTotRentV + pSumTotRentO + pSumTotRentS

      pData = "รวม " & recordCount & " รายการ"
      pData = pData & "|"
      pData = pData & "|" & Format_Number(pSumTotRentW)
      pData = pData & "|" & Format_Number(pSumTotRentM)
      pData = pData & "|" & Format_Number(pSumTotRentC)
      pData = pData & "|" & Format_Number(pSumTotRentV)
      pData = pData & "|" & Format_Number(pSumTotRentO)
      pData = pData & "|" & Format_Number(pSumTotRentS)
      pData = pData & "|" & Format_Number(pBigSumTotRent)
      pData = pData & "|" & Format_Number(pBigSumTotDrive)
      pData = pData & ";"
      
      pCurY = .currentY

      pformat = ">853|>2|>93|>90|>81|>81|>93|>81|>100|>75;"

      mVSP.AddTable pformat, "", pData, pcol(), , , , , False
'      flgsave_pr_Head = True

   ' ****  บรรทัด รวมรายการ  ****
      pSumTotRentW_TotDriveW = pSumTotRentW + pTotDriveWonly
      pSumTotRentM_TotDriveM = pSumTotRentM + pTotDriveMonly
      pSumTotRentC_TotDriveC = pSumTotRentC + pTotDriveConly
      pSumTotRentV_TotDriveV = pSumTotRentV + pTotDriveVonly
      pSumTotRentO_TotDriveO = pSumTotRentO + pTotDriveOonly
      pSumTotRentS_TotDriveS = pSumTotRentS + pTotDriveSonly

      pBigSumTotRent_TotDrive = pSumTotRentW_TotDriveW + pSumTotRentM_TotDriveM + pSumTotRentC_TotDriveC + pSumTotRentV_TotDriveV + pSumTotRentO_TotDriveO + pSumTotRentS_TotDriveS

      pData = "รวมค่าเช่าและค่าพนักงานขับ/ควบคุม"
      pData = pData & "|"
      pData = pData & "|" & Format_Number(pSumTotRentW + pTotDriveWonly)
      pData = pData & "|" & Format_Number(pSumTotRentM + pTotDriveMonly)
      pData = pData & "|" & Format_Number(pSumTotRentC + pTotDriveConly)
      pData = pData & "|" & Format_Number(pSumTotRentV + pTotDriveVonly)
      pData = pData & "|" & Format_Number(pSumTotRentO + pTotDriveOonly)
      pData = pData & "|" & Format_Number(pSumTotRentS + pTotDriveSonly)
      pData = pData & "|" & Format_Number(pBigSumTotRent_TotDrive)
      pData = pData & "|" & " "
      pData = pData & ";"
      
      pCurY = .currentY
      
      pformat = ">853|>2|>93|>90|>81|>81|>93|>81|>100|>75;"

      mVSP.AddTable pformat, "", pData, pcol(), , , , , False
   
      ' ****  บรรทัด รวมส่วนลด  ****
      pSumDiscount = pSumDiscountW + pSumDiscountM + pSumDiscountC + pSumDiscountV + pSumDiscountO + pSumDiscountS

      pData = "รวมส่วนลด"
      pData = pData & "|"
      pData = pData & "|" & Format_Number(pSumDiscountW)
      pData = pData & "|" & Format_Number(pSumDiscountM)
      pData = pData & "|" & Format_Number(pSumDiscountC)
      pData = pData & "|" & Format_Number(pSumDiscountV)
      pData = pData & "|" & Format_Number(pSumDiscountO)
      pData = pData & "|" & Format_Number(pSumDiscountS)
      pData = pData & "|" & " "
      pData = pData & "|" & " "
      pData = pData & ";"
            
      pCurY = .currentY

      pformat = ">853|>2|>93|>90|>81|>81|>93|>81|>100|>75;"

      mVSP.AddTable pformat, "", pData, pcol(), , , , , False

   
      ' ****  บรรทัด รวม Vat 7%  ****
      Dim pSumTotExcVatW_TotVatW As Double
      Dim pSumTotExcVatM_TotVatM As Double
      Dim pSumTotExcVatC_TotVatC As Double
      Dim pSumTotExcVatV_TotVatV As Double
      Dim pSumTotExcVatO_TotVatO As Double
      Dim pSumTotExcVatS_TotVatS As Double
      Dim pSumTotExcVat_TotVat As Double
      
      pSumTotExcVatW_TotVatW = pSumTotVatW + pSumTotExcVatW
      pSumTotExcVatM_TotVatM = pSumTotVatM + pSumTotExcVatM
      pSumTotExcVatC_TotVatC = pSumTotVatC + pSumTotExcVatC
      pSumTotExcVatV_TotVatV = pSumTotVatV + pSumTotExcVatV
      pSumTotExcVatO_TotVatO = pSumTotVatO + pSumTotExcVatO
      pSumTotExcVatS_TotVatS = pSumTotVatS + pSumTotExcVatS
      pSumTotExcVat_TotVat = pSumTotExcVatW_TotVatW + pSumTotExcVatM_TotVatM + pSumTotExcVatC_TotVatC + pSumTotExcVatV_TotVatV + pSumTotExcVatO_TotVatO + pSumTotExcVatS_TotVatS
      
      'pData = "รวม Vat 7%"
      If pSumTotExcVat_TotVat <> (pBigSumTotRent_TotDrive - pSumDiscount) Then
         pData = "รวม Vat 7%"
      Else
         pData = "รวมทั้งหมด"
      End If
      
      pData = pData & "|"
      pData = pData & "|" & Format_Number(pSumTotExcVatW_TotVatW)
      pData = pData & "|" & Format_Number(pSumTotExcVatM_TotVatM)
      pData = pData & "|" & Format_Number(pSumTotExcVatC_TotVatC)
      pData = pData & "|" & Format_Number(pSumTotExcVatV_TotVatV)
      pData = pData & "|" & Format_Number(pSumTotExcVatO_TotVatO)
      pData = pData & "|" & Format_Number(pSumTotExcVatS_TotVatS)
      pData = pData & "|" & Format_Number(pSumTotExcVatW_TotVatW + pSumTotExcVatM_TotVatM + pSumTotExcVatC_TotVatC + pSumTotExcVatV_TotVatV + pSumTotExcVatO_TotVatO + pSumTotExcVatS_TotVatS)
      pData = pData & "|" & " "
      pData = pData & ";"
            
      pCurY = .currentY
      
      pformat = ">853|>2|>93|>90|>81|>81|>93|>81|>100|>75;"

      mVSP.AddTable pformat, "", pData, pcol(), , , , , False

      flaglastrec = True

   .EndDoc
   Call modUtil.PrintOverlayPageNo(mVSP, , mOverleyY)
   End With
   PrintReport = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintReport")
   Err.Raise gErrhandler.LastErrNo, "PrintReport", gErrhandler.LastErrMsg
   Resume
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
