VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSR216_2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME As String = "clsRptEMSR216_2"
Private Const C_REPORT_NO As String = "EMSR216_2"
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

Private Const TYPE_W = 0
Private Const TYPE_M = 1
Private Const TYPE_C = 2
Private Const TYPE_V = 3
Private Const TYPE_O = 4
Private Const TYPE_S = 5
Private Const TYPE_COUNT = 6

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
Private mRENTER_CODE As String
Private mDATA_TYPE As String
Private mDATA_TYPE_NAME As String

Private REPORT_NAME As String
Private flaglastrec As Boolean
Private flgsave_pr_Head As Boolean
Private mOverleyY As Double
Private mSumRent() As Double
Private mSumDrive() As Double
Private mSumDiscount() As Double
Private mSumVat() As Double
Private mSumExVat() As Double
Private mSumInGroup() As Double

Private mTotalRent(0 To TYPE_COUNT - 1) As Double
Private mTotalDrive(0 To TYPE_COUNT - 1) As Double
Private mTotalDiscount(0 To TYPE_COUNT - 1) As Double
Private mTotalVat(0 To TYPE_COUNT - 1) As Double
Private mTotalExVat(0 To TYPE_COUNT - 1) As Double
Private mTotalGroup(0 To 5) As Double
Private mReportCondition As String

Private iEPageCount() As Integer
Private typePageCount As Integer
Private rentCodePage As String
Private cRentOrgcode As String
Private cRentOrgName As String
Private ctmpRentOrgCode As String
Private ctmpRentOrgName As String
Private groupCount As Integer

Private Const COL_COUNT = 52
Private Type tEquip
   RenterID As String
   RenterCode As String
   RenterName As String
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
   sRenterType As String
End Type

Private Type tEquipRentInfo
   nRowCount As Long
   aEquip() As tEquip
End Type

Private mEquipRent As tEquipRentInfo

Public Property Let LET_REPORT_NAME(pValue As String)
   REPORT_NAME = pValue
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

Public Property Let RENTER_CODE(pValue As String)
   mRENTER_CODE = pValue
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
   
   pformat = "^!0|^100|^68|^50|^50|^50|^50|^50|^50|^50|^57|^50|^50         |^50|^54|^74|^3          |^93|^90|^81|^81|^93|^81|^100|^!75;"
   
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
   If Not flgsave_pr_Head Then
      If mVSP.SaveFile Then
         If Not mVSP.CancelPrintFile Then mVSP.CancelPrintFile = True
      End If
   End If
   Dim pcol() As Long
   If cRentOrgcode <> ctmpRentOrgCode Then
'     If ctmpRentOrgCode = "" Then
      groupCount = groupCount + 1
      iEPageCount(groupCount) = iEPageCount(groupCount) + 1
   Else
      iEPageCount(groupCount) = iEPageCount(groupCount) + 1
   End If
   mOverleyY = mVSP.currentY
   If frmEMSS225.cboMonth(53).Text <> "" And frmEMSS225.cboMonth(54).Text <> "" And frmEMSS225.cboMonth(53).Text <> frmEMSS225.cboMonth(54).Text Then
      Call PrintHeaderGlobal(mVSP, REPORT_NAME, gCurrBudgetEquipDesc & " " & "ปีงบประมาณ " & mBUDGET_YEAR & " ( " & frmEMSS225.cboMonth(53).Text & " " & frmEMSS225.txtYear(53).Text & " - " & frmEMSS225.cboMonth(54).Text & " " & frmEMSS225.txtYear(54).Text & " )", GetServerUserDate(True), , , , "<25|^50|>25;")
   ElseIf frmEMSS225.cboMonth(53).Text <> "" Then
      Call PrintHeaderGlobal(mVSP, REPORT_NAME, gCurrBudgetEquipDesc & " " & "ปีงบประมาณ " & mBUDGET_YEAR & " ( " & frmEMSS225.cboMonth(53).Text & " " & frmEMSS225.txtYear(53).Text & " )", GetServerUserDate(True))
   Else
      Call PrintHeaderGlobal(mVSP, REPORT_NAME, gCurrBudgetEquipDesc & " " & "ปีงบประมาณ " & mBUDGET_YEAR & " ( ตุลาคม " & CStr(val(mBUDGET_YEAR) - 1) & " - กันยายน" & CStr(val(mBUDGET_YEAR)) & " )", GetServerUserDate(True), , , , "<25|^50|>25;")
   End If
   mVSP.TableBorder = tbNone
   Call mVSP.AddTable_MAdj("<100|;", mReportCondition & "|;", pcol, "")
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

Private Function E2_RepEMSR216_2() As Boolean
On Error GoTo ErrHandle
Dim pSASDIN As Long
Dim pSASDOUT As Long
Dim sData As String
Dim sRow As Long
Dim i As Long
Dim pMsg As String
Dim cls As clsPipeData
Dim pRentOrgCode As String
Dim pTmpRentOrgCode As String

   E2_RepEMSR216_2 = False
   
   typePageCount = 0

   pSASDIN = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASDIN) Then GoTo BEFORE_EXIT
   
   mReportCondition = "เงื่อนไข : "
   If mORG_CODE_FR <> gConstOrgFormat And mORG_CODE_TO <> gConstOrgFormat And mORG_CODE_FR <> mORG_CODE_TO Then
      mReportCondition = mReportCondition & "ศูนย์เครื่องจักรกล จาก " & mORG_CODE_FR & " " & frmEMSS225.txtOrgName(53).Text
      mReportCondition = mReportCondition & " ถึง " & mORG_CODE_TO & " " & frmEMSS225.txtOrgName(54).Text & ", "
   ElseIf mORG_CODE_FR <> gConstOrgFormat Then
      mReportCondition = mReportCondition & "ศูนย์เครื่องจักรกล " & mORG_CODE_FR & " " & frmEMSS225.txtOrgName(53).Text & ", "
   End If
   
   mReportCondition = mReportCondition & "แสดงรายงานตาม ผู้เช่า, "
   
   If frmEMSS225.cboRenterType(51).Text <> "" Then
      mReportCondition = mReportCondition & "ประเภทผู้เช่า " & frmEMSS225.cboRenterType(51).Text & ", "
   End If
   
   If frmEMSS225.txtRenterName(51).Text <> "" Then
      mReportCondition = mReportCondition & "ชื่อผู้เช่า " & frmEMSS225.txtRenterName(51).Text & ", "
   End If
   
   mReportCondition = mReportCondition & mDATA_TYPE_NAME
   
   ' *** input Data ***
   mSERVICE_OPTION_1 = "2" ' Hard Code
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
      If mRENTER_CODE <> "" Then
         If Not SASDAddVar(gSASc, pSASDIN, "RENTER_CODE", mRENTER_CODE) Then GoTo BEFORE_EXIT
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
         .RenterID = cls.GetValue(i)
         .RenterCode = cls.GetValue(i)
         .RenterName = cls.GetValue(i)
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
         .sRenterType = cls.GetValue(i)
         
         pRentOrgCode = .RenterCode
         If pRentOrgCode <> pTmpRentOrgCode Then typePageCount = typePageCount + 1
         pTmpRentOrgCode = pRentOrgCode

      End With
   
   Next i

   E2_RepEMSR216_2 = True
  
BEFORE_EXIT:
   Call gSASc.SASDFree(pSASDIN)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "E2_RepEMSR216_2")
   Err.Raise gErrhandler.LastErrNo, "E2_RepEMSR216_2", gErrhandler.LastErrMsg
   Resume
End Function

Public Function PrintReport_Old() As Boolean
On Error GoTo ErrHandle
   Dim i As Long: Dim j As Long: Dim k As Long
   Dim pCurY As Long
   Dim pformat As String: Dim pData As String
   Dim pcol() As Long
   Dim recordCount As Long
   Dim pRentOrgCode As String: Dim pRentOrgName As String: Dim pTmpRentOrgCode As String
   
   
   '  *** ค่าเช่า
   Dim pTotRentW As Double: Dim pTotRentM As Double
   Dim pTotRentC As Double: Dim pTotRentV As Double
   Dim pTotRentO As Double: Dim pTotRentS As Double
   Dim pSumTotRent As Double 'รวมค่าเช่า (รวมเล็ก)
   
   ' *** ค่าเช่าพนักงานขับ/ควบคุม
   Dim pTotDriveW As Double: Dim pTotDriveM As Double
   Dim pTotDriveC As Double: Dim pTotDriveV As Double
   Dim pTotDriveO As Double: Dim pTotDriveS As Double
   Dim pSumTotDrive As Double ' รวมค่าเช่าพนักงานขับควบคุม
   
   ' *** รวมเฉพาะค่าเช่าพนักงานขับควบคุมแต่ละประเภท
   Dim pTotDriveWonly As Double: Dim pTotDriveMonly As Double
   Dim pTotDriveConly As Double: Dim pTotDriveVonly As Double
   Dim pTotDriveOonly As Double: Dim pTotDriveSonly As Double
   
   Dim pSumTotRentW As Double: Dim pSumTotRentM As Double
   Dim pSumTotRentC As Double: Dim pSumTotRentV As Double
   Dim pSumTotRentO As Double: Dim pSumTotRentS As Double
   Dim pBigSumTotRent As Double 'รวมใหญ่ ค่าเช่า (รวมใหญ่)

   Dim pBigSumTotDrive As Double ' รวมใหญ่ ค่าเช่าพนักงานขับควบคุม (รวมใหญ่)
   
   ' รวม ค่าเช่าแต่ล่ะประเภท + พนักงานขับควบคุมแต่ละประเภท
   Dim pSumTotRentW_TotDriveW As Double: Dim pSumTotRentM_TotDriveM As Double
   Dim pSumTotRentC_TotDriveC As Double: Dim pSumTotRentV_TotDriveV As Double
   Dim pSumTotRentO_TotDriveO As Double: Dim pSumTotRentS_TotDriveS As Double
   Dim pBigSumTotRent_TotDrive As Double
   
   ' *** รวมเฉพาะ ยอดรวม ส่วนลด แต่ละประเภท ***
   Dim pTotDiscountW As Double: Dim pTotDiscountM As Double
   Dim pTotDiscountC As Double: Dim pTotDiscountV As Double
   Dim pTotDiscountO As Double: Dim pTotDiscountS As Double
   
   Dim pSumTotDiscountW As Double: Dim pSumTotDiscountM As Double
   Dim pSumTotDiscountC As Double: Dim pSumTotDiscountV As Double
   Dim pSumTotDiscountO As Double: Dim pSumTotDiscountS As Double
   
   ' *** รวมเฉพาะ ยอดรวม Vat แต่ละประเภท ***
   Dim pTotVatW As Double: Dim pTotVatM As Double
   Dim pTotVatC As Double: Dim pTotVatV As Double
   Dim pTotVatO As Double: Dim pTotVatS As Double
   
   Dim pSumTotVatW As Double: Dim pSumTotVatM As Double
   Dim pSumTotVatC As Double: Dim pSumTotVatV As Double
   Dim pSumTotVatO As Double: Dim pSumTotVatS As Double
   
   ' *** รวมเฉพาะ ยอดรวมค่าเช่า (ไม่รวม Vat) แต่ละประเภท ***
   Dim pTotExcVatW As Double: Dim pTotExcVatM As Double
   Dim pTotExcVatC As Double: Dim pTotExcVatV As Double
   Dim pTotExcVatO As Double: Dim pTotExcVatS As Double
   Dim pSumTotExcVat As Double
   
   Dim pSumTotExcVatW As Double: Dim pSumTotExcVatM As Double
   Dim pSumTotExcVatC As Double: Dim pSumTotExcVatV As Double
   Dim pSumTotExcVatO As Double: Dim pSumTotExcVatS As Double
   
   ' *****************************************************************************************
   Dim pSumGroupTotRentW As Double: Dim pSumGroupTotRentM As Double
   Dim pSumGroupTotRentC As Double: Dim pSumGroupTotRentV As Double
   Dim pSumGroupTotRentO As Double: Dim pSumGroupTotRentS As Double
   Dim pSumGroupTotRent As Double
   
   Dim pBigSumGroupTotRent As Double
   
   Dim pSumTotGroupDrive As Double
   Dim pBigSumGroupTotDrive As Double
   
   Dim pTotGroupDriveWonly As Double: Dim pTotGroupDriveMonly As Double
   Dim pTotGroupDriveConly As Double: Dim pTotGroupDriveVonly As Double
   Dim pTotGroupDriveOonly As Double: Dim pTotGroupDriveSonly As Double
   
   Dim pSumGroupTotDiscountW As Double: Dim pSumGroupTotDiscountM As Double
   Dim pSumGroupTotDiscountC As Double: Dim pSumGroupTotDiscountV As Double
   Dim pSumGroupTotDiscountO As Double: Dim pSumGroupTotDiscountS As Double
   
   Dim pSumGroupTotVatW As Double: Dim pSumGroupTotVatM As Double
   Dim pSumGroupTotVatC As Double: Dim pSumGroupTotVatV As Double
   Dim pSumGroupTotVatO As Double: Dim pSumGroupTotVatS As Double
   
   Dim pSumGroupTotExcVatW As Double: Dim pSumGroupTotExcVatM As Double
   Dim pSumGroupTotExcVatC As Double: Dim pSumGroupTotExcVatV As Double
   Dim pSumGroupTotExcVatO As Double: Dim pSumGroupTotExcVatS As Double
   
   Dim pSumGroupTotRentW_TotDriveW As Double: Dim pSumGroupTotRentM_TotDriveM As Double
   Dim pSumGroupTotRentC_TotDriveC As Double: Dim pSumGroupTotRentV_TotDriveV As Double
   Dim pSumGroupTotRentO_TotDriveO As Double: Dim pSumGroupTotRentS_TotDriveS As Double
   Dim pBigSumGroupTotRent_TotDrive As Double
   
   Dim pSumGroupTotExcVatW_TotVatW As Double: Dim pSumGroupTotExcVatM_TotVatM As Double
   Dim pSumGroupTotExcVatC_TotVatC As Double: Dim pSumGroupTotExcVatV_TotVatV As Double
   Dim pSumGroupTotExcVatO_TotVatO As Double: Dim pSumGroupTotExcVatS_TotVatS As Double
   
   ' *** Sum รวมใหญ่ ***
   Dim pSumFinalTotRentW As Double: Dim pSumFinalTotRentM As Double
   Dim pSumFinalTotRentC As Double: Dim pSumFinalTotRentV As Double
   Dim pSumFinalTotRentO As Double: Dim pSumFinalTotRentS As Double
   
   Dim pSumFinalTotRentDriveW As Double: Dim pSumFinalTotRentDriveM As Double
   Dim pSumFinalTotRentDriveC As Double: Dim pSumFinalTotRentDriveV As Double
   Dim pSumFinalTotRentDriveO As Double: Dim pSumFinalTotRentDriveS As Double
   
   Dim pSumFinalTotDiscountW As Double: Dim pSumFinalTotDiscountM As Double
   Dim pSumFinalTotDiscountC As Double: Dim pSumFinalTotDiscountV As Double
   Dim pSumFinalTotDiscountO As Double: Dim pSumFinalTotDiscountS As Double
   
   Dim pSumFinalTotVatW As Double: Dim pSumFinalTotVatM As Double
   Dim pSumFinalTotVatC As Double: Dim pSumFinalTotVatV As Double
   Dim pSumFinalTotVatO As Double: Dim pSumFinalTotVatS As Double
   
   Dim pSumFinalTotExcVatW As Double: Dim pSumFinalTotExcVatM As Double
   Dim pSumFinalTotExcVatC As Double: Dim pSumFinalTotExcVatV As Double
   Dim pSumFinalTotExcVatO As Double: Dim pSumFinalTotExcVatS As Double
   
   Dim texHi As Double
   
   PrintReport_Old = False
   If Not E2_RepEMSR216_2 Then GoTo BEFORE_EXIT
   
   ReDim iEPageCount(typePageCount) As Integer
   groupCount = 0
      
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
      j = j + 1
      pRentOrgCode = mEquipRent.aEquip(i).RenterCode
      pRentOrgName = mEquipRent.aEquip(i).RenterName
      
      cRentOrgcode = pRentOrgCode
      If i = 0 Then
         ' ****  บรรทัด รวมรายการ  ****
         pData = "ผู้เช่า : " & pRentOrgCode & " [" & pRentOrgName & "]"
         pData = pData & "|" & ""
         pData = pData & ";"
      
         pCurY = .currentY
         
         pformat = "<100|;"
         
         .TableBorder = tbAll

         mVSP.AddTable pformat, "", pData, pcol()
         flgsave_pr_Head = False
 
         pTmpRentOrgCode = pRentOrgCode
         ctmpRentOrgCode = pTmpRentOrgCode
         
      Else
      If pRentOrgCode <> pTmpRentOrgCode Then
      
      
         ' ****  บรรทัด รวมรายการ  ****
         pBigSumGroupTotRent = pSumGroupTotRentW + pSumGroupTotRentM + pSumGroupTotRentC + pSumGroupTotRentV + pSumGroupTotRentO + pSumGroupTotRentS

         pData = "รวม " & j & " รายการ"
         pData = pData & "|"
         pData = pData & "|" & Format_Number(pSumGroupTotRentW)
         pData = pData & "|" & Format_Number(pSumGroupTotRentM)
         pData = pData & "|" & Format_Number(pSumGroupTotRentC)
         pData = pData & "|" & Format_Number(pSumGroupTotRentV)
         pData = pData & "|" & Format_Number(pSumGroupTotRentO)
         pData = pData & "|" & Format_Number(pSumGroupTotRentS)
         pData = pData & "|" & Format_Number(pBigSumGroupTotRent)
         pData = pData & "|" & Format_Number(pBigSumGroupTotDrive)
         pData = pData & ";"
                     
         pCurY = .currentY

         pformat = ">853|>3|>93|>90|>81|>81|>93|>81|>100|>75;"
          
         texHi = 0
         Call CalTable(mVSP, pcol, pformat, pData, texHi)
         Call ChkNewPage(texHi)

         mVSP.AddTable pformat, "", pData, pcol(), , , , , False
'         flgsave_pr_Head = True

         ' *** สำหรับ Sum รวมใหญ่
         pSumFinalTotRentW = pSumFinalTotRentW + pSumGroupTotRentW
         pSumFinalTotRentM = pSumFinalTotRentM + pSumGroupTotRentM
         pSumFinalTotRentC = pSumFinalTotRentC + pSumGroupTotRentC
         pSumFinalTotRentV = pSumFinalTotRentV + pSumGroupTotRentV
         pSumFinalTotRentO = pSumFinalTotRentO + pSumGroupTotRentO
         pSumFinalTotRentS = pSumFinalTotRentS + pSumGroupTotRentS
         
         j = 1 ' *** Clear Data เพื่อผู้เช่ารายต่อๆไป
         pSumGroupTotRentW = 0
         pSumGroupTotRentM = 0
         pSumGroupTotRentC = 0
         pSumGroupTotRentV = 0
         pSumGroupTotRentO = 0
         pSumGroupTotRentS = 0
         pBigSumGroupTotRent = 0
         pBigSumGroupTotDrive = 0
         

' ****  บรรทัด รวมค่าเช่าและค่าพนักงานขับ/ควบคุม  ****
         'pBigSumTotRent = pSumTotRentW + pSumTotRentM + pSumTotRentC + pSumTotRentV + pSumTotRentO + pSumTotRentS
         pSumGroupTotRentW_TotDriveW = pSumGroupTotRentW + pTotGroupDriveWonly
         pSumGroupTotRentM_TotDriveM = pSumGroupTotRentM + pTotGroupDriveMonly
         pSumGroupTotRentC_TotDriveC = pSumGroupTotRentC + pTotGroupDriveConly
         pSumGroupTotRentV_TotDriveV = pSumGroupTotRentV + pTotGroupDriveVonly
         pSumGroupTotRentO_TotDriveO = pSumGroupTotRentO + pTotGroupDriveOonly
         pSumGroupTotRentS_TotDriveS = pSumGroupTotRentS + pTotGroupDriveSonly

         pBigSumGroupTotRent_TotDrive = pSumGroupTotRentW_TotDriveW + pSumGroupTotRentM_TotDriveM + pSumGroupTotRentC_TotDriveC + pSumGroupTotRentV_TotDriveV + pSumGroupTotRentO_TotDriveO + pSumGroupTotRentS_TotDriveS

         pData = "รวมค่าเช่าและค่าพนักงานขับ/ควบคุม"
         pData = pData & "|"
         pData = pData & "|" & Format_Number(pSumGroupTotRentW + pTotGroupDriveWonly)
         pData = pData & "|" & Format_Number(pSumGroupTotRentM + pTotGroupDriveMonly)
         pData = pData & "|" & Format_Number(pSumGroupTotRentC + pTotGroupDriveConly)
         pData = pData & "|" & Format_Number(pSumGroupTotRentV + pTotGroupDriveVonly)
         pData = pData & "|" & Format_Number(pSumGroupTotRentO + pTotGroupDriveOonly)
         pData = pData & "|" & Format_Number(pSumGroupTotRentS + pTotGroupDriveSonly)
         pData = pData & "|" & Format_Number(pBigSumGroupTotRent_TotDrive)
         pData = pData & "|" & " "
         pData = pData & ";"
   
         pCurY = .currentY
         
         texHi = 0
         Call CalTable(mVSP, pcol, pformat, pData, texHi)
         Call ChkNewPage(texHi)

         mVSP.AddTable pformat, "", pData, pcol(), , , , , False
'         flgsave_pr_Head = True

        ' *** สำหรับ Sum รวมใหญ่ ***
        pSumFinalTotRentDriveW = pSumFinalTotRentDriveW + (pSumGroupTotRentW + pTotGroupDriveWonly)
        pSumFinalTotRentDriveM = pSumFinalTotRentDriveM + (pSumGroupTotRentM + pTotGroupDriveMonly)
        pSumFinalTotRentDriveC = pSumFinalTotRentDriveC + (pSumGroupTotRentC + pTotGroupDriveConly)
        pSumFinalTotRentDriveV = pSumFinalTotRentDriveV + (pSumGroupTotRentV + pTotGroupDriveVonly)
        pSumFinalTotRentDriveO = pSumFinalTotRentDriveO + (pSumGroupTotRentO + pTotGroupDriveOonly)
        pSumFinalTotRentDriveS = pSumFinalTotRentDriveS + (pSumGroupTotRentS + pTotGroupDriveSonly)

        ' *** Clear Data เพื่อ ผู้เช่ารายต่อไป
        pSumGroupTotRentW_TotDriveW = 0
        pSumGroupTotRentM_TotDriveM = 0
        pSumGroupTotRentC_TotDriveC = 0
        pSumGroupTotRentV_TotDriveV = 0
        pSumGroupTotRentO_TotDriveO = 0
        pSumGroupTotRentS_TotDriveS = 0
        pTotGroupDriveWonly = 0
        pTotGroupDriveMonly = 0
        pTotGroupDriveConly = 0
        pTotGroupDriveVonly = 0
        pTotGroupDriveOonly = 0
        pTotGroupDriveSonly = 0
        pSumGroupTotRentW = 0
        pSumGroupTotRentM = 0
        pSumGroupTotRentC = 0
        pSumGroupTotRentV = 0
        pSumGroupTotRentO = 0
        pSumGroupTotRentS = 0
        pBigSumGroupTotRent_TotDrive = 0


   ' ****  บรรทัด รวมส่วนลด  ****
         pData = "รวมส่วนลด"
         pData = pData & "|"
         pData = pData & "|" & Format_Number(pSumGroupTotVatW)
         pData = pData & "|" & Format_Number(pSumGroupTotVatM)
         pData = pData & "|" & Format_Number(pSumGroupTotVatC)
         pData = pData & "|" & Format_Number(pSumGroupTotVatV)
         pData = pData & "|" & Format_Number(pSumGroupTotVatO)
         pData = pData & "|" & Format_Number(pSumGroupTotVatS)
         pData = pData & "|" & " "
         pData = pData & "|" & " "
         pData = pData & ";"
         
         pCurY = .currentY
         
         texHi = 0
         Call CalTable(mVSP, pcol, pformat, pData, texHi)
         Call ChkNewPage(texHi)

         mVSP.AddTable pformat, "", pData, pcol(), , , , , False
'         flgsave_pr_Head = True

         ' *** สำหรับ Sum รวมใหญ่ ***
         pSumFinalTotDiscountW = pSumFinalTotDiscountW + pSumGroupTotDiscountW
         pSumFinalTotDiscountM = pSumFinalTotDiscountM + pSumGroupTotDiscountM
         pSumFinalTotDiscountC = pSumFinalTotDiscountC + pSumGroupTotDiscountC
         pSumFinalTotDiscountV = pSumFinalTotDiscountV + pSumGroupTotDiscountV
         pSumFinalTotDiscountO = pSumFinalTotDiscountO + pSumGroupTotDiscountO
         pSumFinalTotDiscountS = pSumFinalTotDiscountS + pSumGroupTotDiscountS
         
         pSumFinalTotVatW = pSumFinalTotVatW + pSumGroupTotVatW
         pSumFinalTotVatM = pSumFinalTotVatM + pSumGroupTotVatM
         pSumFinalTotVatC = pSumFinalTotVatC + pSumGroupTotVatC
         pSumFinalTotVatV = pSumFinalTotVatV + pSumGroupTotVatV
         pSumFinalTotVatO = pSumFinalTotVatO + pSumGroupTotVatO
         pSumFinalTotVatS = pSumFinalTotVatS + pSumGroupTotVatS

         ' *** Clear Data เพื่อ ผู้เช่ารายต่อไป
         pSumGroupTotDiscountW = 0
         pSumGroupTotDiscountM = 0
         pSumGroupTotDiscountC = 0
         pSumGroupTotDiscountV = 0
         pSumGroupTotDiscountO = 0
         pSumGroupTotDiscountS = 0

         pSumGroupTotVatW = 0
         pSumGroupTotVatM = 0
         pSumGroupTotVatC = 0
         pSumGroupTotVatV = 0
         pSumGroupTotVatO = 0
         pSumGroupTotVatS = 0



   ' ****  บรรทัด รวม Vat 7%  ****
         pSumGroupTotExcVatW_TotVatW = pSumGroupTotVatW + pSumGroupTotExcVatW
         pSumGroupTotExcVatM_TotVatM = pSumGroupTotVatM + pSumGroupTotExcVatM
         pSumGroupTotExcVatC_TotVatC = pSumGroupTotVatC + pSumGroupTotExcVatC
         pSumGroupTotExcVatV_TotVatV = pSumGroupTotVatV + pSumGroupTotExcVatV
         pSumGroupTotExcVatO_TotVatO = pSumGroupTotVatO + pSumGroupTotExcVatO
         pSumGroupTotExcVatS_TotVatS = pSumGroupTotVatS + pSumGroupTotExcVatS
   
         pData = "รวม Vat 7%"
         pData = pData & "|"
         pData = pData & "|" & Format_Number(pSumGroupTotExcVatW_TotVatW)
         pData = pData & "|" & Format_Number(pSumGroupTotExcVatM_TotVatM)
         pData = pData & "|" & Format_Number(pSumGroupTotExcVatC_TotVatC)
         pData = pData & "|" & Format_Number(pSumGroupTotExcVatV_TotVatV)
         pData = pData & "|" & Format_Number(pSumGroupTotExcVatO_TotVatO)
         pData = pData & "|" & Format_Number(pSumGroupTotExcVatS_TotVatS)
         pData = pData & "|" & Format_Number(pSumGroupTotExcVatW_TotVatW + pSumGroupTotExcVatM_TotVatM + pSumGroupTotExcVatC_TotVatC + pSumGroupTotExcVatV_TotVatV + pSumGroupTotExcVatO_TotVatO + pSumGroupTotExcVatS_TotVatS)
         pData = pData & "|" & " "
         pData = pData & ";"
         
         pCurY = .currentY
         
         texHi = 0
         Call CalTable(mVSP, pcol, pformat, pData, texHi)
         Call ChkNewPage(texHi)

         mVSP.AddTable pformat, "", pData, pcol(), , , , , False
'         flgsave_pr_Head = True

         ' *** สำหรับ Sum รวมใหญ่ ***
         pSumFinalTotExcVatW = pSumGroupTotExcVatW_TotVatW
         pSumFinalTotExcVatM = pSumGroupTotExcVatM_TotVatM
         pSumFinalTotExcVatC = pSumGroupTotExcVatC_TotVatC
         pSumFinalTotExcVatV = pSumGroupTotExcVatV_TotVatV
         pSumFinalTotExcVatO = pSumGroupTotExcVatO_TotVatO
         pSumFinalTotExcVatS = pSumGroupTotExcVatS_TotVatS
      
         ' *** Clear Data เพื่อ ผู้เช่ารายต่อไป
         pSumGroupTotExcVatW_TotVatW = 0
         pSumGroupTotExcVatM_TotVatM = 0
         pSumGroupTotExcVatC_TotVatC = 0
         pSumGroupTotExcVatV_TotVatV = 0
         pSumGroupTotExcVatO_TotVatO = 0
         pSumGroupTotExcVatS_TotVatS = 0
         pSumGroupTotVatW = 0
         pSumGroupTotVatM = 0
         pSumGroupTotVatC = 0
         pSumGroupTotVatV = 0
         pSumGroupTotVatO = 0
         pSumGroupTotVatS = 0
         pSumGroupTotExcVatW = 0
         pSumGroupTotExcVatM = 0
         pSumGroupTotExcVatC = 0
         pSumGroupTotExcVatV = 0
         pSumGroupTotExcVatO = 0
         pSumGroupTotExcVatS = 0
      
         .NewPage
         ' ****  บรรทัด รวมรายการ  ****
         pData = "ผู้เช่า : " & pRentOrgCode & " [" & pRentOrgName & "]"
         pData = pData & "|" & ""
         pData = pData & ";"

         pCurY = .currentY

         pformat = "<100|;"
         
         .TableBorder = tbAll
         
         texHi = 0
         Call CalTable(mVSP, pcol, pformat, pData, texHi)
         Call ChkNewPage(texHi)

         mVSP.AddTable pformat, "", pData, pcol()
'         flgsave_pr_Head = True

         pTmpRentOrgCode = pRentOrgCode
      End If
   End If
         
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
      pSumGroupTotExcVatW = pSumTotExcVatW + pTotExcVatW 'For Group
      pTotExcVatM = Format_Number(mEquipRent.aEquip(i).TotExcVatM, 2, False)
      pData = pData & "|" & Format_Number(pTotExcVatM)
      pSumTotExcVatM = pSumTotExcVatM + pTotExcVatM
      pSumGroupTotExcVatM = pSumTotExcVatM + pTotExcVatM 'For Group
      pTotExcVatC = Format_Number(mEquipRent.aEquip(i).TotExcVatC, 2, False)
      pData = pData & "|" & Format_Number(pTotExcVatC)
      pSumTotExcVatC = pSumTotExcVatC + pTotExcVatC
      pSumGroupTotExcVatC = pSumTotExcVatC + pTotExcVatC 'For Group
      pTotExcVatV = Format_Number(mEquipRent.aEquip(i).TotExcVatV, 2, False)
      pData = pData & "|" & Format_Number(pTotExcVatV)
      pSumTotExcVatV = pSumTotExcVatV + pTotExcVatV
      pSumGroupTotExcVatV = pSumTotExcVatV + pTotExcVatV 'For Group
      pTotExcVatO = Format_Number(mEquipRent.aEquip(i).TotExcVatO, 2, False)
      pData = pData & "|" & Format_Number(pTotExcVatO)
      pSumTotExcVatO = pSumTotExcVatO + pTotExcVatO
      pSumGroupTotExcVatO = pSumTotExcVatO + pTotExcVatO 'For Group
      pTotExcVatS = Format_Number(mEquipRent.aEquip(i).TotExcVatS, 2, False)
      pData = pData & "|" & Format_Number(pTotExcVatS)
      pSumTotExcVatS = pSumTotExcVatS + pTotExcVatS
      pSumGroupTotExcVatS = pSumTotExcVatS + pTotExcVatS 'For Group
      
      pSumTotExcVat = pTotExcVatW + pTotExcVatM + pTotExcVatC + pTotExcVatV + pTotExcVatO + pTotExcVatS
      pData = pData & "|" & Format_Number(pSumTotExcVat)
      
      pTotRentW = CDbl(Format_Number(mEquipRent.aEquip(i).TotRentW, 2, False))
      pSumGroupTotRentW = pSumGroupTotRentW + pTotRentW 'For Sum Group
      pSumTotRentW = pSumTotRentW + pTotRentW 'For Sum Final
      pTotRentM = CDbl(Format_Number(mEquipRent.aEquip(i).TotRentM, 2, False))
      pSumGroupTotRentM = pSumGroupTotRentM + pTotRentM 'For Sum Group
      pSumTotRentM = pSumTotRentM + pTotRentM
      pTotRentC = CDbl(Format_Number(mEquipRent.aEquip(i).TotRentC, 2, False))
      pSumGroupTotRentC = pSumGroupTotRentC + pTotRentC 'For Sum Group
      pSumTotRentC = pSumTotRentC + pTotRentC
      pTotRentV = CDbl(Format_Number(mEquipRent.aEquip(i).TotRentV, 2, False))
      pSumGroupTotRentV = pSumGroupTotRentV + pTotRentV 'For Sum Group
      pSumTotRentV = pSumTotRentV + pTotRentV
      pTotRentO = CDbl(Format_Number(mEquipRent.aEquip(i).TotRentO, 2, False))
      pSumGroupTotRentO = pSumGroupTotRentO + pTotRentO 'For Sum Group
      pSumTotRentO = pSumTotRentO + pTotRentO
      pTotRentS = CDbl(Format_Number(mEquipRent.aEquip(i).TotRentS, 2, False))
      pSumGroupTotRentS = pSumGroupTotRentS + pTotRentS 'For Sum Group
      pSumTotRentS = pSumTotRentS + pTotRentS
      
      pSumTotRent = pTotRentW + pTotRentM + pTotRentC + pTotRentV + pTotRentO + pTotRentS
      pSumGroupTotRent = pTotRentW + pTotRentM + pTotRentC + pTotRentV + pTotRentO + pTotRentS
'      pData = pData & "|" & Format_Number(pSumTotRent)
      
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
      
      ' *** For Group ***
      pTotGroupDriveWonly = pTotDriveWonly + pTotDriveW
      pTotGroupDriveMonly = pTotDriveMonly + pTotDriveM
      pTotGroupDriveConly = pTotDriveConly + pTotDriveC
      pTotGroupDriveVonly = pTotDriveVonly + pTotDriveV
      pTotGroupDriveOonly = pTotDriveOonly + pTotDriveO
      pTotGroupDriveSonly = pTotDriveSonly + pTotDriveS
      
      pSumTotDrive = pTotDriveW + pTotDriveM + pTotDriveC + pTotDriveV + pTotDriveO + pTotDriveS
      pBigSumTotDrive = pBigSumTotDrive + pSumTotDrive
      
      pSumTotGroupDrive = pTotDriveW + pTotDriveM + pTotDriveC + pTotDriveV + pTotDriveO + pTotDriveS 'For Group
      pBigSumGroupTotDrive = pBigSumTotDrive + pSumTotDrive 'For Group
      
      
      pData = pData & "|" & Format_Number(pSumTotDrive)
          
      pData = pData & ";"
      
      pCurY = .currentY

      pformat = "!0|^100|^68|>50|>50|>50|>50|>50|>50|>50|>57|>50|>50          |>50|>54|>74|>3            |>93|>90|>81|>81|>93|>81|>100|>75;"
   
      texHi = 0
      Call CalTable(mVSP, pcol, pformat, pData, texHi)
      Call ChkNewPage(texHi)
      
      mVSP.AddTable pformat, "", pData, pcol(), , , , , False
''      flgsave_pr_Head = True

      
      ' *** วนเก็บส่วนลด ***
      pTotDiscountW = Format_Number(mEquipRent.aEquip(i).TotDiscountW, 2)
      pTotDiscountM = 0
      pTotDiscountC = Format_Number(mEquipRent.aEquip(i).TotDiscountC, 2)
      pTotDiscountV = Format_Number(mEquipRent.aEquip(i).TotDiscountV, 2)
      pTotDiscountO = Format_Number(mEquipRent.aEquip(i).TotDiscountO, 2)
      pTotDiscountS = Format_Number(mEquipRent.aEquip(i).TotDiscountS, 2)

      pSumTotDiscountW = pSumTotDiscountW + pTotDiscountW
      pSumTotDiscountM = pSumTotDiscountM + pTotDiscountM
      pSumTotDiscountC = pSumTotDiscountC + pTotDiscountC
      pSumTotDiscountV = pSumTotDiscountV + pTotDiscountV
      pSumTotDiscountO = pSumTotDiscountO + pTotDiscountO
      pSumTotDiscountS = pSumTotDiscountS + pTotDiscountS
      
      pSumGroupTotDiscountW = pSumGroupTotDiscountW + pTotDiscountW
      pSumGroupTotDiscountM = pSumGroupTotDiscountM + pTotDiscountM
      pSumGroupTotDiscountC = pSumGroupTotDiscountC + pTotDiscountC
      pSumGroupTotDiscountV = pSumGroupTotDiscountV + pTotDiscountV
      pSumGroupTotDiscountO = pSumGroupTotDiscountO + pTotDiscountO
      pSumGroupTotDiscountS = pSumGroupTotDiscountS + pTotDiscountS
      
      ' *** เก็บค่า ยอดรวม Vat และ ค่าเช่า(ไม่รวม Vat) ***
      pTotVatW = Format_Number(mEquipRent.aEquip(i).TotVatW, 2)
      pSumTotVatW = pSumTotVatW + pTotVatW
      pSumGroupTotVatW = pSumTotVatW + pTotVatW 'For Group
      pTotVatM = 0
      pSumTotVatM = pSumTotVatM + pTotVatM
      pSumGroupTotVatM = pSumTotVatM + pTotVatM 'For Group
      pTotVatC = Format_Number(mEquipRent.aEquip(i).TotVatC, 2)
      pSumTotVatC = pSumTotVatC + pTotVatC
      pSumGroupTotVatC = pSumTotVatC + pTotVatC 'For Group
      pTotVatV = Format_Number(mEquipRent.aEquip(i).TotVatV, 2)
      pSumTotVatV = pSumTotVatV + pTotVatV
      pSumGroupTotVatV = pSumTotVatV + pTotVatV 'For Group
      pTotVatO = Format_Number(mEquipRent.aEquip(i).TotVatO, 2)
      pSumTotVatO = pSumTotVatO + pTotVatO
      pSumGroupTotVatO = pSumTotVatO + pTotVatO 'For Group
      pTotVatS = Format_Number(mEquipRent.aEquip(i).TotVatS, 2)
      pSumTotVatS = pSumTotVatS + pTotVatS
      pSumGroupTotVatS = pSumTotVatS + pTotVatS 'For Group
   Next i


' *********************************************** รวมยอดของ Group สุดท้าย **************************************************
      ' ****  บรรทัด รวมรายการ  ****
      pBigSumGroupTotRent = pSumGroupTotRentW + pSumGroupTotRentM + pSumGroupTotRentC + pSumGroupTotRentV + pSumGroupTotRentO + pSumGroupTotRentS

      pData = "รวม " & j & " รายการ"
      pData = pData & "|"
      pData = pData & "|" & Format_Number(pSumGroupTotRentW)
      pData = pData & "|" & Format_Number(pSumGroupTotRentM)
      pData = pData & "|" & Format_Number(pSumGroupTotRentC)
      pData = pData & "|" & Format_Number(pSumGroupTotRentV)
      pData = pData & "|" & Format_Number(pSumGroupTotRentO)
      pData = pData & "|" & Format_Number(pSumGroupTotRentS)
      pData = pData & "|" & Format_Number(pBigSumGroupTotRent)
      pData = pData & "|" & Format_Number(pBigSumGroupTotDrive)
      pData = pData & ";"
                  
      pCurY = .currentY
      pformat = ">853|>3|>93|>90|>81|>81|>93|>81|>100|>75;"
      
      texHi = 0
      Call CalTable(mVSP, pcol, pformat, pData, texHi)
      Call ChkNewPage(texHi)
      
      mVSP.AddTable pformat, "", pData, pcol(), , , , , False
'      flgsave_pr_Head = True

      ' *** สำหรับ Sum รวมใหญ่
      pSumFinalTotRentW = pSumFinalTotRentW + pSumGroupTotRentW
      pSumFinalTotRentM = pSumFinalTotRentM + pSumGroupTotRentM
      pSumFinalTotRentC = pSumFinalTotRentC + pSumGroupTotRentC
      pSumFinalTotRentV = pSumFinalTotRentV + pSumGroupTotRentV
      pSumFinalTotRentO = pSumFinalTotRentO + pSumGroupTotRentO
      pSumFinalTotRentS = pSumFinalTotRentS + pSumGroupTotRentS
      
      j = 1 ' *** Clear Data เพื่อผู้เช่ารายต่อๆไป
      pSumGroupTotRentW = 0
      pSumGroupTotRentM = 0
      pSumGroupTotRentC = 0
      pSumGroupTotRentV = 0
      pSumGroupTotRentO = 0
      pSumGroupTotRentS = 0
      pBigSumGroupTotRent = 0
      pBigSumGroupTotDrive = 0
      

' ****  บรรทัด รวมค่าเช่าและค่าพนักงานขับ/ควบคุม  ****
      'pBigSumTotRent = pSumTotRentW + pSumTotRentM + pSumTotRentC + pSumTotRentV + pSumTotRentO + pSumTotRentS
      pSumGroupTotRentW_TotDriveW = pSumGroupTotRentW + pTotGroupDriveWonly
      pSumGroupTotRentM_TotDriveM = pSumGroupTotRentM + pTotGroupDriveMonly
      pSumGroupTotRentC_TotDriveC = pSumGroupTotRentC + pTotGroupDriveConly
      pSumGroupTotRentV_TotDriveV = pSumGroupTotRentV + pTotGroupDriveVonly
      pSumGroupTotRentO_TotDriveO = pSumGroupTotRentO + pTotGroupDriveOonly
      pSumGroupTotRentS_TotDriveS = pSumGroupTotRentS + pTotGroupDriveSonly

      pBigSumGroupTotRent_TotDrive = pSumGroupTotRentW_TotDriveW + pSumGroupTotRentM_TotDriveM + pSumGroupTotRentC_TotDriveC + pSumGroupTotRentV_TotDriveV + pSumGroupTotRentO_TotDriveO + pSumGroupTotRentS_TotDriveS

      pData = "รวมค่าเช่าและค่าพนักงานขับ/ควบคุม"
      pData = pData & "|"
      pData = pData & "|" & Format_Number(pSumGroupTotRentW + pTotGroupDriveWonly)
      pData = pData & "|" & Format_Number(pSumGroupTotRentM + pTotGroupDriveMonly)
      pData = pData & "|" & Format_Number(pSumGroupTotRentC + pTotGroupDriveConly)
      pData = pData & "|" & Format_Number(pSumGroupTotRentV + pTotGroupDriveVonly)
      pData = pData & "|" & Format_Number(pSumGroupTotRentO + pTotGroupDriveOonly)
      pData = pData & "|" & Format_Number(pSumGroupTotRentS + pTotGroupDriveSonly)
      pData = pData & "|" & Format_Number(pBigSumGroupTotRent_TotDrive)
      pData = pData & "|" & " "
      pData = pData & ";"

      pCurY = .currentY

      texHi = 0
      Call CalTable(mVSP, pcol, pformat, pData, texHi)
      Call ChkNewPage(texHi)
      
      mVSP.AddTable pformat, "", pData, pcol(), , , , , False
'      flgsave_pr_Head = True

     ' *** สำหรับ Sum รวมใหญ่ ***
     pSumFinalTotRentDriveW = pSumFinalTotRentDriveW + (pSumGroupTotRentW + pTotGroupDriveWonly)
     pSumFinalTotRentDriveM = pSumFinalTotRentDriveM + (pSumGroupTotRentM + pTotGroupDriveMonly)
     pSumFinalTotRentDriveC = pSumFinalTotRentDriveC + (pSumGroupTotRentC + pTotGroupDriveConly)
     pSumFinalTotRentDriveV = pSumFinalTotRentDriveV + (pSumGroupTotRentV + pTotGroupDriveVonly)
     pSumFinalTotRentDriveO = pSumFinalTotRentDriveO + (pSumGroupTotRentO + pTotGroupDriveOonly)
     pSumFinalTotRentDriveS = pSumFinalTotRentDriveS + (pSumGroupTotRentS + pTotGroupDriveSonly)

     ' *** Clear Data เพื่อ ผู้เช่ารายต่อไป
     pSumGroupTotRentW_TotDriveW = 0
     pSumGroupTotRentM_TotDriveM = 0
     pSumGroupTotRentC_TotDriveC = 0
     pSumGroupTotRentV_TotDriveV = 0
     pSumGroupTotRentO_TotDriveO = 0
     pSumGroupTotRentS_TotDriveS = 0
     pTotGroupDriveWonly = 0
     pTotGroupDriveMonly = 0
     pTotGroupDriveConly = 0
     pTotGroupDriveVonly = 0
     pTotGroupDriveOonly = 0
     pTotGroupDriveSonly = 0
     pSumGroupTotRentW = 0
     pSumGroupTotRentM = 0
     pSumGroupTotRentC = 0
     pSumGroupTotRentV = 0
     pSumGroupTotRentO = 0
     pSumGroupTotRentS = 0
     pBigSumGroupTotRent_TotDrive = 0


' ****  บรรทัด รวมส่วนลด  ****
      pData = "รวมส่วนลด"
      pData = pData & "|"
      pData = pData & "|" & Format_Number(pSumGroupTotDiscountW)
      pData = pData & "|" & Format_Number(pSumGroupTotDiscountM)
      pData = pData & "|" & Format_Number(pSumGroupTotDiscountC)
      pData = pData & "|" & Format_Number(pSumGroupTotDiscountV)
      pData = pData & "|" & Format_Number(pSumGroupTotDiscountO)
      pData = pData & "|" & Format_Number(pSumGroupTotDiscountS)
      pData = pData & "|" & " "
      pData = pData & "|" & " "
      pData = pData & ";"
      
      pCurY = .currentY
      
      texHi = 0
      Call CalTable(mVSP, pcol, pformat, pData, texHi)
      Call ChkNewPage(texHi)

      mVSP.AddTable pformat, "", pData, pcol(), , , , , False
'      flgsave_pr_Head = True

      ' *** สำหรับ Sum รวมใหญ่ ***
      pSumFinalTotDiscountW = pSumFinalTotDiscountW + pSumGroupTotDiscountW
      pSumFinalTotDiscountM = pSumFinalTotDiscountM + pSumGroupTotDiscountM
      pSumFinalTotDiscountC = pSumFinalTotDiscountC + pSumGroupTotDiscountC
      pSumFinalTotDiscountV = pSumFinalTotDiscountV + pSumGroupTotDiscountV
      pSumFinalTotDiscountO = pSumFinalTotDiscountO + pSumGroupTotDiscountO
      pSumFinalTotDiscountS = pSumFinalTotDiscountS + pSumGroupTotDiscountS
      
      pSumFinalTotVatW = pSumFinalTotVatW + pSumGroupTotVatW
      pSumFinalTotVatM = pSumFinalTotVatM + pSumGroupTotVatM
      pSumFinalTotVatC = pSumFinalTotVatC + pSumGroupTotVatC
      pSumFinalTotVatV = pSumFinalTotVatV + pSumGroupTotVatV
      pSumFinalTotVatO = pSumFinalTotVatO + pSumGroupTotVatO
      pSumFinalTotVatS = pSumFinalTotVatS + pSumGroupTotVatS

      ' *** Clear Data เพื่อ ผู้เช่ารายต่อไป
      pSumFinalTotDiscountW = 0
      pSumFinalTotDiscountM = 0
      pSumFinalTotDiscountC = 0
      pSumFinalTotDiscountV = 0
      pSumFinalTotDiscountO = 0
      pSumFinalTotDiscountS = 0
      
      pSumGroupTotVatW = 0
      pSumGroupTotVatM = 0
      pSumGroupTotVatC = 0
      pSumGroupTotVatV = 0
      pSumGroupTotVatO = 0
      pSumGroupTotVatS = 0



' ****  บรรทัด รวม Vat 7%  ****
      pSumGroupTotExcVatW_TotVatW = pSumGroupTotVatW + pSumGroupTotExcVatW
      pSumGroupTotExcVatM_TotVatM = pSumGroupTotVatM + pSumGroupTotExcVatM
      pSumGroupTotExcVatC_TotVatC = pSumGroupTotVatC + pSumGroupTotExcVatC
      pSumGroupTotExcVatV_TotVatV = pSumGroupTotVatV + pSumGroupTotExcVatV
      pSumGroupTotExcVatO_TotVatO = pSumGroupTotVatO + pSumGroupTotExcVatO
      pSumGroupTotExcVatS_TotVatS = pSumGroupTotVatS + pSumGroupTotExcVatS

      pData = "รวม Vat 7%"
      pData = pData & "|"
      pData = pData & "|" & Format_Number(pSumGroupTotExcVatW_TotVatW)
      pData = pData & "|" & Format_Number(pSumGroupTotExcVatM_TotVatM)
      pData = pData & "|" & Format_Number(pSumGroupTotExcVatC_TotVatC)
      pData = pData & "|" & Format_Number(pSumGroupTotExcVatV_TotVatV)
      pData = pData & "|" & Format_Number(pSumGroupTotExcVatO_TotVatO)
      pData = pData & "|" & Format_Number(pSumGroupTotExcVatS_TotVatS)
      pData = pData & "|" & Format_Number(pSumGroupTotExcVatW_TotVatW + pSumGroupTotExcVatM_TotVatM + pSumGroupTotExcVatC_TotVatC + pSumGroupTotExcVatV_TotVatV + pSumGroupTotExcVatO_TotVatO + pSumGroupTotExcVatS_TotVatS)
      pData = pData & "|" & " "
      pData = pData & ";"
      
      pCurY = .currentY
      
           texHi = 0
      Call CalTable(mVSP, pcol, pformat, pData, texHi)
      Call ChkNewPage(texHi)

      mVSP.AddTable pformat, "", pData, pcol(), , , , , False
'      flgsave_pr_Head = True

      ' *** สำหรับ Sum รวมใหญ่ ***
      pSumFinalTotExcVatW = pSumFinalTotExcVatW + pSumGroupTotExcVatW_TotVatW
      pSumFinalTotExcVatM = pSumFinalTotExcVatM + pSumGroupTotExcVatM_TotVatM
      pSumFinalTotExcVatC = pSumFinalTotExcVatC + pSumGroupTotExcVatC_TotVatC
      pSumFinalTotExcVatV = pSumFinalTotExcVatV + pSumGroupTotExcVatV_TotVatV
      pSumFinalTotExcVatO = pSumFinalTotExcVatO + pSumGroupTotExcVatO_TotVatO
      pSumFinalTotExcVatS = pSumFinalTotExcVatS + pSumGroupTotExcVatS_TotVatS
   
      ' *** Clear Data เพื่อ ผู้เช่ารายต่อไป
      pSumGroupTotExcVatW_TotVatW = 0
      pSumGroupTotExcVatM_TotVatM = 0
      pSumGroupTotExcVatC_TotVatC = 0
      pSumGroupTotExcVatV_TotVatV = 0
      pSumGroupTotExcVatO_TotVatO = 0
      pSumGroupTotExcVatS_TotVatS = 0
      pSumGroupTotVatW = 0
      pSumGroupTotVatM = 0
      pSumGroupTotVatC = 0
      pSumGroupTotVatV = 0
      pSumGroupTotVatO = 0
      pSumGroupTotVatS = 0
      pSumGroupTotExcVatW = 0
      pSumGroupTotExcVatM = 0
      pSumGroupTotExcVatC = 0
      pSumGroupTotExcVatV = 0
      pSumGroupTotExcVatO = 0
      pSumGroupTotExcVatS = 0
   
   


' ************************************************ สรุปยอดรวมทั้งหมด (ท้ายสุด) ***************************************************
' ****  บรรทัด รวมรายการทั้งหมด  ****
      pData = "รวมทั้งหมด " & recordCount & " รายการ"
      pData = pData & "|"
      pData = pData & "|" & Format_Number(pSumFinalTotRentW)
      pData = pData & "|" & Format_Number(pSumFinalTotRentM)
      pData = pData & "|" & Format_Number(pSumFinalTotRentC)
      pData = pData & "|" & Format_Number(pSumFinalTotRentV)
      pData = pData & "|" & Format_Number(pSumFinalTotRentO)
      pData = pData & "|" & Format_Number(pSumFinalTotRentS)
      pData = pData & "|" & Format_Number(pSumFinalTotRentW + pSumFinalTotRentM + pSumFinalTotRentC + pSumFinalTotRentV + pSumFinalTotRentO + pSumFinalTotRentS)
      pData = pData & "|" & Format_Number(pBigSumTotDrive)
      pData = pData & ";"

      pCurY = .currentY


'      mvsp.AddTable pformat, "", pData, pcol()
'      flgsave_pr_Head = True

   ' ****  บรรทัด รวมค่าเช่าและค่าพนักงานขับ/ควบคุม  ****
      pData = "รวมค่าเช่าและค่าพนักงานขับ/ควบคุมทั้งหมด"
      pData = pData & "|"
      pData = pData & "|" & Format_Number(pSumFinalTotRentDriveW)
      pData = pData & "|" & Format_Number(pSumFinalTotRentDriveM)
      pData = pData & "|" & Format_Number(pSumFinalTotRentDriveC)
      pData = pData & "|" & Format_Number(pSumFinalTotRentDriveV)
      pData = pData & "|" & Format_Number(pSumFinalTotRentDriveO)
      pData = pData & "|" & Format_Number(pSumFinalTotRentDriveS)
      pData = pData & "|" & Format_Number(pSumFinalTotRentDriveW + pSumFinalTotRentDriveM + pSumFinalTotRentDriveC + pSumFinalTotRentDriveV + pSumFinalTotRentDriveO + pSumFinalTotRentDriveS)
      pData = pData & "|" & " "
      pData = pData & ";"

      pCurY = .currentY

'      mvsp.AddTable pformat, "", pData, pcol()
'      flgsave_pr_Head = True

      ' ****  บรรทัด รวมส่วนลด  ****
      pData = "รวมส่วนลดทั้งหมด"
      pData = pData & "|"
      pData = pData & "|" & Format_Number(pSumFinalTotDiscountW)
      pData = pData & "|" & Format_Number(pSumFinalTotDiscountM)
      pData = pData & "|" & Format_Number(pSumFinalTotDiscountC)
      pData = pData & "|" & Format_Number(pSumFinalTotDiscountV)
      pData = pData & "|" & Format_Number(pSumFinalTotDiscountO)
      pData = pData & "|" & Format_Number(pSumFinalTotDiscountS)
      pData = pData & "|" & " "
      pData = pData & "|" & " "
      pData = pData & ";"

      pCurY = .currentY

'      mvsp.AddTable pformat, "", pData, pcol()
'      flgsave_pr_Head = True

      ' ****  บรรทัด รวม Vat 7%  ****
      pData = "รวม Vat 7% ทั้งหมด"
      pData = pData & "|"
      pData = pData & "|" & Format_Number(pSumFinalTotExcVatW)
      pData = pData & "|" & Format_Number(pSumFinalTotExcVatM)
      pData = pData & "|" & Format_Number(pSumFinalTotExcVatC)
      pData = pData & "|" & Format_Number(pSumFinalTotExcVatV)
      pData = pData & "|" & Format_Number(pSumFinalTotExcVatO)
      pData = pData & "|" & Format_Number(pSumFinalTotExcVatS)
      pData = pData & "|" & Format_Number(pSumFinalTotExcVatW + pSumFinalTotExcVatM + pSumFinalTotExcVatC + pSumFinalTotExcVatV + pSumFinalTotExcVatO + pSumFinalTotExcVatS)
      pData = pData & "|" & " "
      pData = pData & ";"

      pCurY = .currentY

'      mvsp.AddTable pformat, "", pData, pcol()
'      flgsave_pr_Head = True

      flaglastrec = True

   .EndDoc
   Call PrintOverlayPageNoMe(mVSP, , mOverleyY)
   End With
   PrintReport_Old = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintReport_Old")
   Err.Raise gErrhandler.LastErrNo, "PrintReport_Old", gErrhandler.LastErrMsg
   Resume
End Function

Private Function SumGroup(count As Long)
On Error GoTo ErrHandle
   Dim i As Long: Dim j As Long: Dim k As Long
   Dim pCurY As Long
   Dim texHi As Double
   
   Dim pformat As String: Dim pData As String
   Dim pcol() As Long
   For i = 0 To TYPE_COUNT - 1
      mTotalRent(i) = mTotalRent(i) + mSumRent(i)
      mTotalDrive(i) = mTotalDrive(i) + mSumDrive(i)
      mTotalDiscount(i) = mTotalDiscount(i) + mSumDiscount(i)
      mTotalVat(i) = mTotalVat(i) + mSumVat(i)
      mTotalExVat(i) = mTotalExVat(i) + mSumExVat(i)
   Next i

   pformat = "<250|>!603|!3|>!93|>!90|>!81|>!81|>!93|>!81|>!100|>!75;"
   mVSP.TableBorder = tbBox
   
   mSumInGroup(0) = mSumRent(TYPE_W) + mSumRent(TYPE_M) + mSumRent(TYPE_C) + mSumRent(TYPE_V) + mSumRent(TYPE_O) + mSumRent(TYPE_S)
   mSumInGroup(5) = mSumDrive(TYPE_W) + mSumDrive(TYPE_M) + mSumDrive(TYPE_C) + mSumDrive(TYPE_V) + mSumDrive(TYPE_O) + mSumDrive(TYPE_S)
   pData = "รวม " & count & " รายการ|รวมค่าเช่า"
   pData = pData & "|"
   pData = pData & "|" & Format_Number(mSumRent(TYPE_W))
   pData = pData & "|" & Format_Number(mSumRent(TYPE_M))
   pData = pData & "|" & Format_Number(mSumRent(TYPE_C))
   pData = pData & "|" & Format_Number(mSumRent(TYPE_V))
   pData = pData & "|" & Format_Number(mSumRent(TYPE_O))
   pData = pData & "|" & Format_Number(mSumRent(TYPE_S))
   pData = pData & "|" & Format_Number(mSumInGroup(0))
   pData = pData & "|" & Format_Number(mSumInGroup(5))
   pData = pData & ";"
   
   texHi = 0
   Call CalTable(mVSP, pcol, pformat, pData, texHi)
   Call ChkNewPage(texHi)
   
   Call mVSP.AddTable(pformat, "", pData, pcol(), , , , , False)
   
   mVSP.TableBorder = tbAll
   
   pformat = ">853|>3|>93|>90|>81|>81|>93|>81|>100|>75;"
   
   mSumInGroup(1) = mSumDrive(TYPE_W) + mSumDrive(TYPE_M) + mSumDrive(TYPE_C) + mSumDrive(TYPE_V) + mSumDrive(TYPE_O) + mSumDrive(TYPE_S)
   pData = "รวมค่าเช่าและค่าพนักงานขับ/ควบคุม"
   pData = pData & "|"
   pData = pData & "|" & Format_Number(mSumDrive(TYPE_W) + mSumRent(TYPE_W))
   pData = pData & "|" & Format_Number(mSumDrive(TYPE_M) + mSumRent(TYPE_M))
   pData = pData & "|" & Format_Number(mSumDrive(TYPE_C) + mSumRent(TYPE_C))
   pData = pData & "|" & Format_Number(mSumDrive(TYPE_V) + mSumRent(TYPE_V))
   pData = pData & "|" & Format_Number(mSumDrive(TYPE_O) + mSumRent(TYPE_O))
   pData = pData & "|" & Format_Number(mSumDrive(TYPE_S) + mSumRent(TYPE_S))
   pData = pData & "|" & Format_Number(mSumInGroup(1) + mSumInGroup(0))
   pData = pData & "|" & " "
   pData = pData & ";"
   
   If mSumInGroup(1) > 0 Then
      texHi = 0
      Call CalTable(mVSP, pcol, pformat, pData, texHi)
      Call ChkNewPage(texHi)
      Call mVSP.AddTable(pformat, "", pData, pcol(), , , , , False)
   End If

   ' ****  บรรทัด รวมส่วนลด  ****
   mSumInGroup(2) = mSumDiscount(TYPE_W) + mSumDiscount(TYPE_M) + mSumDiscount(TYPE_C) + mSumDiscount(TYPE_V) + mSumDiscount(TYPE_O) + mSumDiscount(TYPE_S)
   pData = "รวมส่วนลด"
   pData = pData & "|"
   pData = pData & "|" & Format_Number(mSumDiscount(TYPE_W))
   pData = pData & "|" & Format_Number(mSumDiscount(TYPE_M))
   pData = pData & "|" & Format_Number(mSumDiscount(TYPE_C))
   pData = pData & "|" & Format_Number(mSumDiscount(TYPE_V))
   pData = pData & "|" & Format_Number(mSumDiscount(TYPE_O))
   pData = pData & "|" & Format_Number(mSumDiscount(TYPE_S))
   pData = pData & "|" & Format_Number(mSumInGroup(2))
   pData = pData & "|" & " "
   pData = pData & ";"
   If mSumInGroup(2) > 0 Then
      texHi = 0
      Call CalTable(mVSP, pcol, pformat, pData, texHi)
      Call ChkNewPage(texHi)
      Call mVSP.AddTable(pformat, "", pData, pcol(), , , , , False)
   End If
 
   mSumInGroup(3) = mSumVat(TYPE_W) + mSumVat(TYPE_M) + mSumVat(TYPE_C) + mSumVat(TYPE_V) + mSumVat(TYPE_O) + mSumVat(TYPE_S)
   mSumInGroup(3) = mSumInGroup(3) + mSumExVat(TYPE_W) + mSumExVat(TYPE_M) + mSumExVat(TYPE_C) + mSumExVat(TYPE_V) + mSumExVat(TYPE_O) + mSumExVat(TYPE_S)
   
   If mSumInGroup(3) <> (mSumInGroup(0) + mSumInGroup(1) - mSumInGroup(2)) Then
      pData = "รวม Vat 7%"
   Else
      pData = "รวมทั้งหมด"
   End If
   pData = pData & "|"
   pData = pData & "|" & Format_Number(mSumVat(TYPE_W) + mSumExVat(TYPE_W))
   pData = pData & "|" & Format_Number(mSumVat(TYPE_M) + mSumExVat(TYPE_M))
   pData = pData & "|" & Format_Number(mSumVat(TYPE_C) + mSumExVat(TYPE_C))
   pData = pData & "|" & Format_Number(mSumVat(TYPE_V) + mSumExVat(TYPE_V))
   pData = pData & "|" & Format_Number(mSumVat(TYPE_O) + mSumExVat(TYPE_O))
   pData = pData & "|" & Format_Number(mSumVat(TYPE_S) + mSumExVat(TYPE_S))
   pData = pData & "|" & Format_Number(mSumInGroup(3))
   pData = pData & "|" & " "
   pData = pData & ";"
   
   texHi = 0
   Call CalTable(mVSP, pcol, pformat, pData, texHi)
   Call ChkNewPage(texHi)
   
   Call mVSP.AddTable(pformat, "", pData, pcol(), , , , , False)
   count = 0
      
   
   For i = 0 To 5
      mTotalGroup(i) = mTotalGroup(i) + mSumInGroup(i)
   Next i
   
   ReDim mSumRent(0 To TYPE_COUNT - 1) As Double
   ReDim mSumDrive(0 To TYPE_COUNT - 1) As Double
   ReDim mSumDiscount(0 To TYPE_COUNT - 1) As Double
   ReDim mSumVat(0 To TYPE_COUNT - 1) As Double
   ReDim mSumInGroup(0 To 5) As Double
   ReDim mSumExVat(0 To TYPE_COUNT - 1) As Double
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SumGroup")
   Err.Raise gErrhandler.LastErrNo, "SumGroup", gErrhandler.LastErrMsg
End Function

Public Function PrintReport() As Boolean
On Error GoTo ErrHandle
   Dim i As Long: Dim j As Long: Dim k As Long
   Dim pCurY As Long
   Dim pformat As String: Dim pData As String
   Dim pcol() As Long
   Dim recordCount As Long
   Dim pRentOrgCode As String: Dim pRentOrgName As String
   Dim pRentOrgNameNext As String
   Dim pRenterName As String
   Dim pTmpRentOrgCode As String: Dim pTmpRentOrgName As String
   Dim valW As String: Dim valM As String: Dim valC As String: Dim valV As String: Dim valO As String: Dim valS As String
   Dim valSum As Double
   Dim texHi As Double
   
   ReDim mSumRent(0 To TYPE_COUNT - 1) As Double
   ReDim mSumDrive(0 To TYPE_COUNT - 1) As Double
   ReDim mSumDiscount(0 To TYPE_COUNT - 1) As Double
   ReDim mSumVat(0 To TYPE_COUNT - 1) As Double
   ReDim mSumExVat(0 To TYPE_COUNT - 1) As Double
   ReDim mSumInGroup(0 To 5) As Double
      
   PrintReport = False
   Call E2_RepEMSR216_2
   
   ReDim iEPageCount(typePageCount) As Integer
      
   With mVSP
   .Orientation = orLandscape
   .MarginLeft = 650
   .MarginRight = 650
   .MarginBottom = G_MARGINBOTTOM
   .MarginTop = G_MARGINTOP
   .TableBorder = tbAll
   .FontSize = 10
   flaglastrec = False
   flgsave_pr_Head = True
   mCurrentOrg = 1
   
   .StartDoc
   flgsave_pr_Head = False

   recordCount = mEquipRent.nRowCount
      
   j = 0
   groupCount = 0
   For i = 0 To recordCount - 1
      pRentOrgCode = mEquipRent.aEquip(i).RenterCode
      pRentOrgName = mEquipRent.aEquip(i).RenterName
      
      If i <> recordCount - 1 Then
         pRentOrgNameNext = mEquipRent.aEquip(i + 1).RenterName
      Else
         pRentOrgNameNext = ""
      End If
      cRentOrgName = pRentOrgName

      If pRentOrgName <> pTmpRentOrgName Then
         ' ****  บรรทัด รวมรายการ  ****
         If i <= 0 Then GoTo NEW_GROUP
         
         Call SumGroup(j)
         .NewPage
         j = 0
NEW_GROUP:
         ' ****  บรรทัด รวมรายการ  ****
       If mVSP.SaveFile Then
          If Not mVSP.CancelPrintFile Then mVSP.CancelPrintFile = True
       End If
         
       pData = "ผู้เช่า : " & pRentOrgCode & " [" & pRentOrgName & "]"
         
       If mVSP.SaveFile Then
          If mVSP.CancelPrintFile Then mVSP.CancelPrintFile = False
       End If
      
        pData = pData & "|" & ""
        pData = pData & ";"
   
         'mVSP.TableBorder = tbColumns
         pCurY = .currentY

         Call mVSP.AddTable("<100|;", "", pData, pcol(), , , , , False)
         flgsave_pr_Head = False
      
         pTmpRentOrgName = pRentOrgName
         ctmpRentOrgName = pTmpRentOrgName
      End If
     
      
      ' ********************* Detail In Grid **********************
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
      
      valW = mEquipRent.aEquip(i).TotRentW
      valM = mEquipRent.aEquip(i).TotRentM
      valC = mEquipRent.aEquip(i).TotRentC
      valV = mEquipRent.aEquip(i).TotRentV
      valO = mEquipRent.aEquip(i).TotRentO
      valS = mEquipRent.aEquip(i).TotRentS
      valSum = CDbl(valW) + CDbl(valM) + CDbl(valC) + CDbl(valV) + CDbl(valO) + CDbl(valS)
      
      pData = pData & "|" & Format_Number(valW)
      pData = pData & "|" & Format_Number(valM)
      pData = pData & "|" & Format_Number(valC)
      pData = pData & "|" & Format_Number(valV)
      pData = pData & "|" & Format_Number(valO)
      pData = pData & "|" & Format_Number(valS)
      pData = pData & "|" & Format_Number(valSum)

      mSumRent(TYPE_W) = mSumRent(TYPE_W) + CDbl(valW)
      mSumRent(TYPE_M) = mSumRent(TYPE_M) + CDbl(valM)
      mSumRent(TYPE_C) = mSumRent(TYPE_C) + CDbl(valC)
      mSumRent(TYPE_V) = mSumRent(TYPE_V) + CDbl(valV)
      mSumRent(TYPE_O) = mSumRent(TYPE_O) + CDbl(valO)
      mSumRent(TYPE_S) = mSumRent(TYPE_S) + CDbl(valS)

      valW = mEquipRent.aEquip(i).TotDriveW
      valM = mEquipRent.aEquip(i).TotDriveM
      valC = mEquipRent.aEquip(i).TotDriveC
      valV = mEquipRent.aEquip(i).TotDriveV
      valO = mEquipRent.aEquip(i).TotDriveO
      valS = mEquipRent.aEquip(i).TotDriveS
      valSum = CDbl(valW) + CDbl(valM) + CDbl(valC) + CDbl(valV) + CDbl(valO) + CDbl(valS)
      pData = pData & "|" & Format_Number(valSum) & ";"
      
      pformat = "!0|^100|^68|>50|>50|>50|>50|>50|>50|>50|>57|>50|>50          |>50|>54|>74|>3            |>93|>90|>81|>81|>93|>81|>100|>75;"
     
      Call mVSP.AddTable(pformat, "", pData, pcol(), , , , , False)
      j = j + 1
      mSumDrive(TYPE_W) = mSumDrive(TYPE_W) + CDbl(valW)
      mSumDrive(TYPE_M) = mSumDrive(TYPE_M) + CDbl(valM)
      mSumDrive(TYPE_C) = mSumDrive(TYPE_C) + CDbl(valC)
      mSumDrive(TYPE_V) = mSumDrive(TYPE_V) + CDbl(valV)
      mSumDrive(TYPE_O) = mSumDrive(TYPE_O) + CDbl(valO)
      mSumDrive(TYPE_S) = mSumDrive(TYPE_S) + CDbl(valS)

      mSumExVat(TYPE_W) = mSumExVat(TYPE_W) + mEquipRent.aEquip(i).TotExcVatW
      mSumExVat(TYPE_M) = mSumExVat(TYPE_M) + mEquipRent.aEquip(i).TotExcVatM
      mSumExVat(TYPE_C) = mSumExVat(TYPE_C) + mEquipRent.aEquip(i).TotExcVatC
      mSumExVat(TYPE_V) = mSumExVat(TYPE_V) + mEquipRent.aEquip(i).TotExcVatV
      mSumExVat(TYPE_O) = mSumExVat(TYPE_O) + mEquipRent.aEquip(i).TotExcVatO
      mSumExVat(TYPE_S) = mSumExVat(TYPE_S) + mEquipRent.aEquip(i).TotExcVatS
      
      mSumDiscount(TYPE_W) = mSumDiscount(TYPE_W) + mEquipRent.aEquip(i).TotDiscountW
      mSumDiscount(TYPE_M) = mSumDiscount(TYPE_M) + 0
      mSumDiscount(TYPE_C) = mSumDiscount(TYPE_C) + mEquipRent.aEquip(i).TotDiscountC
      mSumDiscount(TYPE_V) = mSumDiscount(TYPE_V) + mEquipRent.aEquip(i).TotDiscountV
      mSumDiscount(TYPE_O) = mSumDiscount(TYPE_O) + mEquipRent.aEquip(i).TotDiscountO
      mSumDiscount(TYPE_S) = mSumDiscount(TYPE_S) + mEquipRent.aEquip(i).TotDiscountS
      
      mSumVat(TYPE_W) = mSumVat(TYPE_W) + mEquipRent.aEquip(i).TotVatW
      mSumVat(TYPE_M) = mSumVat(TYPE_M) + 0
      mSumVat(TYPE_C) = mSumVat(TYPE_C) + mEquipRent.aEquip(i).TotVatC
      mSumVat(TYPE_V) = mSumVat(TYPE_V) + mEquipRent.aEquip(i).TotVatV
      mSumVat(TYPE_O) = mSumVat(TYPE_O) + mEquipRent.aEquip(i).TotVatO
      mSumVat(TYPE_S) = mSumVat(TYPE_S) + mEquipRent.aEquip(i).TotVatS
      
   Next i


   ' *********************************************** รวมยอดของ Group สุดท้าย **************************************************
   Call SumGroup(j)
   
   mVSP.TableBorder = tbBox

   pformat = "<250|>!603|>!3|>!93|>!90|>!81|>!81|>!93|>!81|>!100|>!75;"
   
   pData = "รวมทั้งสิ้น " & recordCount & " รายการ|รวมค่าเช่าทั้งสิ้น"
   pData = pData & "|"
   pData = pData & "|" & Format_Number(mTotalRent(TYPE_W))
   pData = pData & "|" & Format_Number(mTotalRent(TYPE_M))
   pData = pData & "|" & Format_Number(mTotalRent(TYPE_C))
   pData = pData & "|" & Format_Number(mTotalRent(TYPE_V))
   pData = pData & "|" & Format_Number(mTotalRent(TYPE_O))
   pData = pData & "|" & Format_Number(mTotalRent(TYPE_S))
   pData = pData & "|" & Format_Number(mTotalGroup(0))
   pData = pData & "|" & Format_Number(mTotalGroup(5))
   pData = pData & ";"
   
   mVSP.TableBorder = tbAll
   
   pformat = ">853|>3|>93|>90|>81|>81|>93|>81|>100|>75;"
   
   pData = "รวมค่าเช่าและค่าพนักงานขับ/ควบคุมทั้งสิ้น"
   pData = pData & "|"
   pData = pData & "|" & Format_Number(mTotalDrive(TYPE_W) + mTotalRent(TYPE_W))
   pData = pData & "|" & Format_Number(mTotalDrive(TYPE_M) + mTotalRent(TYPE_M))
   pData = pData & "|" & Format_Number(mTotalDrive(TYPE_C) + mTotalRent(TYPE_C))
   pData = pData & "|" & Format_Number(mTotalDrive(TYPE_V) + mTotalRent(TYPE_V))
   pData = pData & "|" & Format_Number(mTotalDrive(TYPE_O) + mTotalRent(TYPE_O))
   pData = pData & "|" & Format_Number(mTotalDrive(TYPE_S) + mTotalRent(TYPE_S))
   pData = pData & "|" & Format_Number(mTotalGroup(1) + mTotalGroup(0))
   pData = pData & "|" & " "
   pData = pData & ";"
   
   pData = "รวมส่วนลดทั้งสิ้น"
   pData = pData & "|"
   pData = pData & "|" & Format_Number(mTotalDiscount(TYPE_W))
   pData = pData & "|" & Format_Number(mTotalDiscount(TYPE_M))
   pData = pData & "|" & Format_Number(mTotalDiscount(TYPE_C))
   pData = pData & "|" & Format_Number(mTotalDiscount(TYPE_V))
   pData = pData & "|" & Format_Number(mTotalDiscount(TYPE_O))
   pData = pData & "|" & Format_Number(mTotalDiscount(TYPE_S))
   pData = pData & "|" & Format_Number(mTotalGroup(2))
   pData = pData & "|" & " "
   pData = pData & ";"
 
   mTotalGroup(3) = mTotalVat(TYPE_W) + mTotalVat(TYPE_M) + mTotalVat(TYPE_C) + mTotalVat(TYPE_V) + mTotalVat(TYPE_O) + mTotalVat(TYPE_S)
   mTotalGroup(3) = mTotalGroup(3) + mTotalExVat(TYPE_W) + mTotalExVat(TYPE_M) + mTotalExVat(TYPE_C) + mTotalExVat(TYPE_V) + mTotalExVat(TYPE_O) + mTotalExVat(TYPE_S)
   If mTotalGroup(3) <> (mTotalGroup(0) + mTotalGroup(1) - mTotalGroup(2)) Then
      pData = "รวม Vat 7% ทั้งสิ้น"
   Else
      pData = "รวมทั้งสิ้น"
   End If
   pData = pData & "|"
   pData = pData & "|" & Format_Number(mTotalVat(TYPE_W) + mTotalExVat(TYPE_W))
   pData = pData & "|" & Format_Number(mTotalVat(TYPE_M) + mTotalExVat(TYPE_M))
   pData = pData & "|" & Format_Number(mTotalVat(TYPE_C) + mTotalExVat(TYPE_C))
   pData = pData & "|" & Format_Number(mTotalVat(TYPE_V) + mTotalExVat(TYPE_V))
   pData = pData & "|" & Format_Number(mTotalVat(TYPE_O) + mTotalExVat(TYPE_O))
   pData = pData & "|" & Format_Number(mTotalVat(TYPE_S) + mTotalExVat(TYPE_S))
   pData = pData & "|" & Format_Number(mTotalGroup(3))
   pData = pData & "|" & " "
   pData = pData & ";"
   
   flaglastrec = True

   .EndDoc
   Call Me.PrintOverlayPageNoMe(mVSP, , mOverleyY)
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

Public Sub PrintOverlayPageNoMe(mVSP As SVSP, Optional ByVal X As Double = 0, Optional ByVal Y As Double = 0, Optional ByVal TextAlignment As TextAlignSettings = taRightBottom)
On Error GoTo ErrHandle

   Dim iPage As Integer
   Dim iSumpage As Integer
   Dim iEPage As Integer
   Dim xPos As Double
   Dim yPos As Double
   Dim sizePageCount As Integer
   
   xPos = SmartIIf(mVSP.Orientation = orLandscape, G_PAGING_REPORT_LANDSCAPE_X, G_PAGING_REPORT_PORTRAIT_X)
   yPos = SmartIIf(mVSP.Orientation = orLandscape, G_PAGING_REPORT_LANDSCAPE_Y, G_PAGING_REPORT_PORTRAIT_Y)
   
   xPos = SmartIIf(X > 0, X, xPos)
   yPos = SmartIIf(Y > 0, Y, yPos)
      
   sizePageCount = UBound(iEPageCount)
   iSumpage = 1
      
   With mVSP
      For iPage = 0 To sizePageCount
         For iEPage = 1 To iEPageCount(iPage)
            .TextAlign = TextAlignment
            .StartOverlay iSumpage
             iSumpage = iSumpage + 1
            .currentY = yPos
            .FontName = G_FONTNAMEPAGEDATE
            .FontSize = G_FONTSIZEPAGEDATE
            .FontBold = G_FONTBOLDPAGEDATE
            .Text = "หน้าที่ " & iEPage & "/" & iEPageCount(iPage) & " "
            .EndOverlay
         Next iEPage
      Next iPage
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintOverlayPageNoMe")
   Err.Raise gErrhandler.LastErrNo, "PrintOverlayPageNoMe", gErrhandler.LastErrMsg
End Sub

Private Function ChkNewPage(texHi As Double)
On Error GoTo ErrHandle

   With mVSP
      If .currentY + texHi > .PageHeight - .MarginBottom - 200 Then
         Dim tmpRentOrgCode As String
         tmpRentOrgCode = cRentOrgcode
         cRentOrgcode = ctmpRentOrgCode
         Call .NewPage
         cRentOrgcode = tmpRentOrgCode
      End If
   End With
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ChkNewPage")
   Err.Raise gErrhandler.LastErrNo, "ChkNewPage", gErrhandler.LastErrMsg
End Function
