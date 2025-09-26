VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSR219_2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME As String = "clsRptEMSR219_2"
Private Const C_REPORT_NO As String = "EMSR219_2"
Private WithEvents mVSP  As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mParam As clsParameter
Private Const C_ORIENTATION = orLandscape

Private Const C_COL_COUNT = 20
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
Private mCreatename As String
Private mCreatePos As String
Private mCreateDate As String
Private mVerifyName As String
Private mVerifyPos As String
Private mVerifyDate As String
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
Private cRentOrgName As String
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

Public Property Let CreateName(pValue As String)
   mCreatename = pValue
End Property

Public Property Let CreatePos(pValue As String)
   mCreatePos = pValue
End Property

Public Property Let createDate(pValue As String)
   mCreateDate = pValue
End Property

Public Property Let VerifyName(pValue As String)
   mVerifyName = pValue
End Property

Public Property Let VerifyPos(pValue As String)
   mVerifyPos = pValue
End Property
Public Property Let verifyDate(pValue As String)
   mVerifyDate = pValue
End Property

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
   If cRentOrgName <> ctmpRentOrgName Then
'     If ctmpRentOrgName = "" Then
      groupCount = groupCount + 1
      iEPageCount(groupCount) = iEPageCount(groupCount) + 1
   Else
      iEPageCount(groupCount) = iEPageCount(groupCount) + 1
   End If
   mOverleyY = mVSP.currentY
   
'   Dim bcYear As String
'   Dim mm As Long
'   Dim monthThai As String
'   bcYear = Mid$(gCurrentDate, 1, 4) + 543
'   mm = Mid$(gCurrentDate, 6, 2)
'   monthThai = modDate.LongMonthTH(mm)
'
'   Call PrintHeaderGlobal(mVSP, REPORT_NAME, gCurrBudgetEquipDesc & " " & "ปีงบประมาณ " & mBUDGET_YEAR & " ( " & monthThai & " " & bcYear & " )", GetServerUserDate(True))
   
   If frmEMSS225.cboMonth(53).Text <> "" And frmEMSS225.cboMonth(54).Text <> "" And frmEMSS225.cboMonth(53).Text <> frmEMSS225.cboMonth(54).Text Then
      Call PrintHeaderGlobal(mVSP, REPORT_NAME, gCurrBudgetEquipDesc & " " & "ปีงบประมาณ " & mBUDGET_YEAR & " ( " & frmEMSS225.cboMonth(53).Text & " " & frmEMSS225.txtYear(53).Text & " - " & frmEMSS225.cboMonth(54).Text & " " & frmEMSS225.txtYear(54).Text & " )", GetServerUserDate(True), , , , "<25|^50|>25;")
   ElseIf frmEMSS225.cboMonth(53).Text <> "" Then
      Call PrintHeaderGlobal(mVSP, REPORT_NAME, gCurrBudgetEquipDesc & " " & "ปีงบประมาณ " & mBUDGET_YEAR & " ( " & frmEMSS225.cboMonth(53).Text & " " & frmEMSS225.txtYear(53).Text & " )", GetServerUserDate(True))
   Else
      Call PrintHeaderGlobal(mVSP, REPORT_NAME, gCurrBudgetEquipDesc & " " & "ปีงบประมาณ " & mBUDGET_YEAR & "( ตุลาคม " & CStr(Val(mBUDGET_YEAR) - 1) & " - กันยายน " & CStr(Val(mBUDGET_YEAR)) & " )", GetServerUserDate(True), , , , "<25|^50|>25;")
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

Private Function E2_RepEMSR219_2() As Boolean
On Error GoTo ErrHandle
   Dim pData() As String
   Dim sData As String: Dim sOutput As String
   Dim pSASDIN As Long: Dim pSASDOUT As Long
   Dim sRow As Long: Dim i As Long: Dim count As Long
   Dim pMsg As String: Dim oldOrg As String: Dim oldDOH As String
   Dim pYearMonthFr As String: Dim pYearMonthTo As String
   Dim cls As clsPipeData

   ' *** ข้อมูลสำหรับเก็บลง pipe ***
   Dim out_DohNo As String: Dim out_RentOrgID As String
   Dim out_RentOrgCode As String: Dim out_RentOrgName As String
   Dim out_OwnOrgID As String: Dim out_OwnOrgCode As String
   Dim out_OwnOrgName As String: Dim out_TotWorkW As String
   Dim out_TotWorkM As String: Dim out_TotWorkC As String
   Dim out_TotWorkV As String: Dim out_TotWorkO As String
   Dim out_TotWorkF As String: Dim out_TotWorkR As String
   Dim out_TotWorkS As String: Dim out_TotWorkN As String
   Dim out_TotWorkU As String: Dim out_TotRentW As String
   Dim out_TotRentM As String: Dim out_TotRentC As String
   Dim out_TotRentV As String: Dim out_TotRentO As String
   Dim out_TotRentS As String: Dim out_TotRentN As String
   Dim out_TotDriveW As String: Dim out_TotDriveM As String
   Dim out_TotDriveC As String: Dim out_TotDriveV As String
   Dim out_TotDriveO As String: Dim out_TotDriveS As String
   Dim out_TotDriveN As String: Dim out_TotDiscountW As String
   Dim out_TotDiscountC As String: Dim out_TotDiscountV As String
   Dim out_TotDiscountO As String: Dim out_TotDiscountS As String
   Dim out_TotVatW As String: Dim out_TotVatC As String
   Dim out_TotVatV As String: Dim out_TotVatO As String
   Dim out_TotVatS As String: Dim out_TotExcVatW As String
   Dim out_TotExcVatM As String: Dim out_TotExcVatC As String
   Dim out_TotExcVatV As String: Dim out_TotExcVatO As String
   Dim out_TotExcVatS As String: Dim out_TotExcVatN As String
   Dim out_RenterCode As String: Dim out_RenterName As String
   Dim out_RenterType As String: Dim out_OrgCenter As String
   
   ' *** ตัวเลขบอกลำดับข้อมูลบน pipe ***
   Dim lng_RenterName As Long: Dim lng_RenterCode As Long
   Dim lng_DohNo As Long: Dim lng_RentOrgID As Long
   Dim lng_RentOrgCode As Long: Dim lng_RentOrgName As Long
   Dim lng_OwnOrgID As Long: Dim lng_OwnOrgCode As Long
   Dim lng_OwnOrgName As Long: Dim lng_TotWorkW As Long
   Dim lng_TotWorkM As Long: Dim lng_TotWorkC As Long
   Dim lng_TotWorkV As Long: Dim lng_TotWorkO As Long
   Dim lng_TotWorkF As Long: Dim lng_TotWorkR As Long
   Dim lng_TotWorkS As Long: Dim lng_TotWorkN As Long
   Dim lng_TotWorkU As Long: Dim lng_TotRentW As Long
   Dim lng_TotRentM As Long: Dim lng_TotRentC As Long
   Dim lng_TotRentV As Long: Dim lng_TotRentO As Long
   Dim lng_TotRentS As Long: Dim lng_TotRentN As Long
   Dim lng_TotDriveW As Long: Dim lng_TotDriveM As Long
   Dim lng_TotDriveC As Long: Dim lng_TotDriveV As Long
   Dim lng_TotDriveO As Long: Dim lng_TotDriveS As Long
   Dim lng_TotDriveN As Long: Dim lng_TotDiscountW As Long
   Dim lng_TotDiscountC As Long: Dim lng_TotDiscountV As Long
   Dim lng_TotDiscountO As Long: Dim lng_TotDiscountS As Long
   Dim lng_TotVatW As Long: Dim lng_TotVatC As Long
   Dim lng_TotVatV As Long: Dim lng_TotVatO As Long
   Dim lng_TotVatS As Long: Dim lng_TotExcVatW As Long
   Dim lng_TotExcVatM As Long: Dim lng_TotExcVatC As Long
   Dim lng_TotExcVatV As Long: Dim lng_TotExcVatO As Long
   Dim lng_TotExcVatS As Long: Dim lng_TotExcVatN As Long
   Dim lng_RenterType As Long: Dim lng_OrgCenter As Long
   
   Dim pRentOrgName As String
   Dim pTmpRentOrgName As String

   Dim blnEOF As Boolean

   E2_RepEMSR219_2 = False
   
   typePageCount = 0
   
   pSASDIN = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASDIN) Then GoTo BEFORE_EXIT
   
   mReportCondition = "เงื่อนไข : "
   
'   If mBUDGET_YEAR <> "" Then
'      mReportCondition = mReportCondition & "ปีงบประมาณ  " & mBUDGET_YEAR
'   End If
'   If frmEMSS225.cboMonth(53).Text <> "" And frmEMSS225.cboMonth(54).Text <> "" And frmEMSS225.cboMonth(53).Text <> frmEMSS225.cboMonth(54).Text Then
'      mReportCondition = mReportCondition & " ,เดือน จาก " & frmEMSS225.cboMonth(53).Text & " ปี " & frmEMSS225.txtYear(53).Text & " ถึง " & frmEMSS225.cboMonth(54).Text & " ปี " & frmEMSS225.txtYear(54).Text
'   ElseIf frmEMSS225.cboMonth(53).Text <> "" Then
'      mReportCondition = mReportCondition & " ,เดือน " & frmEMSS225.cboMonth(53).Text & " ปี " & frmEMSS225.txtYear(53).Text
'   End If
   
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
   mSERVICE_OPTION_2 = "1" ' Hard Code
   If Not SASDAddVar(gSASc, pSASDIN, "OUTER_RENTER", "Y") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASDIN, "SERVICE_OPTION1", mSERVICE_OPTION_1) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASDIN, "SERVICE_OPTION2", mSERVICE_OPTION_2) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASDIN, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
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

   If Not SASDAddVar(gSASc, pSASDIN, "RENTER_TYPE", mRENTER_TYPE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASDIN, "RENTER_NAME", mRENTER_NAME) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASDIN, "RENTER_CODE", mRENTER_CODE) Then GoTo BEFORE_EXIT

   ' *** Call Service ***
   If Not CallService(gSASc, "E2_RepEMSR215_216", pSASDIN, pSASDOUT, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   'Check data
   sData = gSASc.SASDGetValue(pSASDOUT, "RET_CODE")
   pMsg = gSASc.SASDGetValue(pSASDOUT, "RET_MSG")

   If Not SASDShow_Return_Get(gSASc, pSASDOUT) Then GoTo BEFORE_EXIT
   sRow = Val(gSASc.SASDGetValue(pSASDOUT, "ROW_COUNT"))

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
         
         pRentOrgName = .RenterName
         If pRentOrgName <> pTmpRentOrgName Then typePageCount = typePageCount + 1
         pTmpRentOrgName = pRentOrgName

      End With
   
   Next i

   E2_RepEMSR219_2 = True

BEFORE_EXIT:
   Call gSASc.SASDFree(pSASDIN)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "E2_RepEMSR219_2")
   Err.Raise gErrhandler.LastErrNo, "E2_RepEMSR219_2", gErrhandler.LastErrMsg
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

   pformat = "<250|>!603|>!3|>!93|>!90|>!81|>!81|>!93|>!81|>!100|>!75;"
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
   
   Call mVSP.AddTable(pformat, "", pData, pcol())
   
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
      Call mVSP.AddTable(pformat, "", pData, pcol())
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
      Call mVSP.AddTable(pformat, "", pData, pcol())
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
   
   Call mVSP.AddTable(pformat, "", pData, pcol())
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
   Call E2_RepEMSR219_2
   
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
         Call PrintSignName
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
   
      If mCreatename <> "" Then
         If pRentOrgNameNext <> pRentOrgName Then
            texHi = 0
            Call CalTable(mVSP, pcol, pformat, pData, texHi)
            Call CalSignName(j, texHi)
         End If
      End If
      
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

   pformat = "<250|>!603|!>3|>!93|>!90|>!81|>!81|>!93|>!81|>!100|>!75;"
   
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
'   Call mvsp.AddTable(pformat, "", pData, pcol())
   
   mVSP.TableBorder = tbAll
   
   pformat = ">853|>3|>93|>90|>81|>81|>93|>81|>100|>75;"
   
'   mTotalGroup(1) = mTotalDrive(TYPE_W) + mTotalDrive(TYPE_M) + mTotalDrive(TYPE_C) + mTotalDrive(TYPE_V) + mTotalDrive(TYPE_O) + mTotalDrive(TYPE_S)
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
'   If mTotalGroup(1) > 0 Then Call mvsp.AddTable(pformat, "", pData, pcol())

   ' ****  บรรทัด รวมส่วนลด  ****
'   mTotalGroup(2) = mTotalDiscount(TYPE_W) + mTotalDiscount(TYPE_M) + mTotalDiscount(TYPE_C) + mTotalDiscount(TYPE_V) + mTotalDiscount(TYPE_O) + mTotalDiscount(TYPE_S)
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
'   If mTotalGroup(2) > 0 Then Call mvsp.AddTable(pformat, "", pData, pcol())
 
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
      
   Call PrintSignName
   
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

Private Function ChkNewPage(texHi As Double)
On Error GoTo ErrHandle

   With mVSP
      If .currentY + texHi > .PageHeight - .MarginBottom - 200 Then
         Dim tmpRentOrgName As String
         tmpRentOrgName = cRentOrgName
         cRentOrgName = ctmpRentOrgName
         Call .NewPage
         cRentOrgName = tmpRentOrgName
      End If
   End With
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ChkNewPage")
   Err.Raise gErrhandler.LastErrNo, "ChkNewPage", gErrhandler.LastErrMsg
End Function

Private Sub CalSignName(count As Long, texHi As Double)
On Error GoTo ErrHandle
Dim pformat As String
Dim pData As String
Dim pcol() As Long
'Dim texHi As Double
Dim pLastY As Double
Dim tmpPenStyle As PenStyleSettings
Dim tmpGapUnderCharacter As Long
Dim tmpFontSize As Long
Dim tmpBorder As String
tmpGapUnderCharacter = 75

   tmpFontSize = mVSP.FontSize
   tmpBorder = mVSP.TableBorder
   
   mVSP.FontSize = 14
   mVSP.TableBorder = tbNone
   
   
   Call CalSumGroup(count, texHi)

   pformat = "<34|>6|^20|<6|>6|^20|<8;"
   

'   texHi = 0
      
      
   pData = "||||||;"
   Call CalTable(mVSP, pcol, pformat, pData, texHi)
   pData = "||||||;"
   Call CalTable(mVSP, pcol, pformat, pData, texHi)
   pData = "|ลงชื่อ||ผู้จัดทำ|ลงชื่อ||ผู้ตรวจทาน;"
   Call CalTable(mVSP, pcol, pformat, pData, texHi)
   pData = "|(|" & mCreatename & "|)|(|" & mVerifyName & "|);"
   Call CalTable(mVSP, pcol, pformat, pData, texHi)
   pData = "|ตำแหน่ง|" & mCreatePos & "||ตำแหน่ง|" & mVerifyPos & "|;"
   Call CalTable(mVSP, pcol, pformat, pData, texHi)
   pData = "|วันที่|" & mCreateDate & "||วันที่|" & mVerifyDate & "|;"
   Call CalTable(mVSP, pcol, pformat, pData, texHi)
   
   Call ChkNewPage(texHi)
   
   
   mVSP.FontSize = tmpFontSize
   mVSP.TableBorder = tmpBorder
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CalSignName")
   Err.Raise gErrhandler.LastErrNo, "CalSignName", gErrhandler.LastErrMsg
End Sub

Private Function CalSumGroup(count As Long, texHi As Double)
On Error GoTo ErrHandle
   Dim i As Long: Dim j As Long: Dim k As Long
   Dim pCurY As Long
   Dim pSumInGroup() As Double
   ReDim pSumInGroup(0 To 5) As Double
    
   Dim pformat As String: Dim pData As String
   Dim pcol() As Long

   pformat = "<250|>!603|>!3|>!93|>!90|>!81|>!81|>!93|>!81|>!100|>!75;"

   mVSP.TableBorder = tbBox
   
   pSumInGroup(0) = mSumRent(TYPE_W) + mSumRent(TYPE_M) + mSumRent(TYPE_C) + mSumRent(TYPE_V) + mSumRent(TYPE_O) + mSumRent(TYPE_S)
   pSumInGroup(5) = mSumDrive(TYPE_W) + mSumDrive(TYPE_M) + mSumDrive(TYPE_C) + mSumDrive(TYPE_V) + mSumDrive(TYPE_O) + mSumDrive(TYPE_S)
   pData = "รวม " & count & " รายการ|รวมค่าเช่า"
   pData = pData & "|"
   pData = pData & "|" & Format_Number(mSumRent(TYPE_W))
   pData = pData & "|" & Format_Number(mSumRent(TYPE_M))
   pData = pData & "|" & Format_Number(mSumRent(TYPE_C))
   pData = pData & "|" & Format_Number(mSumRent(TYPE_V))
   pData = pData & "|" & Format_Number(mSumRent(TYPE_O))
   pData = pData & "|" & Format_Number(mSumRent(TYPE_S))
   pData = pData & "|" & Format_Number(pSumInGroup(0))
   pData = pData & "|" & Format_Number(pSumInGroup(5))
   pData = pData & ";"
   
   Call CalTable(mVSP, pcol, pformat, pData, texHi)
    
   mVSP.TableBorder = tbAll
   
   pformat = ">853|>3|>93|>90|>81|>81|>93|>81|>100|>75;"
   
   pSumInGroup(1) = mSumDrive(TYPE_W) + mSumDrive(TYPE_M) + mSumDrive(TYPE_C) + mSumDrive(TYPE_V) + mSumDrive(TYPE_O) + mSumDrive(TYPE_S)
   pData = "รวมค่าเช่าและค่าพนักงานขับ/ควบคุม"
   pData = pData & "|"
   pData = pData & "|" & Format_Number(mSumDrive(TYPE_W) + mSumRent(TYPE_W))
   pData = pData & "|" & Format_Number(mSumDrive(TYPE_M) + mSumRent(TYPE_M))
   pData = pData & "|" & Format_Number(mSumDrive(TYPE_C) + mSumRent(TYPE_C))
   pData = pData & "|" & Format_Number(mSumDrive(TYPE_V) + mSumRent(TYPE_V))
   pData = pData & "|" & Format_Number(mSumDrive(TYPE_O) + mSumRent(TYPE_O))
   pData = pData & "|" & Format_Number(mSumDrive(TYPE_S) + mSumRent(TYPE_S))
   pData = pData & "|" & Format_Number(pSumInGroup(1) + pSumInGroup(0))
   pData = pData & "|" & " "
   pData = pData & ";"
   If mSumInGroup(1) > 0 Then
      Call CalTable(mVSP, pcol, pformat, pData, texHi)
   End If

   ' ****  บรรทัด รวมส่วนลด  ****
   pSumInGroup(2) = mSumDiscount(TYPE_W) + mSumDiscount(TYPE_M) + mSumDiscount(TYPE_C) + mSumDiscount(TYPE_V) + mSumDiscount(TYPE_O) + mSumDiscount(TYPE_S)
   pData = "รวมส่วนลด"
   pData = pData & "|"
   pData = pData & "|" & Format_Number(mSumDiscount(TYPE_W))
   pData = pData & "|" & Format_Number(mSumDiscount(TYPE_M))
   pData = pData & "|" & Format_Number(mSumDiscount(TYPE_C))
   pData = pData & "|" & Format_Number(mSumDiscount(TYPE_V))
   pData = pData & "|" & Format_Number(mSumDiscount(TYPE_O))
   pData = pData & "|" & Format_Number(mSumDiscount(TYPE_S))
   pData = pData & "|" & Format_Number(pSumInGroup(2))
   pData = pData & "|" & " "
   pData = pData & ";"
   If pSumInGroup(2) > 0 Then Call CalTable(mVSP, pcol, pformat, pData, texHi)
 
   pSumInGroup(3) = mSumVat(TYPE_W) + mSumVat(TYPE_M) + mSumVat(TYPE_C) + mSumVat(TYPE_V) + mSumVat(TYPE_O) + mSumVat(TYPE_S)
   pSumInGroup(3) = mSumInGroup(3) + mSumExVat(TYPE_W) + mSumExVat(TYPE_M) + mSumExVat(TYPE_C) + mSumExVat(TYPE_V) + mSumExVat(TYPE_O) + mSumExVat(TYPE_S)
   
   If pSumInGroup(3) <> (mSumInGroup(0) + pSumInGroup(1) - pSumInGroup(2)) Then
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
   pData = pData & "|" & Format_Number(pSumInGroup(3))
   pData = pData & "|" & " "
   pData = pData & ";"
   
   Call CalTable(mVSP, pcol, pformat, pData, texHi)
      
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SumGroup")
   Err.Raise gErrhandler.LastErrNo, "SumGroup", gErrhandler.LastErrMsg
End Function

Private Sub PrintSignName()
On Error GoTo ErrHandle
Dim pformat As String
Dim pData As String
Dim pcol() As Long
Dim texHi As Double
Dim pLastY As Double
Dim tmpPenStyle As PenStyleSettings
Dim tmpGapUnderCharacter As Long
Dim tmpFontSize As Long

   tmpGapUnderCharacter = 75

   pformat = "<28|>6|^22|<6|>6|^22|<8;"

   If mCreatename = "" Then GoTo BEFORE_EXIT
   texHi = 0
   Call CalSignName(0, texHi)
   
   If mVSP.SaveFile Then
      If Not mVSP.CancelPrintFile Then mVSP.CancelPrintFile = True
   End If

   tmpFontSize = mVSP.FontSize
   mVSP.FontSize = 14
   mVSP.TableBorder = tbNone

   pData = "||||||;"
   Call mVSP.AddTable(pformat, "", pData, pcol())
   pData = "||||||;"
   Call mVSP.AddTable(pformat, "", pData, pcol())


   pData = "|ลงชื่อ||ผู้จัดทำ|ลงชื่อ||ผู้ตรวจทาน;"
   Call mVSP.AddTable(pformat, "", pData, pcol())

   pLastY = mVSP.currentY
   tmpPenStyle = mVSP.penStyle

   mVSP.penStyle = psDot
   mVSP.currentY = mVSP.currentY - tmpGapUnderCharacter
   Call DrawLineHorizonSpecial(mVSP, pcol, pformat, 3, 3)
   Call DrawLineHorizonSpecial(mVSP, pcol, pformat, 6, 6)

   mVSP.currentY = pLastY
   mVSP.penStyle = tmpPenStyle

   pData = "|(|" & mCreatename & "|)|(|" & mVerifyName & "|);"
   Call mVSP.AddTable(pformat, "", pData, pcol())

   pLastY = mVSP.currentY
   tmpPenStyle = mVSP.penStyle

   mVSP.penStyle = psDot
   mVSP.currentY = mVSP.currentY - tmpGapUnderCharacter
   Call DrawLineHorizonSpecial(mVSP, pcol, pformat, 3, 3)
   Call DrawLineHorizonSpecial(mVSP, pcol, pformat, 6, 6)

   mVSP.currentY = pLastY
   mVSP.penStyle = tmpPenStyle


   '--------------------------------------------------------------------------------

   pData = "|ตำแหน่ง|" & mCreatePos & "||ตำแหน่ง|" & mVerifyPos & "|;"
   Call mVSP.AddTable(pformat, "", pData, pcol())

   pLastY = mVSP.currentY
   tmpPenStyle = mVSP.penStyle

   mVSP.penStyle = psDot
   mVSP.currentY = mVSP.currentY - tmpGapUnderCharacter
   Call DrawLineHorizonSpecial(mVSP, pcol, pformat, 3, 3)
   Call DrawLineHorizonSpecial(mVSP, pcol, pformat, 6, 6)


   mVSP.currentY = pLastY
   mVSP.penStyle = tmpPenStyle

   '--------------------------------------------------------------------------------

   pData = "|วันที่|" & mCreateDate & "||วันที่|" & mVerifyDate & "|;"
   Call mVSP.AddTable(pformat, "", pData, pcol())

   pLastY = mVSP.currentY
   tmpPenStyle = mVSP.penStyle

   mVSP.penStyle = psDot
   mVSP.currentY = mVSP.currentY - tmpGapUnderCharacter
   Call DrawLineHorizonSpecial(mVSP, pcol, pformat, 3, 3)
   Call DrawLineHorizonSpecial(mVSP, pcol, pformat, 6, 6)
   mVSP.currentY = pLastY
   mVSP.penStyle = tmpPenStyle

   '--------------------------------------------------------------------------------


   mVSP.currentY = pLastY
   mVSP.penStyle = tmpPenStyle
   mVSP.FontSize = tmpFontSize
   
   If mVSP.SaveFile Then
      If mVSP.CancelPrintFile Then mVSP.CancelPrintFile = False
   End If
   

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintSignName")
   Err.Raise gErrhandler.LastErrNo, "PrintSignName", gErrhandler.LastErrMsg
End Sub

Private Function N02Dash(pString As Variant, Optional pformat As String, Optional ReplaceStr As String = "-") As String
On Error GoTo ErrHandle
   If Val(Replace(pString, ",", "")) = 0 Then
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

'Private Sub CalTextHeight(ByVal textFormat As String, ByVal textCal As String, ByRef textHeight As Double)
'    mvsp.CalcTable = VSP_CalTable(textFormat, mvsp.PageWidth - mvsp.MarginLeft - mvsp.MarginRight, pCol(), VSP_NEW_LINE) & textCal
'    textHeight = textHeight + mvsp.TextHei
'End Sub
