VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSR219_1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME As String = "clsRptEMSR219_1"
Private Const C_REPORT_NO As String = "EMSR219_1"
Private WithEvents mVSP  As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mParam As clsParameter
Private Const C_ORIENTATION = orLandscape

Private Enum COL
   DOH_NO = 0
   RENT_ORG_ID
   RENT_ORG_CODE
   RENT_ORG_NAME
   OWN_ORG_ID
   OWN_ORG_CODE
   OWN_ORG_NAME
   TOT_WORK_W
   TOT_WORK_M
   TOT_WORK_C
   TOT_WORK_V
   TOT_WORK_O
   TOT_WORK_F
   TOT_WORK_R
   TOT_WORK_S
   TOT_WORK_N
   TOT_WORK_U
   TOT_RENT_W
   TOT_RENT_M
   TOT_RENT_C
   TOT_RENT_V
   TOT_RENT_O
   TOT_RENT_S
   TOT_RENT_N
   TOT_DRIVE_W
   TOT_DRIVE_M
   TOT_DRIVE_C
   TOT_DRIVE_V
   TOT_DRIVE_O
   TOT_DRIVE_S
   TOT_DRIVE_N
   TOT_DISCOUNT_W
   TOT_DISCOUNT_C
   TOT_DISCOUNT_V
   TOT_DISCOUNT_O
   TOT_DISCOUNT_S
   TOT_VAT_W
   TOT_VAT_C
   TOT_VAT_V
   TOT_VAT_O
   TOT_VAT_S
   TOT_EXC_VAT_W
   TOT_EXC_VAT_M
   TOT_EXC_VAT_C
   TOT_EXC_VAT_V
   TOT_EXC_VAT_O
   TOT_EXC_VAT_S
   TOT_EXC_VAT_N
   GATHER_FLAG
   count
End Enum

Private Type tEquip
   'sRenterID as String
   'sRenterCode as String
   'sRenterName as String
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
   'sRenterType As String
End Type

Private Type tEquipRentInfo
   nRowCount As Long
   aEquip() As tEquip
End Type

Private mEquipRent As tEquipRentInfo

Private Const TYPE_W = 0
Private Const TYPE_M = 1
Private Const TYPE_C = 2
Private Const TYPE_V = 3
Private Const TYPE_O = 4
Private Const TYPE_S = 5
Private Const TYPE_N = 6
Private Const TYPE_U = 7
Private Const TYPE_COUNT = 8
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

Private mTotSumRent() As Double
Private mPrintTot As Boolean

Private mSumInGroup() As Double
Private mSumRecordCount As Long

Private mReportCondition As String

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
   
End With


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeaderTable")
   Err.Raise gErrhandler.LastErrNo, "PrintHeaderTable", gErrhandler.LastErrMsg
End Sub

Private Sub PrintFooterSummary()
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
Dim totalRent As Double
Dim i As Long
With mVSP

' ****  บรรทัด รวมรายการ  ****
      mSumInGroup(0) = mSumRent(TYPE_W) + mSumRent(TYPE_M) + mSumRent(TYPE_C) + mSumRent(TYPE_V) + mSumRent(TYPE_O) + mSumRent(TYPE_S)
      mSumInGroup(5) = mSumDrive(TYPE_W) + mSumDrive(TYPE_M) + mSumDrive(TYPE_C) + mSumDrive(TYPE_V) + mSumDrive(TYPE_O) + mSumDrive(TYPE_S)
           
      pData = "|รวม " & mSumRecordCount & " รายการ"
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
      
      pCurY = .currentY

      
      pformat = "!0|>853|>2|>93|>90|>81|>81|>93|>81|>100|>75;"
      Call mVSP.AddTable(pformat, "", pData, pcol(), , , , , False)
      
      mSumInGroup(1) = mSumDrive(TYPE_W) + mSumDrive(TYPE_M) + mSumDrive(TYPE_C) + mSumDrive(TYPE_V) + mSumDrive(TYPE_O) + mSumDrive(TYPE_S)
   
      pData = "|รวมค่าเช่าและค่าพนักงานขับ/ควบคุม"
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
      
      If mSumInGroup(1) > 0 Then Call mVSP.AddTable(pformat, "", pData, pcol(), , , , , False)

      mSumInGroup(2) = mSumDiscount(TYPE_W) + mSumDiscount(TYPE_M) + mSumDiscount(TYPE_C) + mSumDiscount(TYPE_V) + mSumDiscount(TYPE_O) + mSumDiscount(TYPE_S)
      pData = "|รวมส่วนลด"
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
      If mSumInGroup(2) > 0 Then Call mVSP.AddTable(pformat, "", pData, pcol(), , , , , False)


      mSumInGroup(3) = mSumVat(TYPE_W) + mSumVat(TYPE_M) + mSumVat(TYPE_C) + mSumVat(TYPE_V) + mSumVat(TYPE_O) + mSumVat(TYPE_S)
      mSumInGroup(3) = mSumInGroup(3) + mSumExVat(TYPE_W) + mSumExVat(TYPE_M) + mSumExVat(TYPE_C) + mSumExVat(TYPE_V) + mSumExVat(TYPE_O) + mSumExVat(TYPE_S)
      If mSumInGroup(3) <> (mSumInGroup(0) + mSumInGroup(1) - mSumInGroup(2)) Then
         pData = "|รวม Vat 7%"
      Else
         pData = "|รวมทั้งหมด"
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
      
      Call mVSP.AddTable(pformat, "", pData, pcol(), , , , , False)
      
      'รวมทั้งสิ้น
      mTotSumRent(TYPE_W) = mTotSumRent(TYPE_W) + mSumVat(TYPE_W) + mSumExVat(TYPE_W)
      mTotSumRent(TYPE_M) = mTotSumRent(TYPE_M) + mSumVat(TYPE_M) + mSumExVat(TYPE_M)
      mTotSumRent(TYPE_C) = mTotSumRent(TYPE_C) + mSumVat(TYPE_C) + mSumExVat(TYPE_C)
      mTotSumRent(TYPE_V) = mTotSumRent(TYPE_V) + mSumVat(TYPE_V) + mSumExVat(TYPE_V)
      mTotSumRent(TYPE_O) = mTotSumRent(TYPE_O) + mSumVat(TYPE_O) + mSumExVat(TYPE_O)
      mTotSumRent(TYPE_S) = mTotSumRent(TYPE_S) + mSumVat(TYPE_S) + mSumExVat(TYPE_S)
      
      
      If mPrintTot Then
         totalRent = mTotSumRent(TYPE_W) + mTotSumRent(TYPE_M) + mTotSumRent(TYPE_C) + mTotSumRent(TYPE_V) + mTotSumRent(TYPE_O) + mTotSumRent(TYPE_S)
         pData = "|รวมทั้งสิ้น"
         pData = pData & "|"
         pData = pData & "|" & Format_Number(mTotSumRent(TYPE_W))
         pData = pData & "|" & Format_Number(mTotSumRent(TYPE_M))
         pData = pData & "|" & Format_Number(mTotSumRent(TYPE_C))
         pData = pData & "|" & Format_Number(mTotSumRent(TYPE_V))
         pData = pData & "|" & Format_Number(mTotSumRent(TYPE_O))
         pData = pData & "|" & Format_Number(mTotSumRent(TYPE_S))
         pData = pData & "|" & Format_Number(totalRent)
         pData = pData & "|" & " "
         pData = pData & ";"
         Call mVSP.AddTable(pformat, "", pData, pcol(), , , , , False)
      End If
      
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
   mOverleyY = mVSP.currentY
'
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

Private Function E2_RepEMSR219_1() As Boolean
On Error GoTo ErrHandle
Dim pSASDIN As Long
Dim pSASDOUT As Long
Dim sData As String
Dim sOutput As String
Dim sRow As Long
Dim i As Long
Dim pData() As String
Dim pMsg As String
Dim oldOrg As String
Dim oldDOH As String
Dim count As Long
Dim pYearMonthFr As String
Dim pYearMonthTo As String
Dim cls As clsPipeData

  Dim blnEOF As Boolean

   E2_RepEMSR219_1 = False

   pSASDIN = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASDIN) Then GoTo BEFORE_EXIT
   
   mReportCondition = "เงื่อนไข : "
   
   If mORG_CODE_FR <> gConstOrgFormat And mORG_CODE_TO <> gConstOrgFormat And mORG_CODE_FR <> mORG_CODE_TO Then
      mReportCondition = mReportCondition & "ศูนย์เครื่องจักรกล จาก " & mORG_CODE_FR & " " & frmEMSS225.txtOrgName(53).Text
      mReportCondition = mReportCondition & " ถึง " & mORG_CODE_TO & " " & frmEMSS225.txtOrgName(54).Text & ", "
   ElseIf mORG_CODE_FR <> gConstOrgFormat Then
      mReportCondition = mReportCondition & "ศูนย์เครื่องจักรกล " & mORG_CODE_FR & " " & frmEMSS225.txtOrgName(53).Text & ", "
   End If
   
   mReportCondition = mReportCondition & "แสดงรายงานตาม เครื่องจักรกล, " & mDATA_TYPE_NAME
   
   ' *** input Data ***
   mSERVICE_OPTION_1 = "1" ' Hard Code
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
   If Not cls.init(gSASc, RowPipe, sRow, COL.count, pSASDOUT) Then GoTo BEFORE_EXIT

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

   E2_RepEMSR219_1 = True

BEFORE_EXIT:
   Call gSASc.SASDFree(pSASDIN)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "E2_RepEMSR219_1")
   Err.Raise gErrhandler.LastErrNo, "E2_RepEMSR219_1", gErrhandler.LastErrMsg
   Resume
End Function

'Render Row Pipe (Column Pipe too low)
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
   Dim valW As String: Dim valM As String: Dim valC As String: Dim valV As String: Dim valO As String: Dim valS As String
   Dim valSum As Double
   Dim pGatherFlag As String
  
   ReDim mSumRent(0 To TYPE_COUNT - 1) As Double
   ReDim mSumDrive(0 To TYPE_COUNT - 1) As Double
   ReDim mSumDiscount(0 To TYPE_COUNT - 1) As Double
   ReDim mSumVat(0 To TYPE_COUNT - 1) As Double
   ReDim mSumExVat(0 To TYPE_COUNT - 1) As Double
   ReDim mSumInGroup(0 To 5) As Double
   
   ReDim mTotSumRent(0 To TYPE_COUNT - 1) As Double
   
   PrintReport = False
   Call E2_RepEMSR219_1
      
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

   'recordCount = val(mParam.GetValuesByName("C_DATA_COUNT"))
   recordCount = mEquipRent.nRowCount
     
   For i = 0 To recordCount - 1
      mPrintTot = False
      
      If i = 0 Then
         mSumRecordCount = 0
         'pGatherFlag = mParam.GetValuesByName("C_GATHER_FLAG[" & i & "]")
         pGatherFlag = mEquipRent.aEquip(i).GatherFlag
      ElseIf i > 0 Then
         If pGatherFlag <> mEquipRent.aEquip(i).GatherFlag Then
            PrintFooterSummary
            mSumRecordCount = 0
            
            ReDim mSumRent(0 To TYPE_COUNT - 1) As Double
            ReDim mSumDrive(0 To TYPE_COUNT - 1) As Double
            ReDim mSumDiscount(0 To TYPE_COUNT - 1) As Double
            ReDim mSumVat(0 To TYPE_COUNT - 1) As Double
            ReDim mSumExVat(0 To TYPE_COUNT - 1) As Double
            ReDim mSumInGroup(0 To 5) As Double
            
            'pGatherFlag = mParam.GetValuesByName("C_GATHER_FLAG[" & i & "]")
            pGatherFlag = mEquipRent.aEquip(i).GatherFlag
            .NewPage
         End If
      End If
      mSumRecordCount = mSumRecordCount + 1
'      pData = "|" & Format_Machine(mParam.GetValuesByName("C_DOH_NO[" & i & "]"), True)
'      pData = pData & "|" & Format_Org(mParam.GetValuesByName("C_OWN_ORG_CODE[" & i & "]"), True)
'      pData = pData & "|" & mParam.GetValuesByName("C_TOT_WORK_W[" & i & "]")
'      pData = pData & "|" & mParam.GetValuesByName("C_TOT_WORK_M[" & i & "]")
'      pData = pData & "|" & mParam.GetValuesByName("C_TOT_WORK_C[" & i & "]")
'      pData = pData & "|" & mParam.GetValuesByName("C_TOT_WORK_V[" & i & "]")
'      pData = pData & "|" & mParam.GetValuesByName("C_TOT_WORK_O[" & i & "]")
'      pData = pData & "|" & mParam.GetValuesByName("C_TOT_WORK_F[" & i & "]")
'      pData = pData & "|" & mParam.GetValuesByName("C_TOT_WORK_R[" & i & "]")
'      pData = pData & "|" & mParam.GetValuesByName("C_TOT_WORK_S[" & i & "]")
'      pData = pData & "|" & mParam.GetValuesByName("C_TOT_WORK_N[" & i & "]")
'      pData = pData & "|" & mParam.GetValuesByName("C_TOT_WORK_U[" & i & "]")
      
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
      
'      valW = CDbl(mParam.GetValuesByName("C_TOT_RENT_W[" & i & "]"))
'      valM = CDbl(mParam.GetValuesByName("C_TOT_RENT_M[" & i & "]"))
'      valC = CDbl(mParam.GetValuesByName("C_TOT_RENT_C[" & i & "]"))
'      valV = CDbl(mParam.GetValuesByName("C_TOT_RENT_V[" & i & "]"))
'      valO = CDbl(mParam.GetValuesByName("C_TOT_RENT_O[" & i & "]"))
'      valS = CDbl(mParam.GetValuesByName("C_TOT_RENT_S[" & i & "]"))
'      valSum = CDbl(valW) + CDbl(valM) + CDbl(valC) + CDbl(valV) + CDbl(valO) + CDbl(valS)
      
      valW = mEquipRent.aEquip(i).TotRentW
      valM = mEquipRent.aEquip(i).TotRentM
      valC = mEquipRent.aEquip(i).TotRentC
      valV = mEquipRent.aEquip(i).TotRentV
      valO = mEquipRent.aEquip(i).TotRentO
      valS = mEquipRent.aEquip(i).TotRentS
      valSum = CDbl(valW) + CDbl(valM) + CDbl(valC) + CDbl(valV) + CDbl(valO) + CDbl(valS)
      
      mSumRent(TYPE_W) = mSumRent(TYPE_W) + CDbl(valW)
      mSumRent(TYPE_M) = mSumRent(TYPE_M) + CDbl(valM)
      mSumRent(TYPE_C) = mSumRent(TYPE_C) + CDbl(valC)
      mSumRent(TYPE_V) = mSumRent(TYPE_V) + CDbl(valV)
      mSumRent(TYPE_O) = mSumRent(TYPE_O) + CDbl(valO)
      mSumRent(TYPE_S) = mSumRent(TYPE_S) + CDbl(valS)
      
      pData = pData & "|" & Format_Number(valW)
      pData = pData & "|" & Format_Number(valM)
      pData = pData & "|" & Format_Number(valC)
      pData = pData & "|" & Format_Number(valV)
      pData = pData & "|" & Format_Number(valO)
      pData = pData & "|" & Format_Number(valS)
      pData = pData & "|" & Format_Number(valSum)
      
'      valW = mParam.GetValuesByName("C_TOT_DRIVE_W[" & i & "]")
'      valM = mParam.GetValuesByName("C_TOT_DRIVE_M[" & i & "]")
'      valC = mParam.GetValuesByName("C_TOT_DRIVE_C[" & i & "]")
'      valV = mParam.GetValuesByName("C_TOT_DRIVE_V[" & i & "]")
'      valO = mParam.GetValuesByName("C_TOT_DRIVE_O[" & i & "]")
'      valS = mParam.GetValuesByName("C_TOT_DRIVE_S[" & i & "]")
'      valSum = CDbl(valW) + CDbl(valM) + CDbl(valC) + CDbl(valV) + CDbl(valO) + CDbl(valS)
'      pData = pData & "|" & Format_Number(valSum) & ";"
      
      valW = mEquipRent.aEquip(i).TotDriveW
      valM = mEquipRent.aEquip(i).TotDriveM
      valC = mEquipRent.aEquip(i).TotDriveC
      valV = mEquipRent.aEquip(i).TotDriveV
      valO = mEquipRent.aEquip(i).TotDriveO
      valS = mEquipRent.aEquip(i).TotDriveS
      valSum = CDbl(valW) + CDbl(valM) + CDbl(valC) + CDbl(valV) + CDbl(valO) + CDbl(valS)
      pData = pData & "|" & Format_Number(valSum) & ";"
      
      mSumDrive(TYPE_W) = mSumDrive(TYPE_W) + CDbl(valW)
      mSumDrive(TYPE_M) = mSumDrive(TYPE_M) + CDbl(valM)
      mSumDrive(TYPE_C) = mSumDrive(TYPE_C) + CDbl(valC)
      mSumDrive(TYPE_V) = mSumDrive(TYPE_V) + CDbl(valV)
      mSumDrive(TYPE_O) = mSumDrive(TYPE_O) + CDbl(valO)
      mSumDrive(TYPE_S) = mSumDrive(TYPE_S) + CDbl(valS)
      
'      mSumExVat(TYPE_W) = mSumExVat(TYPE_W) + CDbl(mParam.GetValuesByName("C_TOT_EXC_VAT_W[" & i & "]"))
'      mSumExVat(TYPE_M) = mSumExVat(TYPE_M) + CDbl(mParam.GetValuesByName("C_TOT_EXC_VAT_M[" & i & "]"))
'      mSumExVat(TYPE_C) = mSumExVat(TYPE_C) + CDbl(mParam.GetValuesByName("C_TOT_EXC_VAT_C[" & i & "]"))
'      mSumExVat(TYPE_V) = mSumExVat(TYPE_V) + CDbl(mParam.GetValuesByName("C_TOT_EXC_VAT_V[" & i & "]"))
'      mSumExVat(TYPE_O) = mSumExVat(TYPE_O) + CDbl(mParam.GetValuesByName("C_TOT_EXC_VAT_O[" & i & "]"))
'      mSumExVat(TYPE_S) = mSumExVat(TYPE_S) + CDbl(mParam.GetValuesByName("C_TOT_EXC_VAT_S[" & i & "]"))
      
      mSumExVat(TYPE_W) = mSumExVat(TYPE_W) + mEquipRent.aEquip(i).TotExcVatW
      mSumExVat(TYPE_M) = mSumExVat(TYPE_M) + mEquipRent.aEquip(i).TotExcVatM
      mSumExVat(TYPE_C) = mSumExVat(TYPE_C) + mEquipRent.aEquip(i).TotExcVatC
      mSumExVat(TYPE_V) = mSumExVat(TYPE_V) + mEquipRent.aEquip(i).TotExcVatV
      mSumExVat(TYPE_O) = mSumExVat(TYPE_O) + mEquipRent.aEquip(i).TotExcVatO
      mSumExVat(TYPE_S) = mSumExVat(TYPE_S) + mEquipRent.aEquip(i).TotExcVatS
      
'      mSumDiscount(TYPE_W) = mSumDiscount(TYPE_W) + CDbl(mParam.GetValuesByName("C_TOT_DISCOUNT_W[" & i & "]"))
'      mSumDiscount(TYPE_M) = mSumDiscount(TYPE_M) + 0
'      mSumDiscount(TYPE_C) = mSumDiscount(TYPE_C) + CDbl(mParam.GetValuesByName("C_TOT_DISCOUNT_C[" & i & "]"))
'      mSumDiscount(TYPE_V) = mSumDiscount(TYPE_V) + CDbl(mParam.GetValuesByName("C_TOT_DISCOUNT_V[" & i & "]"))
'      mSumDiscount(TYPE_O) = mSumDiscount(TYPE_O) + CDbl(mParam.GetValuesByName("C_TOT_DISCOUNT_O[" & i & "]"))
'      mSumDiscount(TYPE_S) = mSumDiscount(TYPE_S) + CDbl(mParam.GetValuesByName("C_TOT_DISCOUNT_S[" & i & "]"))
'
      mSumDiscount(TYPE_W) = mSumDiscount(TYPE_W) + mEquipRent.aEquip(i).TotDiscountW
      mSumDiscount(TYPE_M) = mSumDiscount(TYPE_M) + 0
      mSumDiscount(TYPE_C) = mSumDiscount(TYPE_C) + mEquipRent.aEquip(i).TotDiscountC
      mSumDiscount(TYPE_V) = mSumDiscount(TYPE_V) + mEquipRent.aEquip(i).TotDiscountV
      mSumDiscount(TYPE_O) = mSumDiscount(TYPE_O) + mEquipRent.aEquip(i).TotDiscountO
      mSumDiscount(TYPE_S) = mSumDiscount(TYPE_S) + mEquipRent.aEquip(i).TotDiscountS
      
'      mSumVat(TYPE_W) = mSumVat(TYPE_W) + CDbl(mParam.GetValuesByName("C_TOT_VAT_W[" & i & "]"))
'      mSumVat(TYPE_M) = mSumVat(TYPE_M) + 0
'      mSumVat(TYPE_C) = mSumVat(TYPE_C) + CDbl(mParam.GetValuesByName("C_TOT_VAT_C[" & i & "]"))
'      mSumVat(TYPE_V) = mSumVat(TYPE_V) + CDbl(mParam.GetValuesByName("C_TOT_VAT_V[" & i & "]"))
'      mSumVat(TYPE_O) = mSumVat(TYPE_O) + CDbl(mParam.GetValuesByName("C_TOT_VAT_O[" & i & "]"))
'      mSumVat(TYPE_S) = mSumVat(TYPE_S) + CDbl(mParam.GetValuesByName("C_TOT_VAT_S[" & i & "]"))
'
      mSumVat(TYPE_W) = mSumVat(TYPE_W) + mEquipRent.aEquip(i).TotVatW
      mSumVat(TYPE_M) = mSumVat(TYPE_M) + 0
      mSumVat(TYPE_C) = mSumVat(TYPE_C) + mEquipRent.aEquip(i).TotVatC
      mSumVat(TYPE_V) = mSumVat(TYPE_V) + mEquipRent.aEquip(i).TotVatV
      mSumVat(TYPE_O) = mSumVat(TYPE_O) + mEquipRent.aEquip(i).TotVatO
      mSumVat(TYPE_S) = mSumVat(TYPE_S) + mEquipRent.aEquip(i).TotVatS
      
      If i = recordCount - 1 Then
         If mCreatename <> "" Then
            Call CalSignName
         End If
      End If

      pformat = "!0|^100|^68|>50|>50|>50|>50|>50|>50|>50|>57|>50|>50          |>50|>54|>74|>2            |>93|>90|>81|>81|>93|>81|>100|>75;"
      Call mVSP.AddTable(pformat, "", pData, pcol(), , , , , False)
   
      'flgsave_pr_Head = True

   Next i
   
   mPrintTot = True
        
   Call PrintFooterSummary
      
   Call PrintSignName
         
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
Private Sub CalSignName()
On Error GoTo ErrHandle
Dim pformat As String
Dim pData As String
Dim pcol() As Long
Dim texHi As Double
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

   pformat = "<34|>6|^20|<6|>6|^20|<8;"
   

   texHi = 0
   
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
   
   Call ChkNewPage(texHi + 1500)
   
   
   mVSP.FontSize = tmpFontSize
   mVSP.TableBorder = tmpBorder
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CalSignName")
   Err.Raise gErrhandler.LastErrNo, "CalSignName", gErrhandler.LastErrMsg
End Sub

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

