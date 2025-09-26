Attribute VB_Name = "modUtil"
Option Explicit
Private Const MODULE_NAME = "modUtil"

'#################  smtis ##################
Public gHostSmtis As String
Public gPortSmtis As String
Public gHostSmtisInsure As String
Public gPortSmtisInsure As String
Public gHostSmtisNotice As String
Public gPortSmtisNotice As String
Public gHostSmtisImportTemplate As String
Public gPortSmtisImportTemplate As String
Public gHostSmtisRegister As String
Public gPortSmtisRegister As String
Public gHostSmtisGps As String
Public gPortSmtisGps As String

' File ID
Public gTemplateFileIdEquip As String
Public gTemplateFileIdEquipRepl As String
Public gTemplateFileIdE2P126 As String
Public gTemplateFileIdEc1 As String
Public gTemplateFileIdOffEq As String
Public gTemplateFileIdSurvey As String
Public gTemplateFileIdBankOnline As String

' Implement OT
Public gRentOTImplementFlag As String
Public gRentOTImplementDate As String

Public Const gConstSerailSmtis = "afshfhafhdgfadsgjgdsjsa"
Public gAppPathSmtis As String
'###########################################

'#################  notice ##################
Public gNoticePath As String
Public gNoticeFileType As String
'###########################################

'#################  sasm key , sasq key ##################
Public Const gSasmKey = "e4tiqerogkdnisdkscdf"
Public Const gSasqKey = "834kfjg8kwsoiu4g8d4lkdfj"
'###########################################

'############# TIME ##############
Public gDiffTime As Date

Public gDBMode As String
Public gAppPathReport As String
Public gVersion As String
Public gTitle As String
Public gUserName  As String
Public gDetail As String
Public Const TESTING_TIME = False
Public gUser As clsUser
Public gWaitCallService As Boolean
Public APP_ID As String

Public gAccImplementFlag As Boolean
Public gAccImplementDate As String

Public gFLAG_4USE_RF201 As Boolean    ' flag for report rf201

Public hwnd_frmMainmenu As Long

Public gLog As clsLogFile

Private Declare Function SetParent Lib "user32" (ByVal hWndChild As Long, ByVal hWndNewParent As Long) As Long
Private Declare Function SetFocus Lib "user32" (ByVal hWnd As Long) As Long

'Public gErrhandler As New ErrorHandler
'' CURRENT DATE TIME
Public gCurrentDateTime As String
Public gCurrentDate As String
Public gDatabaseMode As String

'' PRINT RTF
Public Const DEFAULT_FONT_NAME = "TH SarabunPSK"

'' F126
Public Const CONST_DOCTYPE_MACHINE = "0" ' เครื่องจักร
Public Const CONST_DOCTYPE_ITEM = "1" ' พัสดุ

Private Const CONST_PROVINCE_CODE_BANGKOK = "P2"

Private mLogFile As Collection

Public Type GXColumn
   Col_Type As jgexColumnTypeConstants
   Col_Edit As jgexEditTypeConstants
   Col_Name As String
   Col_Width As Long
   Col_TxtAlign As jgexAlignmentConstants
   Col_ButtonStyle As jgexButtonStyleConstants
   Col_MaxLength As Long
   Col_Visible As Boolean
End Type

Public Enum Enum_Format_address
   FUll_ADDR = 0
   SHORT_ADDR
End Enum

Public Enum Enum_EQUIP_TRAN
   AddEq = 0
   SEND = 1
   Recieve = 2
End Enum

Public Type OrgAddressType
   addrNo As String
   addrSoi As String
   addrMoo As String
   addrBuilding As String
   addrRoad As String
   addrTumbon As String
   addrAmphur As String
   addrPostCode As String
   addrPrvName As String
   addrPrvCode As String
   fullAddr As String
   shortAddr As String
End Type

Public Type F126Type
   trans_id As String
   DOH_NO As String
   DOC_TYPE As String
   DOC_DATE As String
   
   old_org_code As String
   old_org_name As String
   new_org_code As String
   new_org_name As String
   
   APPR_DATE As String
   p126_audit_name As String
   p126_audit_pos As String
   p126_audit_date As String
   p126_acc_name As String
   p126_acc_pos As String
   p126_acc_date As String
   p126_sender_name As String
   p126_sender_pos As String
   p126_sender_date As String
   p126_store_name As String
   p126_store_pos As String
   p126_store_date As String
   p126_head_store_name  As String
   p126_head_store_pos As String
   p126_head_store_date As String
   p126_appr_name As String
   p126_appr_pos As String
   p126_appr_date As String
   p126_head_off_name As String
   p126_head_off_pos As String
   p126_head_off_date As String
   total_page As Long
   current_page As Long
   f104_no As String 'ใบเบิก
   f104_date As String
   f128_no As String 'ใบสั่งซื้อสั่งจ้าง
   f128_date As String
   other_doc_no As String 'เอกสารอื่นๆ
   other_doc_date  As String
   send_doc_no As String 'ใบส่งของผู้ขาย
   send_doc_date As String
   supplier_name As String
   bShowMoney As Boolean
   bShowSummaryThai As Boolean
End Type
Public Type F126Detail
   item_count As Long
   unit As String
   make_code As String
   doh_code As String
   detail As String
   amount As Long
End Type
'****** ORG ******
Public Type OrgLevel
   Department As String
   Region As String
   Province As String
   Amphur As String
   DepartmentName As String
   RegionName As String
   ProvinceName As String
   AmphurName As String
End Type

Public Type OrgIntType
   Internal As String
   External As String
End Type

Public Type OrgTask
   Constract As String
   Maintenance As String
   Support As String
   ConstractName As String
   MaintenanceName As String
   SupportName As String
End Type

Public Type expectDate
   Working As String
   NonWorking As String
   WorkingName As String
   NonWorkingName As String
   Date As String
   DateName As String
   month As String
   monthName As String
End Type

Public Type TypeOrgCenter
   Org_Center_Y_Code As String
   Org_Center_Y_Name As String
   Org_Center_N_Code As String
   Org_Center_N_Name As String
End Type

Public Type TypeStatus
   Status_Y_Code As String
   Status_Y_Name As String
   Status_N_Code As String
   Status_N_Name As String
End Type

'****** E1 ******
Public Type BudgetType
   Gov_Code As String
   Gov_Desc As String
   NonGov_Code As String
   NonGov_Desc As String
End Type
Public gBudgetType As BudgetType

Public Type BudgetEquipType
   Gov_Code As String
   Gov_Desc As String
   Gov_DOH_NO_Lenght As Long
   NonGov_Code As String
   NonGov_Desc As String
   NonGov_DOH_NO_Lenght As Long
End Type

Public Type ApplicationType
   App_E11_Code As String
   App_E11_Desc As String
   App_Part_Type_E As String
   App_E12_Code As String
   App_E12_Desc As String
   App_Part_Type_P As String
   App_E13_Code As String
   App_E13_Desc As String
   App_Part_Type_S As String
End Type

Public Type Req_Type
   Relation As String
   detail As String
   Detail_Service As String
End Type
Public gREQ_TYPE As Req_Type

Public Type eqStatus
   Rent As String          ' เช่า (อยู่ในสัญญาเช่า)
   Repair As String        ' อยู่ระหว่างซ่อม
   Wait_Repair As String        ' รอซ่อม
   Idle As String          ' ว่าง (ไม่มีสัญญาเช่า)
   Wait_Approve As String  ' เสนออนุมัติแทงจำหน่าย
   Wait_Disposal As String ' อนุมัติแทงจำหน่ายแล้ว
   Lock As String          ' Lock เครื่องจักรกล
   Lost As String          ' สูญหาย
   Transfer As String      ' โอนย้ายเข้างานเงินทุนหมุนเวียน
   Disposal As String      ' จำหน่ายแล้ว
 
   rentName As String
   RepairName As String
   IdleName As String
   Wait_ApproveName As String
   Wait_DisposalName As String
   Wait_RepairName As String
   LockName As String
   LostName As String
   TransferName As String
   DisposalName As String
End Type

Public Type WorkStatus
   Used As String
   UnUsed As String
   UsedName As String
   UnUsedName As String
End Type

Public Type Eqind
   Notuse As String     'ใช้งานไม่ได้
   VaryDecay As String  'ชำรุดมาก
   Decay As String      'ชำรุด
   Enough As String     'พอใช้
   Good As String       'ดี
   VeryGood As String   'ดีมาก
   Notuse_name  As String
   VaryDecay_name As String
   Decay_name As String
   Enough_name As String
   Good_name As String
   VeryGood_name As String
End Type

Public Type ReqPriority
   PriorityAll As String '0
   PriorityMaxinum As String     '1
   PriorityHigh As String  '2
   PriorityMedium As String      '3
   PriorityLow As String     '4
   PriorityMinimun As String       '5
   PriorityAllName As String 'ทั้งหมด
   PriorityMaxinumName As String     'มีความต้องการมากที่สุด
   PriorityHighName As String  'มีความต้องการมาก
   PriorityMediumName As String      'มีความต้องการ
   PriorityLowName As String     'มีความต้องการน้อย
   PriorityMinimunName As String       'มีความต้องการน้อยที่สุด
End Type

Public Type RegGroup
   NO As String         ' ไม่มี พ.ร.บ.
   Car As String        ' พ.ร.บ. รถยนต์
   Transport As String  ' พ.ร.บ. ขนส่งทางบก
End Type

Public Type AuditOpinion
   Keep As String         ' สมควรเก็บไว้ใช้งาน
   Disposal As String     ' สมควรจำหน่าย
   Transfer As String     ' หมดความจำเป็นสมควรโอนให้หน่วยงานอื่น
End Type

Public Type FlagForTrans
   Trans As String     ' โอนย้ายออก
   FromTrans As String ' มาจากการโอนย้าย
   Normal As String    ' ไม่มีการโอนย้าย
   TransName As String
   FromTransName As String
   NormalName As String
End Type

'********** E2 **********
'Public gEC1WorkYFlag As Boolean
Public Type RentType
   Annaul_Rate As String
   Monthly_Rate As String
   Daily_Rate As String
   Hourly_Rate As String
   Fund_Support_Vehicle As String
   Annaul_Rate_name As String
   Monthly_Rate_name As String
   Daily_Rate_name As String
   Hourly_Rate_name As String
   Fund_Support_Vehicle_name As String
End Type

Public Type RenterType
   Doh_Renter As String 'Code กรมทางหลวง
   Other_Gov_Renter As String 'Code หน่วยงานราชการอื่น
   Jur_Renter As String 'Code เอกชนนิติบุคคล
   Per_Renter As String 'Code บุคคลธรรมดา
   Doh_Renter_Name As String 'Name กรมทางหลวง
   Other_Gov_Renter_Name As String 'Name หน่วยงานราชการอื่น
   Jur_Renter_Name As String 'Name เอกชนนิติบุคคล
   Per_Renter_Name As String 'Name บุคคลธรรมดา
End Type

'****** E6 ******

Public Type ModulePrice
   PRICE As String
   PriceAndQuality As String
   PriceName As String
   PriceAndQualityName As String
End Type

Public Type FlagForRepair
   Repair As String     ' ขอซื้อเพื่อซ่อมเอง
   Stock As String      ' ขอซื้อเพื่อ Stock
   Private As String    ' ขอจ้าง
   RepairName As String
   StockName As String
   PrivateName As String
End Type

Public Type FlagForDel
   Delete As String   'สามารถลบได้
   Undelete As String 'ไม่สามารถลบได้
End Type

Public Type Committee_res
   Chairman  As String 'ประธานตรวจรับ
   Committee As String 'กรรมการตรวจรับ
   Operate As String 'เจ้าหน้าที่ตรวจรับพัสดุ
   Chairman_Name  As String 'ประธานตรวจรับ
   Committee_Name As String 'กรรมการตรวจรับ
   OPERATE_NAME As String 'เจ้าหน้าที่ตรวจรับพัสดุ
End Type

Public Type reqStatus
   Open As String       ' รอดำเนินการ
   OverOrg As String    ' ขอเบิกข้ามหน่วยงาน
   Request As String    ' ขออนุมัติวงเงิน
   Quotation As String  ' เปรียบเทียบราคา
   Approve As String    ' อนุมัติจัดซื้อ/จ้าง
   Procument As String  ' จัดซื้อ
   Close As String      ' ตรวจรับแล้ว
   Cancel As String     ' ยกเลิก
End Type

Public Type ProcureType
   IntOrg As String     ' เบิกภายในหน่วยงาน
   OverOrg As String    ' เบิกข้ามหน่วยงาน
   Private As String     ' จ้างซ่อม
End Type

Public Type PayType
   Stock As String     ' เบิกจากคลัง
   Procure As String    ' เบิกจากการจัดซื้อ
End Type

'################ E5 #############################
Public Type Major_Status
   MAJOR_STATUS_WAIT_CODE As String
   MAJOR_STATUS_WAIT_NAME As String
   MAJOR_STATUS_APP_CODE  As String
   MAJOR_STATUS_APP_NAME  As String
   MAJOR_STATUS_NO_APP_CODE  As String
   MAJOR_STATUS_NO_APP_NAME  As String
   MAJOR_STATUS_CANCEL_CODE As String
   MAJOR_STATUS_CANCEL_NAME As String
End Type

'################ E9 #############################
Public Type Req_Type_Code
   REQ_TYPE_REPLACE_CODE As String  'R' /* ขอทดแทน */
   REQ_TYPE_REPLACE_NAME As String  'R' /* ขอทดแทน */
   REQ_TYPE_ADD_CODE As String  'A' /* ขอเพิ่มเติม */
   REQ_TYPE_ADD_NAME As String  'A' /* ขอเพิ่มเติม */
   REQ_TYPE_SPECIAL_CODE As String  'S' /* ขอเพิ่มพิเศษ */
   REQ_TYPE_SPECIAL_NAME As String  'S' /* ขอเพิ่มพิเศษ */
End Type

Public Type E9_Doc_STS
   DOC_STS_OPEN_CODE As String 'O' /* อยู่ระหว่างการจัดทำแผน */
   DOC_STS_OPEN_NAME As String  'O' /* อยู่ระหว่างการจัดทำแผน */
   DOC_STS_WAIT_CODE As String  'W' /* เสนอ ps งพิจารณา */
   DOC_STS_WAIT_NAME As String  'W' /* เสนอ ps งพิจารณา */
   DOC_STS_CLOSE_CODE As String  'C' /* เสนอส่วนกลางพิจารณา */
   DOC_STS_CLOSE_NAME As String  'C' /* เสนอส่วนกลางพิจารณา */
End Type

'################ E11_E12 #############################

Public Type ReqStatus_F101
   Open As String
   OpenName As String
   Quotation As String
   QuotationName As String
   Tender As String
   TenderName As String
   ReserveReq As String
   ReserveReqName As String
   ReserveClose As String
   ReserveCloseName As String
   Contract As String
   ContractName As String
   CHECKED As String
   CheckedName As String
   DebitReq As String
   DebitReqName As String
   DebitClose As String
   DebitCloseName As String
End Type

Public Type vatType
   IncVat As String
   IncVatName As String
   IncVatShortName As String
   ExcVat As String
   ExcVatName As String
   ExcVatShortName As String
   NoVat As String
   NoVatName As String
   NoVatShortName As String
End Type

Public Type ExamineRes
   Head As String
   HeadName As String
   Committee As String
   CommitteeName As String
   Operater As String
   OperaterName As String
End Type

Public Type ProcureMethod
   Deal As String       ' ตกลงราคา (D)
   Quotation As String  ' สอบราคา (Q)
   Special As String    ' กรณีพิเศษ (S)
   Tender As String     ' ประกวดราคา (P)
   Emarket As String 'ประกาศเชิญชวนทั่วไป (ตลาดอิเล็กทรอนิกส์) (M)
   Ebidding As String   'ประกาศเชิญชวนทั่วไป (E-bidding) (B)
   AnnQuotation As String 'ประกาศเชิญชวนทั่วไป (สอบราคา) (N)
   Choose As String     ' วิธีคัดเลือก (C)
   Specify As String       'เฉพาะเจาะจง (F)
   
   DealName As String       ' ตกลงราคา
   QuotationName As String  ' สอบราคา
   SpecialName As String    ' กรณีพิเศษ
   TenderName As String 'ประกวดราคา
   EmarketName As String 'ประกาศเชิญชวนทั่วไป (ตลาดอิเล็กทรอนิกส์)
   EbiddingName As String 'ประกาศเชิญชวนทั่วไป (E-bidding)
   AnnQuotationName As String 'ประกาศเชิญชวนทั่วไป (สอบราคา)
   ChooseName As String     ' วิธีคัดเลือก
   SpecifyName As String 'วิธีเฉพาะเจาะจง
End Type

Public Type TenderRes
   Head As String
   HeadName As String
   Committee As String
   CommitteeName As String
   CommitteeOuter As String
   CommitteeOuterName As String
   CommitteeAndSecretary As String
   CommitteeAndSecretaryName As String
   Secretary As String
   SecretaryName As String
   SecretaryHelper As String
   SecretaryHelperName As String
End Type

Public Type F109_BailType
   Cash As String
   CashName As String
   Cheque As String
   ChequeName As String
   Book As String
   BookName As String
   Other As String
   OtherName As String
End Type

Public Type F109_PayType
   Full As String
   FullName As String
   Period As String
   PeriodName As String
End Type

Public Type F109_CashType
   Advance As String
   AdvanceName As String
   Transfer As String
   TransferName As String
   Other As String
   OtherName As String
End Type

Public Type E12_DOC_STATUS
   DOC_STS_ALL_CODE As String
   DOC_STS_ALL_NAME As String
   DOC_STS_OPEN_CODE As String
   DOC_STS_OPEN_NAME As String
   DOC_STS_APPROVE_CODE As String
   DOC_STS_APPROVE_NAME As String
   DOC_STS_PRESENT_CODE As String
   DOC_STS_PRESENT_NAME As String
   DOC_STS_CLOSE_CODE As String
   DOC_STS_CLOSE_NAME As String
End Type

'#####################################################

'#++++++++++++++++++ E13 ++++++++++++++++++
Public Enum CloneOptions
   OPT_ALL = 0
   OPT_NULL
   OPT_NOT_NULL
   OPT_EQUAL
   OPT_NOT_EQUAL
End Enum
'#-----------------------------------------

Public gE9DocStatus As E9_Doc_STS
Public gE12DocStatus As E12_DOC_STATUS
Public gE9ReqTypeCode As Req_Type_Code
Public gMajorStatus  As Major_Status
Public gCurrReq_Type As String
Public gBudgetEquipType As BudgetEquipType
Public gCurrBudgetEquipType As String
Public gCurrBudgetEquipDesc As String
Public gAppType As ApplicationType
Public gCurrAppType As String
Public gCurrAppDesc As String
Public gCurrAppPartType As String
Public gCurrBudgetType As String
Public gCurrBudgetDesc As String
Public gSelectBudget As String
Public gEqStatus As eqStatus
Public gEqind As Eqind
Public gTender As TenderRes
Public gF109Bail As F109_BailType
Public gF109Cash As F109_CashType
Public gF109Pay As F109_PayType
Public gReqPriority As ReqPriority
Public gWorkStatus As WorkStatus
Public gVatType As vatType
Public gExamine As ExamineRes
Public gOrgLevel As OrgLevel
Public gOrgIntType As OrgIntType
Public gOrgTask  As OrgTask
Public gExpectDate As expectDate
Public gOrgCenter As TypeOrgCenter
Public gOrgStatus As TypeStatus
Public gRegGroup As RegGroup
Public gAuditOpinion As AuditOpinion
Public gFlagForTrans As FlagForTrans
Public gFlagForRepair As FlagForRepair
Public gReqStatus As reqStatus
Public gReqStatusF101 As ReqStatus_F101
Public gProcureMethod As ProcureMethod
Public gProcureType As ProcureType
Public gPayType As PayType
Public gCommittee_res As Committee_res
Public gRentType As RentType
Public gRenterType As RenterType
Public gFlagForDelete As FlagForDel
Public gModulePrice As ModulePrice

Public gFlagForJob As String

Public gCurrPartType As String

Public Type Type_Permission
   ObjectId As String
   ObjectCode As String
   status As String
End Type

Public Enum Enum_ScrMode
   Initial = 1
   Add = 2
   edit = 3
   Ready = 4
   flag = 5
   accept = 6
   Except = 7
End Enum

Public Enum Enum_MsgType
   Invalid_UserOrPassWord = 1
   
   Missing_Data = 2
   Invalid_Data = 3
   Duplicate_Data = 4
   No_Data_Match = 5
   
   No_Data_Found = 6
   
   Add_Data_Confirm = 7
   Add_Data_Ready = 8
   Add_Data_Fail = 9
   
   Edit_Data_Confirm = 10
   Edit_Data_Ready = 11
   edit_Data_Fail = 12
   
   Delete_Data_Confirm = 13
   Delete_Data_Ready = 14
   Delete_Data_Fail = 15
   
   Run_Data_Confirm = 16
   Run_Data_Ready = 17
   Run_Data_Fail = 18
   
   Load_Data_Fail = 19
   
   Require_Condition = 20
   Reguire_OptionButton = 21
   Require_Data_InGrid = 22
   Require_Check_InGrid = 23
   
   Over_Limit_Data_Return = 24
   Calculate_Data_Fail = 25
   
   Require_Data_Combo = 26
   state_Data_Confirm = 27
   
   Require_Condition_Report = 28
   
   No_Permission = 29
   
   Invalid_OldPassWord = 30
   Invalid_Equal_PassWord = 31 'New password is equal to old password
   Invalid_Cal_Hour24 = 32 'ชั่วโมงทั้งหมดในการทำงานต่อวัน มากกว่า 24 ชั่วโมง
   Invalid_Cal_Hour7 = 33 'ชั่วโมงทั้งหมดในการทำงานน้อยกว่า 7 ชั่วโมง
   Information_Used_Next = 34 'Procure_Method & Doc_Status to Change
   No_Data_for_Rent = 35
   
   Confirmation = 36
   
   Confirm_approve = 37
   Confirm_Change_Password = 38
   Import_Complete = 39
   Export_Complete = 40
   COMPLETE = 41
   
   Invalid_Lenght = 42
   
   Invalid_Higher = 43
   Invalid_Lower = 44
   
   Save_Data_Fail = 45
   edit_cancel_app = 46
   
   Import_Data_Fail = 47
End Enum

Public Enum Enum_Comparison
   EQUAL = 0
   LESSER
   GREATER
   LESS_EQUAL
   GREAT_EQUAL
End Enum

Private mLock As clsLockUI

Private mHavePartialData As Boolean
Private mPartialHeader() As tPartialHeader
Private Type tPartialHeader
   fieldName As String
   maxIndex As Long
End Type

Public Function InitVariable() As Boolean
   On Error GoTo ErrHandle

   gBudgetType.Gov_Code = "B"
   gBudgetType.Gov_Desc = "เงินงบประมาณ"
   gBudgetType.NonGov_Code = "F"
   gBudgetType.NonGov_Desc = "เงินทุนหมุนเวียน"
   
   gBudgetEquipType.Gov_Code = "B"
   gBudgetEquipType.Gov_Desc = "นอกเงินทุนหมุนเวียน"
   gBudgetEquipType.Gov_DOH_NO_Lenght = 8
   gBudgetEquipType.NonGov_Code = "F"
   gBudgetEquipType.NonGov_Desc = "งานเงินทุนหมุนเวียน"
   gBudgetEquipType.NonGov_DOH_NO_Lenght = 9
   
   gAppType.App_E11_Code = "B"
   gAppType.App_E11_Desc = "ระบบจัดซื้อเครื่องจักรกล"
   gAppType.App_Part_Type_E = "E"
   gAppType.App_E12_Code = "C"
   gAppType.App_E12_Desc = "ระบบจัดซื้อครุภัณฑ์สำนักงาน"
   gAppType.App_Part_Type_P = "P"
   gAppType.App_E13_Code = "D"
   gAppType.App_E13_Desc = "ระบบจัดจ้าง"
   gAppType.App_Part_Type_S = "S"

   gEqStatus.Rent = "A"
   gEqStatus.Repair = "B"
   gEqStatus.Wait_Repair = "J"
   gEqStatus.Idle = "C"
   gEqStatus.Wait_Approve = "D"
   gEqStatus.Wait_Disposal = "E"
   gEqStatus.Lock = "F"
   gEqStatus.Lost = "G"
   gEqStatus.Transfer = "H"
   gEqStatus.Disposal = "I"
   
   gEqStatus.rentName = "อยู่ระหว่างเช่า"
   gEqStatus.RepairName = "อยู่ระหว่างซ่อม"
   gEqStatus.Wait_RepairName = "รอซ่อม"
   gEqStatus.IdleName = "ว่าง"
   gEqStatus.Wait_ApproveName = "เสนออนุมัติจำหน่าย"
   gEqStatus.Wait_DisposalName = "อนุมัติจำหน่ายแล้ว"
   gEqStatus.LockName = "Lock เครื่องจักรกล"
   gEqStatus.LostName = "สูญหาย"
   gEqStatus.TransferName = "โอนย้ายเข้างานเงินทุนฯ"
   gEqStatus.DisposalName = "จำหน่ายแล้ว"
   
   gWorkStatus.Used = "Y"
   gWorkStatus.UnUsed = "N"
   gWorkStatus.UsedName = "ดำเนินการแล้ว"
   gWorkStatus.UnUsedName = "ยังไม่ได้ดำเนินการ"
   
   gEqind.Notuse = "0"
   gEqind.VaryDecay = "1"
   gEqind.Decay = "2"
   gEqind.Enough = "3"
   gEqind.Good = "4"
   gEqind.VeryGood = "5"
   gEqind.Notuse_name = "ใช้งานไม่ได้"
   gEqind.VaryDecay_name = "ชำรุดมาก"
   gEqind.Decay_name = "ชำรุด"
   gEqind.Enough_name = "พอใช้"
   gEqind.Good_name = "ดี"
   gEqind.VeryGood_name = "ดีมาก"

   gReqPriority.PriorityAll = "0"
   gReqPriority.PriorityMaxinum = "1"
   gReqPriority.PriorityHigh = "2"
   gReqPriority.PriorityMedium = "3"
   gReqPriority.PriorityLow = "4"
   gReqPriority.PriorityMinimun = "5"
   gReqPriority.PriorityAllName = "ทั้งหมด"
   gReqPriority.PriorityMaxinumName = "มีความต้องการมากที่สุด"
   gReqPriority.PriorityHighName = "มีความต้องการมาก"
   gReqPriority.PriorityMediumName = "มีความต้องการ"
   gReqPriority.PriorityLowName = "มีความต้องการน้อย"
   gReqPriority.PriorityMinimunName = "มีความต้องการน้อยที่สุด"

   gOrgLevel.Department = "D"
   gOrgLevel.Region = "R"
   gOrgLevel.Province = "P"
   gOrgLevel.Amphur = "A"
   gOrgLevel.DepartmentName = "กรม"
   gOrgLevel.RegionName = "สำนัก/ศูนย์/กอง"
   gOrgLevel.ProvinceName = "แขวง/โครงการฯ/ส่วน"
   gOrgLevel.AmphurName = "หมวด"
   
   gOrgIntType.Internal = "I"
   gOrgIntType.External = "E"
   
   gOrgTask.Constract = "C"
   gOrgTask.Maintenance = "M"
   gOrgTask.Support = "S"
   gOrgTask.ConstractName = "งานก่อสร้าง"
   gOrgTask.MaintenanceName = "งานบำรุง"
   gOrgTask.SupportName = "งานสนับสนุน"
   
   gOrgCenter.Org_Center_Y_Code = "Y"
   gOrgCenter.Org_Center_Y_Name = "ส่วนกลาง"
   gOrgCenter.Org_Center_N_Code = "N"
   gOrgCenter.Org_Center_N_Name = "ภูมิภาค"
   
   gOrgStatus.Status_Y_Code = "Y"
   gOrgStatus.Status_Y_Name = "ใช้งาน"
   gOrgStatus.Status_N_Code = "N"
   gOrgStatus.Status_N_Name = "ยกเลิก"
   
   gExpectDate.NonWorking = "N"
   gExpectDate.NonWorkingName = "วัน"
   gExpectDate.Working = "W"
   gExpectDate.WorkingName = "วันทำการ"
   gExpectDate.Date = "D"
   gExpectDate.DateName = "วันที่"
   gExpectDate.month = "M"
   gExpectDate.monthName = "เดือน"
   
   gRegGroup.NO = "0"
   gRegGroup.Car = "1"
   gRegGroup.Transport = "2"
   
   gAuditOpinion.Keep = "1"
   gAuditOpinion.Disposal = "2"
   gAuditOpinion.Transfer = "3"

   gFlagForTrans.Trans = "T"
   gFlagForTrans.FromTrans = "Y"
   gFlagForTrans.Normal = "N"
   gFlagForTrans.TransName = "โอนออก"
   gFlagForTrans.FromTransName = "รับโอน"
   gFlagForTrans.NormalName = "-"
   
   gFlagForRepair.Repair = "R"
   gFlagForRepair.Stock = "S"
   gFlagForRepair.Private = "P"
   gFlagForRepair.RepairName = "ขอจัดซื้อเพื่อทำการซ่อมเอง"
   gFlagForRepair.StockName = "ขอจัดซื้อเพื่อเป็น Stock"
   gFlagForRepair.PrivateName = "ขอจัดจ้างซ่อมแบบเบ็ดเสร็จ"

   gReqStatus.Open = "O"
   gReqStatus.OverOrg = "V"
   gReqStatus.Request = "R"
   gReqStatus.Quotation = "Q"
   gReqStatus.Procument = "P"
   gReqStatus.Approve = "A"
   gReqStatus.Close = "C"
   gReqStatus.Cancel = "X"
   
   gProcureType.IntOrg = "Y"
   gProcureType.OverOrg = "N"
   gProcureType.Private = "P"
   
   gPayType.Stock = "S"
   gPayType.Procure = "P"
      
   '************* e6 หน้าจัดจ้าง ***************
   gFlagForDelete.Delete = "D"
   gFlagForDelete.Undelete = "U"
   gModulePrice.PRICE = "1"
   gModulePrice.PriceAndQuality = "2"
   gModulePrice.PriceName = "เกณฑ์ราคา"
   gModulePrice.PriceAndQualityName = "เกณฑ์ราคาประกอบเกณฑ์คุณภาพ"
      
   '###########  E5 ซ่อมใหญ่ ########################
   gMajorStatus.MAJOR_STATUS_WAIT_CODE = "W"
   gMajorStatus.MAJOR_STATUS_WAIT_NAME = "รออนุมัติ"
   gMajorStatus.MAJOR_STATUS_APP_CODE = "A"
   gMajorStatus.MAJOR_STATUS_APP_NAME = "อนุมัติ"
   gMajorStatus.MAJOR_STATUS_NO_APP_CODE = "D"
   gMajorStatus.MAJOR_STATUS_NO_APP_NAME = "ไม่อนุมัติ"
   gMajorStatus.MAJOR_STATUS_CANCEL_CODE = "X"
   gMajorStatus.MAJOR_STATUS_CANCEL_NAME = "ยกเลิก"
   
   gREQ_TYPE.Relation = "R"
   gREQ_TYPE.detail = "S"
   gREQ_TYPE.Detail_Service = "P"
   
   '###########  smartis ########################
   gAppPathSmtis = App.path & "\picture\"
   gAppPathReport = App.path & "\report\"
   
   '###########  notice ########################
   gNoticePath = App.path & "\notice\"
   gNoticeFileType = ".rtf"

   CALL_SERVICE_TIMEOUT = 60
   CALL_SERVICE_TIMEOUT_RPT = 60
   CALL_SERVICE_TIMEOUT_TRANSECTION = 60
   CALL_SERVICE_TIMEOUT_SPECIAL = 600

   '*********** E2 ************************
   gRentType.Annaul_Rate = "A"
   gRentType.Monthly_Rate = "M"
   gRentType.Daily_Rate = "D"
   gRentType.Hourly_Rate = "H"
   gRentType.Fund_Support_Vehicle = "F"
   gRentType.Annaul_Rate_name = "รายปี"
   gRentType.Monthly_Rate_name = "รายเดือน"
   gRentType.Daily_Rate_name = "รายวัน"
   gRentType.Hourly_Rate_name = "รายชั่วโมง"
   
   gRentType.Fund_Support_Vehicle_name = "ไม่ต้องเสียค่าเช่า"
   
   gRenterType.Doh_Renter = "A"
   gRenterType.Other_Gov_Renter = "B"
   gRenterType.Jur_Renter = "C"
   gRenterType.Per_Renter = "D"
   gRenterType.Doh_Renter_Name = "หน่วยงานกรมทางหลวง"
   gRenterType.Other_Gov_Renter_Name = "หน่วยงานราชการอื่น"
   gRenterType.Jur_Renter_Name = "เอกชนนิติบุคคล"
   gRenterType.Per_Renter_Name = "บุคคลธรรมดา"

   '################ E9 ####################
   gE9ReqTypeCode.REQ_TYPE_REPLACE_CODE = "R"
   gE9ReqTypeCode.REQ_TYPE_REPLACE_NAME = "ทดแทน"
   gE9ReqTypeCode.REQ_TYPE_ADD_CODE = "A"
   gE9ReqTypeCode.REQ_TYPE_ADD_NAME = "เพิ่มเติม"
   gE9ReqTypeCode.REQ_TYPE_SPECIAL_CODE = "S"
   gE9ReqTypeCode.REQ_TYPE_SPECIAL_NAME = "เพิ่มพิเศษ"
   
   gE9DocStatus.DOC_STS_OPEN_CODE = "O"
   gE9DocStatus.DOC_STS_OPEN_NAME = "อยู่ระหว่างการจัดทำแผน"
   gE9DocStatus.DOC_STS_WAIT_CODE = "W"
   gE9DocStatus.DOC_STS_WAIT_NAME = "เสนอ PS พิจารณา"
   gE9DocStatus.DOC_STS_CLOSE_CODE = "C"
   gE9DocStatus.DOC_STS_CLOSE_NAME = "เสนอส่วนกลางพิจารณา"
   
   '################ E11_E12 ####################
   
   gReqStatusF101.Open = "A"
   gReqStatusF101.OpenName = "รอดำเนินการ"
   gReqStatusF101.Quotation = "B"
   gReqStatusF101.QuotationName = "เปรียบเทียบราคา"
   gReqStatusF101.Tender = "C"
   gReqStatusF101.TenderName = "ประกวดราคา"
   gReqStatusF101.ReserveReq = "D"
   gReqStatusF101.ReserveReqName = "ขอกันงบประมาณ"
   gReqStatusF101.ReserveClose = "E"
   gReqStatusF101.ReserveCloseName = "กันงบประมาณแล้ว"
   gReqStatusF101.Contract = "F"
   gReqStatusF101.ContractName = "ทำสัญญาซื้อขายแล้ว"
   gReqStatusF101.CHECKED = "G"
   gReqStatusF101.CheckedName = "ตรวจรับแล้ว"
   gReqStatusF101.DebitReq = "H"
   gReqStatusF101.DebitReqName = "ขอหักงบประมาณ"
   gReqStatusF101.DebitClose = "I"
   gReqStatusF101.DebitCloseName = "หักงบประมาณแล้ว"
   
   gTender.Head = "A"
   gTender.HeadName = "ประธานกรรมการ"
   gTender.Committee = "B"
   gTender.CommitteeName = "กรรมการ"
   gTender.CommitteeOuter = "C"
   gTender.CommitteeOuterName = "กรรมการฯ ที่เป็นบุคคลภายนอก"
   gTender.CommitteeAndSecretary = "D"
   gTender.CommitteeAndSecretaryName = "กรรมการและเลขานุการ"
   gTender.Secretary = "E"
   gTender.SecretaryName = "เลขานุการ"
   gTender.SecretaryHelper = "F"
   gTender.SecretaryHelperName = "ผู้ช่วยเลขานุการ"
   
   gProcureMethod.Deal = "D":   gProcureMethod.DealName = "ตกลงราคา"
   gProcureMethod.Quotation = "Q":   gProcureMethod.QuotationName = "สอบราคา"
   gProcureMethod.Special = "S":   gProcureMethod.SpecialName = "กรณีพิเศษ"
   gProcureMethod.Tender = "P":   gProcureMethod.TenderName = "ประกวดราคาด้วยวิธีการทางอิเล็กทรอนิกส์"
   gProcureMethod.Emarket = "M": gProcureMethod.EmarketName = "ประกาศเชิญชวนทั่วไป (E-market)"
   gProcureMethod.Ebidding = "B": gProcureMethod.EbiddingName = "ประกาศเชิญชวนทั่วไป (E-bidding)"
   gProcureMethod.AnnQuotation = "N": gProcureMethod.AnnQuotationName = "ประกาศเชิญชวนทั่วไป (สอบราคา)"
   gProcureMethod.Choose = "C":   gProcureMethod.ChooseName = "คัดเลือก"
   gProcureMethod.Specify = "F":    gProcureMethod.SpecifyName = "เฉพาะเจาะจง"

   
   gCommittee_res.Chairman = "A"
   gCommittee_res.Committee = "B"
   gCommittee_res.Operate = "C"
   gCommittee_res.Chairman_Name = "ประธานกรรมการตรวจรับ"
   gCommittee_res.Committee_Name = "กรรมการตรวจรับ"
   gCommittee_res.OPERATE_NAME = "เจ้าหน้าที่ตรวจรับพัสดุ"
   
   gVatType.IncVat = "Y"
   gVatType.IncVatName = "อยู่ในระบบ VAT ราคารวม VAT"
   gVatType.IncVatShortName = "ราคารวม VAT"
   gVatType.ExcVat = "E"
   gVatType.ExcVatName = "อยู่ในระบบ VAT ราคาไม่รวม VAT"
   gVatType.ExcVatShortName = "ราคาไม่รวม VAT"
   gVatType.NoVat = "N"
   gVatType.NoVatName = "ไม่อยู่ในระบบ VAT"
   gVatType.NoVatShortName = "ไม่อยู่ในระบบ VAT"
   
   gExamine.Head = "A"
   gExamine.HeadName = "ประธานกรรมการตรวจรับ"
   gExamine.Committee = "B"
   gExamine.CommitteeName = "กรรมการตรวจรับ"
   gExamine.Operater = "C"
   gExamine.OperaterName = "เจ้าหน้าที่รับพัสดุ"
   
   gF109Bail.Cash = "C"
   gF109Bail.CashName = "เงินสด"
   gF109Bail.Cheque = "T"
   gF109Bail.ChequeName = "เช็คธนาคาร"
   gF109Bail.Book = "B"
   gF109Bail.BookName = "หนังสือค้ำประกัน"
   gF109Bail.Other = "O"
   gF109Bail.OtherName = "อื่นๆ"
   
   gF109Cash.Advance = "A"
   gF109Cash.AdvanceName = "เงินล่วงหน้า"
   gF109Cash.Transfer = "T"
   gF109Cash.TransferName = "โอนเข้าบัญชีผู้ขาย"
   gF109Cash.Other = "O"
   gF109Cash.OtherName = "อื่น ๆ"
   
   gF109Pay.Full = "1"
   gF109Pay.FullName = "จ่ายครั้งเดียวเต็มจำนวน"
   gF109Pay.Period = "2"
   gF109Pay.PeriodName = "แบ่งชำระเป็นงวด"
   
   gE12DocStatus.DOC_STS_ALL_CODE = ""
   gE12DocStatus.DOC_STS_ALL_NAME = "ทั้งหมด"
   gE12DocStatus.DOC_STS_OPEN_CODE = "O"
   gE12DocStatus.DOC_STS_OPEN_NAME = "สร้างเอกสาร"
   gE12DocStatus.DOC_STS_APPROVE_CODE = "A"
   gE12DocStatus.DOC_STS_APPROVE_NAME = "อนุมัติ"
   gE12DocStatus.DOC_STS_PRESENT_CODE = "P"
   gE12DocStatus.DOC_STS_PRESENT_NAME = "อยู่ระหว่างการจัดจ้าง"
   gE12DocStatus.DOC_STS_CLOSE_CODE = "C"
   gE12DocStatus.DOC_STS_CLOSE_NAME = "ปิดงาน"
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitVariable")
   Err.Raise gErrhandler.LastErrNo, "InitVariable", gErrhandler.LastErrMsg
End Function

Public Sub SetReplaceFormatNumberTextBox(txt As SmartTextBox, Optional ByVal digit As Integer = 2, Optional ByVal isRequireComma As Boolean = True)
   On Error GoTo ErrHandle

   If Not txt.Locked And txt.enabled Then
      txt.Text = Format_Number(txt.Text, digit, isRequireComma)
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetHighLightText")
   Err.Raise gErrhandler.LastErrNo, "SetHighLightText", gErrhandler.LastErrMsg
End Sub

Public Sub SetHighLightTextBox(txt As SmartTextBox)
   On Error GoTo ErrHandle

   txt.SelStart = 0
   txt.SelLenth = Len(txt.Text)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetHighLightText")
   Err.Raise gErrhandler.LastErrNo, "SetHighLightText", gErrhandler.LastErrMsg
End Sub

Public Sub SetHighLightMaskEdBox(MskEd As MaskEdBox)
   On Error GoTo ErrHandle

   MskEd.SelStart = 0
   MskEd.SelLength = Len(MskEd.Text)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetHighLightText")
   Err.Raise gErrhandler.LastErrNo, "SetHighLightText", gErrhandler.LastErrMsg
End Sub

Public Function Openform_Child(sForm As Form, Optional shWndFormParent As Long = 0, Optional sModel As Boolean = False) As Long
   On Error GoTo ErrHandle
   
   If shWndFormParent = 0 Then
      shWndFormParent = hwnd_frmMainmenu
   End If

   sForm.Width = Def_Form_Width
   sForm.Height = Def_Form_Height
   sForm.left = Def_X
   sForm.Top = Def_Y
   SetParent sForm.hWnd, shWndFormParent
   'SetWindowLong sform.hWnd,GWL_STYLE,
   sForm.Show

   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Openform_Child")
   Err.Raise gErrhandler.LastErrNo, "Openform_Child", gErrhandler.LastErrMsg
End Function

'================================================================
'FOR CONCATE DATA VB >> C
'================================================================
Function AddParam(m As String, F As String) As String
   On Error GoTo ErrHandle

   Dim FF As String
   FF = Replace$(F, "\", "\2")
   m = m & Replace$(FF, "|", "\1") & "|"
   AddParam = m

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddParam")
   Err.Raise gErrhandler.LastErrNo, "AddParam", gErrhandler.LastErrMsg
End Function

'================================================================
'FOR SPLIT DATA C >> VB
'================================================================
Function GetParam(m As String, ByRef start As Long, ByRef EOF As Boolean) As String
   On Error GoTo ErrHandle

   Dim i As Long
   Dim F As String
   i = InStr(start, m, "|")
   If i <= 0 Then
      EOF = True
      GetParam = ""
      Exit Function
   End If
   F = Mid$(m, start, i - start)
   start = i + 1
   F = Replace$(F, "\1", "|")
   F = Replace$(F, "\2", "\")
   EOF = False
   GetParam = F

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetParam")
   Err.Raise gErrhandler.LastErrNo, "GetParam", gErrhandler.LastErrMsg
End Function

Public Sub CenterForm(frm As Form)
   On Error GoTo ErrHandle

   frm.Move (Screen.Width - frm.Width) \ 2, (Screen.Height - frm.Height) \ 2

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CenterForm")
   Err.Raise gErrhandler.LastErrNo, "CenterForm", gErrhandler.LastErrMsg
End Sub

Public Sub InitForm_Style(frm As Form, Optional ByVal blnSetGrid As Boolean = False, Optional ByVal blnSetCommand As Boolean = False _
                                                   , Optional ByVal blnSetOptionButton As Boolean = False, Optional ByVal frmSearch As Boolean = True)
   On Error GoTo ErrHandle

   Dim color As Variant
   Dim color1 As Variant
   Dim color2 As Variant
   Dim color3 As Variant
   Dim blnGetPMErr As Boolean 'Get Permission

   Dim ctrl As control
   
   color = &HE0FCF7
   color1 = &H903030
   color2 = &H43BF2B
   color3 = &H43BF2B
   
   If frmSearch Then
      'Frm.Icon = LoadResPicture("SEARCH", vbResIcon)
      frm.Icon = LoadResPicture(103, vbResIcon)
   End If
      
   '------------- Permission -------------------------------------
   If CHECK_PERMISSION Then
      If Not gSaSc Is Nothing Then
         If gSaSc.State = STATE_READY And (frm.name <> "frmMsgBox" And frm.name <> "frmMain") Then
            If Not SetTagPermission(frm, , False) Then
               blnGetPMErr = True
            End If
         End If
      End If
   End If
   '--------------------------------------------------------------
   
   For Each ctrl In frm.Controls
      If TypeOf ctrl Is OptionButton Then
      
         If blnSetOptionButton Then
            ctrl.BackColor = COLOR_TAB_PANEL
         End If
        
      ElseIf TypeOf ctrl Is GridEx Then
      
         If blnSetGrid Then
            ctrl.BackColorHeader = COLOR_HEAD_GRID
            ctrl.ForeColorHeader = COLOR_FORE_HEAD_GRID
         End If
      ElseIf TypeOf ctrl Is Label Then
         ctrl.BackStyle = vbTransparent
      ElseIf TypeOf ctrl Is CommandButton Then

         ' If Trim$(ctrl.Caption) = "" Then
         '    ctrl.Caption = "..."
         '    ctrl.ButtonStyle = 0
         'Else
         '   ctrl.BackColor = &H8000000F
         '   ctrl.ButtonStyle = 0
         ' End If
            
         ' ctrl.BackColor = color3
         'ctrl.ForeColor = color1
         ctrl.MousePointer = 99
         'ctrl.MouseIcon = LoadResPicture("HAND", vbResIcon)
         ctrl.MouseIcon = LoadResPicture(102, vbResIcon)
             
         '------------- Permission -------------------------------------
         If CHECK_PERMISSION Then
         
            If Not blnGetPMErr Then
               If ctrl.tag = "0" Or ctrl.tag = "1" Then
                  ctrl.tag = ctrl.tag
               End If
               ctrl.enabled = cBoolTag(ctrl.tag)
            End If
         End If
         '--------------------------------------------------------------
             
      End If
   Next ctrl
   
   Exit Sub

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitForm_Style")
   Err.Raise gErrhandler.LastErrNo, "InitForm_Style", gErrhandler.LastErrMsg
End Sub

Private Function CheckHaveHwnd(pHwnd As Long) As Boolean
   Dim i As Long
   Dim j As Long
   Dim tmpColl As Collection
   CheckHaveHwnd = False
   For i = 1 To gConHwnd.count
      Set tmpColl = gConHwnd.Item(i)
      For j = 1 To tmpColl.count
         If tmpColl.Item(j) = pHwnd Then
            CheckHaveHwnd = True
            Exit Function
         End If
      Next j
      Set tmpColl = Nothing
   Next i
End Function

Public Sub Refresh_Tab_Control(frm As Form)
   On Error GoTo ErrHandle

   '=======================INCREMENT FOR TAB
   Dim pcon As Collection
   Dim pHwnd As Collection
   Dim ctl As control
   Dim i As Long
   
   If Not gConColl Is Nothing And Not gConHwnd Is Nothing Then
   
      Set pcon = New Collection
      Set pHwnd = New Collection
      'TabCtrl.DrawImage
      'Call ReCreateCollection(gConColl)
      'Call ReCreateCollection(gConHwnd)
      For Each ctl In frm.Controls
         If (TypeOf ctl Is SmartTab) Then
            ctl.DrawImage
            For i = 1 To ctl.MenuCount
               If Not CheckHaveHwnd(ctl.hWnd(i - 1)) Then
                  Call pcon.Add(ctl)
                  Call pHwnd.Add(ctl.hWnd(i - 1))
               End If
            Next
            Call gConColl.Add(pcon)
            Call gConHwnd.Add(pHwnd)
         End If
      Next ctl
      '==========================================
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Refresh_Tab_Control")
   Err.Raise gErrhandler.LastErrNo, "Refresh_Tab_Control", gErrhandler.LastErrMsg
End Sub

Public Sub Grid_Init_Default(grd As GridEx, Optional ByVal ColAutoResize As Boolean = False, Optional ByVal RowHeader As Boolean = False, Optional ByVal tabColumnNavigation As Boolean = False)
   On Error GoTo ErrHandle

   grd.BorderStyle = jgexFlat
   grd.HeaderStyle = jgexHSDouble3D
   grd.GridLinesColor = RGB(200, 200, 200)
   grd.BackColorHeader = COLOR_HEAD_GRID
   grd.ForeColorHeader = COLOR_FORE_HEAD_GRID
   grd.AllowColumnDrag = False
   grd.EmptyRows = True
   grd.SelectionStyle = jgexEntireRow
   grd.HideSelection = jgexHighLightInactive
   grd.ColumnAutoResize = ColAutoResize
   grd.RowHeaders = RowHeader
   grd.ContinuousScroll = True
   grd.NewRowPos = jgexBottom
   If RowHeader Or tabColumnNavigation Then
      grd.TabKeyBehavior = jgexControlNavigation
      grd.MultiSelect = False
      grd.NewRowPos = jgexBottom
   Else
      grd.TabKeyBehavior = jgexControlNavigation
   End If
   
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Grid_Init_Default")
   Err.Raise gErrhandler.LastErrNo, "Grid_Init_Default", gErrhandler.LastErrMsg
End Sub

Public Sub AddGridColumn(ByRef m_GXColumns() As GXColumn, ByRef m_ColCount As Long, ByVal pColType As jgexColumnTypeConstants, ByVal pColEditType As jgexEditTypeConstants, ByVal pName As String, ByVal pWidth As Long, ByVal ColtxtAlignment As jgexAlignmentConstants, Optional ByVal pColButtonStyle As jgexButtonStyleConstants = jgexNoButton, Optional ByVal pMaxLength As Long = 0, Optional ByVal pColVisible As Boolean = True)
   On Error GoTo ErrHandle

   m_ColCount = m_ColCount + 1
   ReDim Preserve m_GXColumns(m_ColCount)
   m_GXColumns(m_ColCount).Col_Type = pColType
   m_GXColumns(m_ColCount).Col_Edit = pColEditType
   m_GXColumns(m_ColCount).Col_Name = pName
   m_GXColumns(m_ColCount).Col_Width = pWidth
   m_GXColumns(m_ColCount).Col_TxtAlign = ColtxtAlignment
   m_GXColumns(m_ColCount).Col_ButtonStyle = pColButtonStyle
   m_GXColumns(m_ColCount).Col_MaxLength = pMaxLength
   m_GXColumns(m_ColCount).Col_Visible = pColVisible
    
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddGridColumn")
   Err.Raise gErrhandler.LastErrNo, "AddGridColumn", gErrhandler.LastErrMsg
End Sub

Public Sub CrateGrid(GrdEX As GridEx, ByRef m_GXColumns() As GXColumn, ByVal m_TotalWidth As Long, Optional ByVal m_Width_De As Long = 75)
   On Error GoTo ErrHandle

   Dim i As Long
   Dim WD As Long
   Dim s As Long
   WD = GrdEX.Width - m_Width_De
   GrdEX.Columns.Clear
   For i = 1 To GrdEX.Columns.count
      Call GrdEX.Columns.Remove(1)
   Next

   For i = 1 To UBound(m_GXColumns)

      GrdEX.Columns.Add m_GXColumns(i).Col_Name, m_GXColumns(i).Col_Type, m_GXColumns(i).Col_Edit
      GrdEX.Columns(i).Width = WD * m_GXColumns(i).Col_Width / m_TotalWidth
      GrdEX.Columns(i).HeaderAlignment = jgexAlignCenter
      GrdEX.Columns(i).TextAlignment = m_GXColumns(i).Col_TxtAlign
      GrdEX.Columns(i).ButtonStyle = m_GXColumns(i).Col_ButtonStyle
      GrdEX.Columns(i).Visible = m_GXColumns(i).Col_Visible
      If m_GXColumns(i).Col_Type = jgexText Then
         GrdEX.Columns(i).MaxLength = m_GXColumns(i).Col_MaxLength
      End If
      
   Next
         
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetGrid")
   Err.Raise gErrhandler.LastErrNo, "SetGrid", gErrhandler.LastErrMsg
End Sub

Public Sub SetMode(pForm As Form, pMode As Enum_ScrMode)
   On Error GoTo ErrHandle
   
   Dim ctl As control
   Dim strName As String
   Dim blnPermission As Boolean
   
   For Each ctl In pForm
      With ctl
         strName = .name
         
         If TypeOf ctl Is CommandButton Then
         
            'If Left$(.Tag, 1) = gPERMISSION_DISABLED Then
            '   blnPermission = False
            'Else
            '   blnPermission = True
            'End If
            blnPermission = cBoolTag(.tag)
         
            If pMode = Initial Then ' ถ้ามีการแก้ไขรบกวนแจ้งให้ทราบโดยทั่วกัน  NO CHANGE
               Select Case strName
                  Case "cmdAdd"
                     .Visible = True
                     .enabled = True And blnPermission
                  Case "cmdEdit"
                     .Visible = False
                     .enabled = False
                  Case "cmdDelete"
                     .Visible = False
                     .enabled = False
                  Case "cmdSearch"
                     .Visible = True
                     .enabled = True And blnPermission
                  Case "cmdPrint"
                     .Visible = False
                     .enabled = False
                  Case "cmdPrint1"
                     .Visible = True
                     .enabled = True And blnPermission
                  Case "cmdPrint2"
                     .Visible = False
                     .enabled = False
                  Case "cmdRunResalt"
                     .Visible = False
                     .enabled = False
                  Case "cmdSave"
                     .Visible = False
                     .enabled = False
                  Case "cmdCancel"
                     .Visible = False
                     .enabled = False
                  Case "cmdExit"
                     .Visible = True
                     .enabled = True
               End Select

            ElseIf pMode = Add Then ' ถ้ามีการแก้ไขรบกวนแจ้งให้ทราบโดยทั่วกัน  NO CHANGE
               Select Case strName
                  Case "cmdAdd"
                     .Visible = True
                     .enabled = False
                  Case "cmdEdit"
                     .Visible = False
                     .enabled = False
                  Case "cmdDelete"
                     .Visible = False
                     .enabled = False
                  Case "cmdSearch"
                     .Visible = False
                     .enabled = False
                  Case "cmdPrint"
                     .Visible = False
                     .enabled = False
                  Case "cmdPrint1"
                     .Visible = False
                     .enabled = False
                  Case "cmdPrint2"
                     .Visible = False
                     .enabled = False
                  Case "cmdRunResalt"
                     .Visible = False
                     .enabled = False
                  Case "cmdSave"
                     .Visible = True
                     .enabled = True
                  Case "cmdCancel"
                     .Visible = True
                     .enabled = True
                  Case "cmdExit"
                     .Visible = False
                     .enabled = False
               End Select

            ElseIf pMode = edit Then ' ถ้ามีการแก้ไขรบกวนแจ้งให้ทราบโดยทั่วกัน  NO CHANGE
               Select Case strName
                  Case "cmdAdd"
                     .Visible = False
                     .enabled = False
                  Case "cmdEdit"
                     .Visible = True
                     .enabled = False
                  Case "cmdDelete"
                     .Visible = False
                     .enabled = False
                  Case "cmdSearch"
                     .Visible = False
                     .enabled = False
                  Case "cmdPrint"
                     .Visible = False
                     .enabled = False
                  Case "cmdPrint1"
                     .Visible = False
                     .enabled = False
                  Case "cmdPrint2"
                     .Visible = False
                     .enabled = False
                  Case "cmdRunResalt"
                     .Visible = False
                     .enabled = False
                  Case "cmdSave"
                     .Visible = True
                     .enabled = True
                  Case "cmdCancel"
                     .Visible = True
                     .enabled = True
                  Case "cmdExit"
                     .Visible = False
                     .enabled = False
               End Select 'Select Case strName

            ElseIf pMode = Ready Then ' ถ้ามีการแก้ไขรบกวนแจ้งให้ทราบโดยทั่วกัน  NO CHANGE
               Select Case strName
                  Case "cmdAdd"
                     .Visible = True
                     .enabled = True And blnPermission
                  Case "cmdEdit"
                     .Visible = True
                     .enabled = True And blnPermission
                  Case "cmdDelete"
                     .Visible = True
                     .enabled = True And blnPermission
                  Case "cmdSearch"
                     .Visible = True
                     .enabled = True And blnPermission
                  Case "cmdPrint"
                     .Visible = True
                     .enabled = True And blnPermission
                  Case "cmdPrint1"
                     .Visible = True
                     .enabled = True And blnPermission
                  Case "cmdPrint2"
                     .Visible = True
                     .enabled = True And blnPermission
                  Case "cmdRunResalt"
                     .Visible = True
                     .enabled = True And blnPermission
                  Case "cmdSave"
                     .Visible = False
                     .enabled = False
                  Case "cmdCancel"
                     .Visible = False
                     .enabled = False
                  Case "cmdExit"
                     .Visible = True
                     .enabled = True
               End Select 'Select Case strName

            End If 'If pMode = modeView Then
            
         ElseIf TypeOf ctl Is GridEx Then 'If TypeOf ctl Is CommandButton Then
            If left$(strName, 7) = "grdData" Then ' ถ้ามีการแก้ไขรบกวนแจ้งให้ทราบโดยทั่วกัน  NO CHANGE
               If pMode = Add Then
                  .enabled = False
               ElseIf pMode = edit Then
                  .enabled = False
               ElseIf pMode = Initial Then
                  .enabled = True
               ElseIf pMode = Ready Then
                  .enabled = True
               End If 'If pMode = Add Then
            End If 'If Left$(strName) = "grdData" Then
         End If 'If TypeOf ctl Is CommandButton Then
      End With 'With ctl
   Next ctl
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "setMode")
   Err.Raise gErrhandler.LastErrNo, "setMode", gErrhandler.LastErrMsg
End Sub

Public Function GetMsg(pMsgType As Enum_MsgType, Optional ByVal pData1 As String, Optional ByVal pData2 As String = "", Optional pData3 As String = "") As String
   On Error GoTo ErrHandle

   Dim strReturn As String

   GetMsg = ""
   
   Select Case pMsgType
   
      Case Add_Data_Confirm
         strReturn = "ต้องการเพิ่มข้อมูล" & pData1 & "หรือไม่"
      Case Add_Data_Fail
         strReturn = "ไม่สามารถเพิ่มข้อมูลได้"
         If Len(pData1) > 0 Then
            strReturn = strReturn & " เนื่องจาก" & pData1
         End If
      Case Add_Data_Ready
         strReturn = "เพิ่มข้อมูลเรียบร้อยแล้ว"
         
      Case Delete_Data_Confirm
         strReturn = "ต้องการลบข้อมูล" & pData1 & "หรือไม่"
         
      Case Delete_Data_Fail
         strReturn = "ไม่สามารถลบข้อมูลได้"
         If Len(pData1) > 0 Then
            strReturn = strReturn & " เนื่องจาก" & pData1
         End If
      Case Delete_Data_Ready
         strReturn = "ลบข้อมูลเรียบร้อยแล้ว"
         
      Case Duplicate_Data
         strReturn = "ข้อมูล" & pData1 & "ซ้ำ"
         
      Case Edit_Data_Confirm
         strReturn = "ต้องการแก้ไขข้อมูล" & pData1 & "หรือไม่"
      Case edit_Data_Fail
         strReturn = "ไม่สามารถแก้ไขข้อมูลได้" & ""
         If Len(pData1) > 0 Then
            strReturn = strReturn & " เนื่องจาก" & pData1
         End If
      Case Edit_Data_Ready
         strReturn = "แก้ไขข้อมูลเรียบร้อยแล้ว"
         
      Case Save_Data_Fail
         strReturn = "ไม่สามารถบันทึกข้อมูลได้" & ""
         If Len(pData1) > 0 Then
            strReturn = strReturn & " เนื่องจาก" & pData1
         End If
         
      Case Invalid_Data
      
         If InStr(Trim$(pData2), "โปรดระบุใหม่") = 0 Then pData2 = pData2 & " โปรดระบุใหม่"
         strReturn = "ข้อมูล" & pData1 & "ไม่ถูกต้อง" & pData2
         
      Case Invalid_UserOrPassWord
         strReturn = "ชื่อผู้ใช้/รหัสผ่านไม่ถูกต้อง"
      Case Invalid_OldPassWord
         strReturn = "รหัสผ่านเดิมไม่ถูกต้อง"
      Case Invalid_Equal_PassWord
         strReturn = "รหัสผ่านใหม่เหมือนรหัสผ่านเดิม"
         
      Case Missing_Data
         strReturn = "กรุณากรอกข้อมูล" & pData1
         
      Case No_Data_Found
         strReturn = "ไม่พบข้อมูล" & pData1
         
      Case No_Data_Match
         strReturn = "ข้อมูล" & pData1 & "ไม่ถูกต้อง"
         If Len(pData2) > 0 Then
            strReturn = strReturn & " เนื่องจาก" & pData2 & " โปรดระบุใหม่"
         End If
         
      Case Run_Data_Confirm
         strReturn = "ต้องการประมวลผลข้อมูล" & pData1 & "หรือไม่"
      Case Run_Data_Fail
         strReturn = "พบข้อผิดพลาดในการ" & pData1
      Case Run_Data_Ready
         strReturn = "การ" & pData1 & "เสร็จสมบูรณ์"
         
      Case Load_Data_Fail
         strReturn = "ไม่สามารถแสดงข้อมูลได้"
         If Len(pData1) > 0 Then
            strReturn = strReturn & " เนื่องจาก" & pData1
         End If
         
      Case Require_Condition
         strReturn = "กรุณาระบุข้อมูลสำหรับค้นหา"
         
      Case Reguire_OptionButton
         strReturn = "กรุณาเลือกข้อมูล" & pData1
         
      Case Require_Data_InGrid
         strReturn = "กรุณาระบุข้อมูล" & pData1 & "อย่างน้อย 1 รายการ"
         
      Case Require_Check_InGrid
         strReturn = "กรุณาเลือกข้อมูล" & pData1 & "อย่างน้อย 1 รายการ"
         
      Case Require_Data_Combo
         strReturn = "กรุณาระบุข้อมูล" & pData1
         
      Case Require_Condition_Report
         strReturn = "กรุณาระบุเงื่อนไขสำหรับออกรายงาน " & pData1
         
      Case Over_Limit_Data_Return
         strReturn = "พบข้อมูลมากกว่าที่จำกัดไว้ " & pData1 & " กรุณาระบุเงื่อนไขมากขึ้น"
         
      Case Calculate_Data_Fail
         strReturn = "ไม่สามารถคำนวณ" & pData1 & "ได้"
         If Len(pData2) > 0 Then
            strReturn = strReturn & " เนื่องจาก" & pData2
         End If
         
      Case state_Data_Confirm
         strReturn = "ต้องการ" & pData1 & "ข้อมูล" & pData2 & "หรือไม่"
         
      Case No_Permission
         If Len(pData1) = 0 Then
            pData1 = "ใช้งาน"
         End If
         strReturn = "ไม่สามารถ" & pData1 & "ข้อมูลได้ " & "เนื่องจากไม่มีสิทธิ์"
      Case Invalid_Cal_Hour24
         strReturn = "บันทึกการทำงาน" & pData1 & "ต่อวันมากกว่า 24 ชั่วโมงไม่ได้"
      Case Invalid_Cal_Hour7
         strReturn = "บันทึกการทำงาน" & pData1 & "ไม่ครบ 7 ชั่วโมง"
      Case Information_Used_Next
         strReturn = "เอกสารใบเบิกเลขที่" & pData1 & " ได้ถูกดำเนินการในขั้นตอนต่อไปแล้ว ไม่สารมารถแก้ไขวิธีได้ "
      Case No_Data_for_Rent
         strReturn = "ข้อมูลไม่อยู่ในช่วงการเช่า กรุณาจัดทำสัญญาเช่าเพิ่ม"
      Case Confirmation
         strReturn = "ต้องการ" & pData1 & "หรือไม่"
      Case Confirm_approve
         strReturn = "กรุณายืนยันการ" & pData1
      Case Confirm_Change_Password
         strReturn = pData1 & " ต้องการเปลี่ยนข้อมูลรหัสผ่านหรือไม่ ?"
      Case Import_Complete
         strReturn = "นำเข้าไฟล์เรียบร้อยแล้ว"
      Case Export_Complete
         strReturn = "นำลงไฟล์เรียบร้อยแล้ว"
      Case COMPLETE
         strReturn = pData1 & "เรียบร้อยแล้ว"
      
      Case Invalid_Lenght
         strReturn = "ข้อมูล " & pData1 & " ต้องมีจำนวนตัวอักษรอย่างน้อย " & pData2 & " ตัวอักษร"
      
      Case Invalid_Higher
         strReturn = "ข้อมูล " & pData1 & " ต้องมีค่าน้อยกว่า " & pData2
         
      Case Invalid_Lower
         strReturn = "ข้อมูล " & pData1 & " ต้องมีค่ามากกว่า " & pData2
      Case edit_cancel_app
         strReturn = "ไม่สามารถยกเลิกยืนยันข้อมูลได้" & ""
         If Len(pData1) > 0 Then
            strReturn = strReturn & " เนื่องจาก" & pData1
         End If
               
      Case Import_Data_Fail
         strReturn = "ไม่สามารถนำเข้าข้อมูลได้"
         If Len(pData1) > 0 Then
            strReturn = strReturn & " เนื่องจาก" & pData1
         End If
         
   End Select

   GetMsg = strReturn
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetMsg")
   Err.Raise gErrhandler.LastErrNo, "GetMsg", gErrhandler.LastErrMsg
End Function

Public Function GetResMsg(ByRef errcode As Long, Optional pMsgHeader As String = "", Optional pMsgDetail As String = "", Optional Buttons As VbMsgBoxStyle = vbInformation, Optional pTitle As String = "ข้อมูลแจ้งให้ทราบ", Optional haveNewLine As Boolean = True, Optional Parent As Form = Null)
   On Error GoTo ErrHandle

   Dim sHeaderMsg As String
   Dim sDetailMsg As String

   If errcode < 0 Or errcode > 65535 Then ' resorce editor id must between 1 to 65535
      Exit Function
   End If
   
   If errcode <> 0 Then  ' ไม่ต้อง  Get Resstring
      sHeaderMsg = LoadResString(errcode)
   End If
   
   If Len(Trim$(pMsgHeader)) > 0 Then sHeaderMsg = sHeaderMsg & pMsgHeader
   If Len(Trim$(pMsgDetail)) > 0 Then gDetail = pMsgDetail
   
   Call MsgBox(sHeaderMsg, Buttons, pTitle, , , haveNewLine, Parent)
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ErrMsg")
   Err.Raise gErrhandler.LastErrNo, "ErrMsg", gErrhandler.LastErrMsg
End Function

Public Function SASDClear(ByRef mSaSc As SASc5CLI.SASc_5, ByVal pSASD As Long) As Boolean
   On Error GoTo ErrHandle

   SASDClear = False
   If Not mSaSc.SASDClear(pSASD) Then
      Call GetResMsg(ERR_CODE_SAS_CLEAR_FAIL, , , vbCritical, MSG_TITLE_CRITICAL)
      gWaitCallService = False
      GoTo BEFORE_EXIT
   End If
   gWaitCallService = True
   SASDClear = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SASDClear")
   Err.Raise gErrhandler.LastErrNo, "SASDClear", gErrhandler.LastErrMsg
End Function

Public Function SASDFree(ByRef mSaSc As SASc5CLI.SASc_5, ByVal pSASD As Long) As Boolean
   On Error GoTo ErrHandle

   SASDFree = False
   gWaitCallService = False
   If Not mSaSc.SASDFree(pSASD) Then
      Call GetResMsg(ERR_CODE_SAS_FREE_FAIL, , , vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If
   SASDFree = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SASDFree")
   Err.Raise gErrhandler.LastErrNo, "SASDFree", gErrhandler.LastErrMsg
End Function

Public Function ConvertGrdArrayToColumnPipe(ByVal inGrdArr As CgrdArray, ByVal ColIndex As Long) As String
   On Error GoTo ErrHandle

   ConvertGrdArrayToColumnPipe = Join$(inGrdArr.ColumnData(ColIndex), "|")

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ConvertGrdArrayToColumnPipe")
   Err.Raise gErrhandler.LastErrNo, "ConvertGrdArrayToColumnPipe", gErrhandler.LastErrMsg
End Function

Public Function SASDAddVarPipe(ByRef mSaSc As SASc5CLI.SASc_5, ByVal pSASD As Long, ByVal pName As String, ByVal vArray As CgrdArray, ByVal ColIndex As Long) As Boolean
   On Error GoTo ErrHandle

   Dim pipe As String
   SASDAddVarPipe = False

   If Not TypeOf vArray Is CgrdArray Then
      Call MsgBox("Data type of vArray is invalid Only CgrdArray Accepted", vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If
   
   pipe = Join$(vArray.ColumnData(ColIndex), "|")
   If Not SASDAddVar(gSaSc, pSASD, pName, pipe) Then GoTo BEFORE_EXIT
   
   SASDAddVarPipe = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SASDAddVarPipe")
   Err.Raise gErrhandler.LastErrNo, "SASDAddVarPipe", gErrhandler.LastErrMsg
End Function

Public Function SASDAddVar(ByRef mSaSc As SASc5CLI.SASc_5, ByVal pSASD As Long, ByVal pName As String, ByVal pValue As String) As Boolean
   On Error GoTo ErrHandle

   SASDAddVar = False
   If Not mSaSc.SASDAddVar(pSASD, pName, pValue) Then
      Call GetResMsg(ERR_CODE_SAS_ADDVAR_FAIL, , Trim$(pName), vbCritical, MSG_TITLE_CRITICAL)
      gWaitCallService = False
      GoTo BEFORE_EXIT
   End If
   SASDAddVar = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SASDAddVar")
   Err.Raise gErrhandler.LastErrNo, "SASDAddVar", gErrhandler.LastErrMsg
End Function

Public Function Get_Mod_Name(ByVal pName As String, ByVal pValue As String) As String
   On Error GoTo ErrHandle

   Dim sValue As String

   '   If Trim$(pValue) = "" Then
   '      Get_Mod_Name = ""
   '      GoTo BEFORE_EXIT
   '   End If
   
   sValue = Trim$(pValue)
   
   Select Case pName
         'ORG_TASK
      Case "ORG_TASK"
         If (sValue = gOrgTask.Constract) Then
            Get_Mod_Name = gOrgTask.ConstractName
         ElseIf (sValue = gOrgTask.Maintenance) Then
            Get_Mod_Name = gOrgTask.MaintenanceName
         ElseIf (sValue = gOrgTask.Support) Then
            Get_Mod_Name = gOrgTask.SupportName
         Else
            Get_Mod_Name = ""
         End If
         'ORG_CENTER
      Case "ORG_CENTER"
         If (sValue = "Y") Then
            Get_Mod_Name = "ส่วนกลาง"
         ElseIf (sValue = "N") Then
            Get_Mod_Name = "ภูมิภาค"
         Else
            Get_Mod_Name = ""
         End If
         'ORG_LEVEL
      Case "ORG_LEVEL"
         If (sValue = gOrgLevel.Department) Then
            Get_Mod_Name = gOrgLevel.DepartmentName
         ElseIf ((sValue = "1") Or (sValue = gOrgLevel.Region)) Then
            Get_Mod_Name = gOrgLevel.RegionName
         ElseIf ((sValue = "2") Or (sValue = gOrgLevel.Province)) Then
            Get_Mod_Name = gOrgLevel.ProvinceName
         ElseIf ((sValue = "3") Or (sValue = gOrgLevel.Amphur)) Then
            Get_Mod_Name = gOrgLevel.AmphurName
         Else
            Get_Mod_Name = ""
         End If
         'STATUS
      Case "STATUS"
         If (sValue = "Y") Then
            Get_Mod_Name = "ใช้งาน"
         ElseIf (sValue = "N") Then
            Get_Mod_Name = "ยกเลิก"
         Else
            Get_Mod_Name = ""
         End If
         'ELSE
      Case Else
         Get_Mod_Name = pValue
         
   End Select

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Get_Mod_Name")
   Err.Raise gErrhandler.LastErrNo, "SASDGetValue_Array", gErrhandler.LastErrMsg
End Function

Private Function CheckHavePartial(ByRef pSasc As SASc5CLI.SASc_5, ByVal pHandler As Long) As Boolean
   On Error GoTo ErrHandle

   Dim s As String
   Dim arr() As String
   Dim i As Long

   CheckHavePartial = False
   
   s = pSasc.SASDGetValue(pHandler, FLD_RET_PARTIAL_HEADER)
   If Trim$(s) = "" Then
      GoTo BEFORE_EXIT
   End If
   
   arr = Split(s, "|")
   If Not (UBound(arr) > 0) Then
      GoTo BEFORE_EXIT
   End If
   If UBound(arr) < 2 Then
      GoTo BEFORE_EXIT
   End If
   
   For i = 0 To UBound(arr) - 1 Step 2
      If i = 0 Then
         ReDim mPartialHeader(i) As tPartialHeader
      Else
         ReDim Preserve mPartialHeader(i) As tPartialHeader
      End If
      
      If (i + 1) < UBound(arr) Then
         mPartialHeader(i).fieldName = arr(i)
         If Trim$(arr(i + 1)) = "" Then
            mPartialHeader(i).maxIndex = 0
         Else
            mPartialHeader(i).maxIndex = CLng(arr(i + 1))
         End If
      End If
   Next
   
   CheckHavePartial = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckHavePartial")
   Err.Raise gErrhandler.LastErrNo, "CheckHavePartial", gErrhandler.LastErrMsg
End Function

Private Function GetValueHavePartial(ByRef pSasc As SASc5CLI.SASc_5, ByVal pHandler As Long, ByVal pName As String) As String
   On Error GoTo ErrHandle

   Dim sRet As String
   Dim maxIndex As Long
   Dim i As Long
   
   sRet = ""
   maxIndex = 0
   sRet = pSasc.SASDGetValue(pHandler, pName)
   
   If UBound(mPartialHeader) > 0 Then
      For i = 0 To UBound(mPartialHeader) - 1
         If pName = mPartialHeader(i).fieldName Then
            maxIndex = mPartialHeader(i).maxIndex
            Exit For
         End If
      Next i
      
      For i = 1 To maxIndex
         sRet = sRet & pSasc.SASDGetValue(pHandler, pName & PARTIAL_SYMBOL & i)
      Next i
   End If
   
   GetValueHavePartial = sRet

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetValueHavePartial")
   Err.Raise gErrhandler.LastErrNo, "GetValueHavePartial", gErrhandler.LastErrMsg
End Function

Private Function GetValueHavePartialForEMSS290(ByRef pSasc As SASc5CLI.SASc_5, ByVal pHandler As Long, ByVal pName As String) As String
   On Error GoTo ErrHandle

   Dim sRet As String
   Dim maxIndex As Long
   Dim i As Long
   
   sRet = ""
   maxIndex = 0
   sRet = pSasc.SASDGetValue(pHandler, pName)
   
   If UBound(mPartialHeader) >= 0 Then
      For i = 0 To UBound(mPartialHeader)
         If pName = mPartialHeader(i).fieldName Then
            maxIndex = mPartialHeader(i).maxIndex
            Exit For
         End If
      Next i
      
      For i = 1 To maxIndex
         sRet = sRet & pSasc.SASDGetValue(pHandler, pName & PARTIAL_SYMBOL & i)
      Next i
   End If
   
   GetValueHavePartialForEMSS290 = sRet

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetValueHavePartialForEMSS290")
   Err.Raise gErrhandler.LastErrNo, "GetValueHavePartialForEMSS290", gErrhandler.LastErrMsg
End Function

Public Function SASDGetValue_Array(ByRef mSaSc As SASc5CLI.SASc_5, ByVal rcode As Long, ByVal pName As String, ByVal pRow As Long) As String
   On Error GoTo ErrHandle

   SASDGetValue_Array = SASDGetValue(mSaSc, rcode, Trim$(pName) & "[" & pRow & "]")

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SASDGetValue_Array")
   Err.Raise gErrhandler.LastErrNo, "SASDGetValue_Array", gErrhandler.LastErrMsg
End Function

Public Function SASDGetValue(ByRef mSaSc As SASc5CLI.SASc_5, ByVal rcode As Long, ByVal pName As String) As String
   On Error GoTo ErrHandle

   If mHavePartialData Then
      SASDGetValue = GetValueHavePartial(mSaSc, rcode, Trim$(pName))
   Else
      SASDGetValue = mSaSc.SASDGetValue(rcode, Trim$(pName))
   End If
'GetValueHavePartialForEMSS290
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SASDGetValue")
   Err.Raise gErrhandler.LastErrNo, "SASDGetValue", gErrhandler.LastErrMsg
End Function

Public Function SASDGetValueForEMSS290(ByRef mSaSc As SASc5CLI.SASc_5, ByVal rcode As Long, ByVal pName As String) As String
   On Error GoTo ErrHandle

   If mHavePartialData Then
      SASDGetValueForEMSS290 = GetValueHavePartialForEMSS290(mSaSc, rcode, Trim$(pName))
   Else
      SASDGetValueForEMSS290 = mSaSc.SASDGetValue(rcode, Trim$(pName))
   End If

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SASDGetValueForEMSS290")
   Err.Raise gErrhandler.LastErrNo, "SASDGetValueForEMSS290", gErrhandler.LastErrMsg
End Function

Public Function SASDAddVar_Array(ByRef mSaSc As SASc5CLI.SASc_5, ByVal pSASD As Long, ByVal pName As String, ByVal pValue As String, ByVal pRow As Long) As Boolean
   On Error GoTo ErrHandle

   SASDAddVar_Array = False
   pName = Trim$(pName) & "[" & pRow & "]"

   If Not mSaSc.SASDAddVar(pSASD, pName, pValue) Then
      Call GetResMsg(ERR_CODE_SAS_ADDVAR_FAIL, , Trim$(pName), vbCritical, MSG_TITLE_CRITICAL)
      gWaitCallService = False
      GoTo BEFORE_EXIT
   End If

   SASDAddVar_Array = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SASDAddVar_Array")
   Err.Raise gErrhandler.LastErrNo, "SASDAddVar_Array", gErrhandler.LastErrMsg
End Function

Public Function SASDAddVar_Array_2D(ByRef mSaSc As SASc5CLI.SASc_5, ByVal pSASD As Long, ByVal pName As String, ByVal pValue As String, ByVal pRow As Long, ByVal pCol As Long) As Boolean
   On Error GoTo ErrHandle

   SASDAddVar_Array_2D = False
   pName = Trim$(pName) & "[" & pRow & "]" & "[" & pCol & "]"

   If Not mSaSc.SASDAddVar(pSASD, pName, pValue) Then
      Call GetResMsg(ERR_CODE_SAS_ADDVAR_FAIL, , Trim$(pName), vbCritical, MSG_TITLE_CRITICAL)
      gWaitCallService = False
      GoTo BEFORE_EXIT
   End If
   
   SASDAddVar_Array_2D = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SASDAddVar_Array_2D")
   Err.Raise gErrhandler.LastErrNo, "SASDAddVar_Array_2D", gErrhandler.LastErrMsg
End Function

'Replace * With %

Public Function ReplaceStarWithPercent(strTemp As String, Optional ByRef pHaveLike As String) As String
   On Error GoTo ErrHandle

   If InStr(strTemp, "*") > 0 Then
      pHaveLike = "Y"
   Else
      pHaveLike = "N"
      ReplaceStarWithPercent = strTemp
      GoTo BEFORE_EXIT
   End If
   strTemp = Replace(strTemp, "\", "\\")
   strTemp = Replace(strTemp, "%", "\%")
   strTemp = Replace(strTemp, "*", "%")
   
   ReplaceStarWithPercent = strTemp
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ReplaceStarWithPercent")
   Err.Raise gErrhandler.LastErrNo, "ReplaceStarWithPercent", gErrhandler.LastErrMsg
End Function

Public Function ConnectServer(ByRef mSaSc As SASc5CLI.SASc_5) As Boolean
   On Error GoTo ErrHandle

   Dim strHost() As String
   Dim lngPort() As Long
   Dim strGet1 As String
   Dim strGet2 As String
   Dim lngServerCount As Long
   Dim sTimeOut_Trans As String, sTimeOut_Search As String, sTimeOut_Report As String
   Dim i As Long
   Dim sRegisTryPath As String
   
   ConnectServer = False
   
   #If UAT_MODE = 1 Then
      sRegisTryPath = REGISTRY_PATH_UAT
   #Else
      sRegisTryPath = REGISTRY_PATH
   #End If

   mSaSc.RemoveAllServer

   '--- FOR GET REGISTRY ---------------------------
   Do While True
      lngServerCount = lngServerCount + 1
      strGet1 = Trim$(GetSetting(HKEY_LOCAL_MACHINE, sRegisTryPath, REG_DB_SERVER & CStr(lngServerCount)))
      strGet2 = Trim$(GetSetting(HKEY_LOCAL_MACHINE, sRegisTryPath, REG_DB_PORT & CStr(lngServerCount)))
      If Len(strGet1) = 0 Or Len(strGet2) = 0 Then
         lngServerCount = lngServerCount - 1
         Exit Do
      End If
      ReDim Preserve strHost(lngServerCount)
      strHost(lngServerCount) = strGet1
      ReDim Preserve lngPort(lngServerCount)
      lngPort(lngServerCount) = val(strGet2)
   Loop
   '------------------------------------------------

   '--- FOR GET REGISTRY  TIMEOUT ---------------------------
   sTimeOut_Trans = Trim$(GetSetting(HKEY_LOCAL_MACHINE, sRegisTryPath, REG_DB_TIMEOUT_TRANSACTION))
   sTimeOut_Search = Trim$(GetSetting(HKEY_LOCAL_MACHINE, sRegisTryPath, REG_DB_TIMEOUT_SEARCH))
   sTimeOut_Report = Trim$(GetSetting(HKEY_LOCAL_MACHINE, sRegisTryPath, REG_DB_TIMEOUT_REPORT))
   If IsNumeric(sTimeOut_Trans) Then CALL_SERVICE_TIMEOUT_TRANSECTION = sTimeOut_Trans
   If IsNumeric(sTimeOut_Search) Then CALL_SERVICE_TIMEOUT = sTimeOut_Search
   If IsNumeric(sTimeOut_Report) Then CALL_SERVICE_TIMEOUT_RPT = sTimeOut_Report
   '------------------------------------------------

   If lngServerCount = 0 Then
      Call HideWait
      MsgBox "ไม่พบข้อมูลการลงทะเบียน(Registry) ของระบบ กรุณาติดตั้งโปรแกรมใหม่อีกครั้ง หรือ แจ้งผู้ดูแลระบบ", vbCritical
      GoTo BEFORE_EXIT
   End If

   For i = 1 To lngServerCount
      If Not mSaSc.AddServer(strHost(i), lngPort(i)) Then
         Call HideWait
         MsgBox " SASc AddServer Error : " & mSaSc.GetLastError
         GoTo BEFORE_EXIT
      End If
   Next i

   If Not mSaSc.SetMKey(gSasmKey) Then
      Call HideWait
      MsgBox "Set Consult Manager Key Error : " & mSaSc.GetLastError
      GoTo BEFORE_EXIT
   End If
   
   If Not mSaSc.SetQKey(gSasqKey) Then
      Call HideWait
      MsgBox "Set Queue Key Error : " & mSaSc.GetLastError
      GoTo BEFORE_EXIT
   End If
   
   mSaSc.MaxRetry = 2
   mSaSc.ConnectTimeout = CALL_SERVICE_TIMEOUT_TRANSECTION
   
   'Call mSASc.AddMapServer("172.16.1.5", 10031, "192.2.200.37", 10031)
   
   If Not mSaSc.Connect Then
      Call HideWait
      MsgBox " Connect Error : " & mSaSc.GetLastError
      GoTo BEFORE_EXIT
   End If

   ConnectServer = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ConnectServer")
   Err.Raise gErrhandler.LastErrNo, "ConnectServer", gErrhandler.LastErrMsg
End Function

Public Function DisConnect(ByRef mSaSc As SASc5CLI.SASc_5) As Boolean
   On Error GoTo ErrHandle

   If Not mSaSc.DisConnect Then
      MsgBox "DisConnect Error : " & mSaSc.GetLastError
   End If

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DisConnect")
   Err.Raise gErrhandler.LastErrNo, "DisConnect", gErrhandler.LastErrMsg
End Function

Public Sub CreateLog(ByRef mSaSc As SASc5CLI.SASc_5)
   On Error GoTo ErrHandle

   mSaSc.LogDir = App.path & "\Log\"
   If Len(Dir$(mSaSc.LogDir, vbDirectory)) = 0 Then
      MkDir mSaSc.LogDir
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CreateLog")
   Err.Raise gErrhandler.LastErrNo, "CreateLog", gErrhandler.LastErrMsg
End Sub

Public Function FormatNumberEx(ByVal pData As String, Optional ByVal digit As Integer = 2, Optional ByVal isRequireComma As Boolean = True, Optional ByVal pDefaultValue As String = "", Optional minValue As Double = 1) As String
   Dim s As String
   s = Format_Number(pData, digit, isRequireComma)
   
   If val(UnFormat_Number(s)) < minValue Then
      s = pDefaultValue
   End If
   
   FormatNumberEx = s
End Function

Public Function Format_Number(ByVal pData As String, Optional ByVal digit As Integer = 2, Optional ByVal isRequireComma As Boolean = True, Optional ByVal zeroIsNull As Boolean = False) As String
   On Error GoTo ErrHandle

   Dim stmp As String
   Dim i As Integer
   Dim ret As String

   If digit = 0 Then
      stmp = ""
   Else
      stmp = "."
      For i = 1 To digit
         stmp = stmp & "0"
      Next
   End If

   If Not isRequireComma Then
      If Trim$(pData) <> "" Then
         ret = Format$(pData, "###0" & stmp)
      Else
         ret = "0" & stmp
      End If
   Else
      If Trim$(pData) <> "" Then
         ret = Format$(pData, "#,##0" & stmp)
      Else
         ret = "0" & stmp
      End If
   End If

   If zeroIsNull Then
      If val(UnFormat_Number(ret)) = 0 Then
         ret = ""
      End If
   End If

   Format_Number = ret

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Format_Number")
   Err.Raise gErrhandler.LastErrNo, "Format_Number", gErrhandler.LastErrMsg
End Function

Public Function Format_Meter(ByVal pData As String) As String
   On Error GoTo ErrHandle

   Dim stmp As String
   Dim i As Integer
   Dim j As Integer
   Dim Cnt As Integer
   stmp = ""
   If Trim$(pData) <> "" Then
      Cnt = 0
      j = Len(pData)
      For i = 0 To Len(pData) - 1
         stmp = Mid$(pData, j, 1) & stmp
         Cnt = Cnt + 1
         If Cnt >= 3 Then
            stmp = " " & stmp
            Cnt = 0
         End If
         j = j - 1
      Next i
   End If

   Format_Meter = stmp

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Format_Meter")
   Err.Raise gErrhandler.LastErrNo, "Format_Meter", gErrhandler.LastErrMsg
End Function

Function UnFormat_Number(ByVal pData As String, Optional digit As Long = 2) As String
   On Error GoTo ErrHandle

   UnFormat_Number = Format_Number(pData, digit, False)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "UnFormat_Number")
   Err.Raise gErrhandler.LastErrNo, "UnFormat_Number", gErrhandler.LastErrMsg
End Function

Public Function FormatOrgCodeName(ByVal pOrgFullcode As String, ByVal pOrgName As String) As String
   On Error GoTo ErrHandle
   
   Dim s As String
   
   s = Replace(pOrgFullcode, "-", "")
   s = Format_OrgAddress(s)
   s = s & " " & Trim$(pOrgName)
   
   FormatOrgCodeName = s

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FormatOrgCodeName")
   Err.Raise gErrhandler.LastErrNo, "FormatOrgCodeName", gErrhandler.LastErrMsg
End Function

Public Function Format_OrgAddress(ByVal pData As String, Optional ByVal isIncludeSpace As Boolean = True) As String
   On Error GoTo ErrHandle

   If Trim$(pData) <> "" Then
      If isIncludeSpace Then
         Format_OrgAddress = Mid(pData, 1, 3) & "-" & Mid(pData, 4, 2)
      Else
         Format_OrgAddress = Replace(pData, "-", "")
      End If
   Else
      Format_OrgAddress = gConstOrgAddressFormat
   End If

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Format_OrgAddress")
   Err.Raise gErrhandler.LastErrNo, "Format_OrgAddress", gErrhandler.LastErrMsg
End Function

Public Function Format_MachineEx(sData As String)
   On Error GoTo ErrHandle

   If Len(sData) = 9 Then
      Format_MachineEx = Format_Machine(sData, True, "F")
   Else
      Format_MachineEx = Format_Machine(sData, True, "B")
   End If

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Format_MachineEx")
   Err.Raise gErrhandler.LastErrNo, "Format_MachineEx", gErrhandler.LastErrMsg
End Function

Public Function Format_Machine(ByVal pData As String, Optional ByVal isIncludeSpace As Boolean = True, Optional sBudgetEquipType As String) As String
   On Error GoTo ErrHandle

   Dim tmpBudgetEquipType As String

   If sBudgetEquipType <> "" Then
      tmpBudgetEquipType = sBudgetEquipType
   Else
      tmpBudgetEquipType = gCurrBudgetEquipType
   End If

   If tmpBudgetEquipType = gBudgetEquipType.NonGov_Code Then     'ในเงินทุน
      If Trim$(pData) <> "" Then
         If isIncludeSpace Then
            Format_Machine = Mid(pData, 1, 2) & "-" & Mid(pData, 3, 4) & "-" & Mid(pData, 7, 2) & "-" & Mid(pData, 9, 1)
         Else
            Format_Machine = Replace(pData, "-", "")
         End If
      Else
         Format_Machine = gConstMachineFormat9
      End If
   ElseIf tmpBudgetEquipType = gBudgetEquipType.Gov_Code Then 'นอกเงินทุน
      If Trim$(pData) <> "" Then
         If isIncludeSpace Then
            Format_Machine = Mid(pData, 1, 2) & "-" & Mid(pData, 3, 4) & "-" & Mid(pData, 7, 2)
         Else
            Format_Machine = Replace(pData, "-", "")
         End If
      Else
         Format_Machine = gConstMachineFormat8
      End If
   Else
      If (Len(pData) = 9) Then
         If isIncludeSpace Then
            Format_Machine = Mid(pData, 1, 2) & "-" & Mid(pData, 3, 4) & "-" & Mid(pData, 7, 2) & "-" & Mid(pData, 9, 1)
         Else
            Format_Machine = Replace(pData, "-", "")
         End If
      ElseIf (Len(pData) = 8) Then
         If isIncludeSpace Then
            Format_Machine = Mid(pData, 1, 2) & "-" & Mid(pData, 3, 4) & "-" & Mid(pData, 7, 2)
         Else
            Format_Machine = Replace(pData, "-", "")
         End If
      Else
         Format_Machine = gConstMachineFormat9
      End If
   End If

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Format_Machine")
   Err.Raise gErrhandler.LastErrNo, "Format_Machine", gErrhandler.LastErrMsg
End Function

Public Function Format_ScreenNo(ByVal pScreenNo As String, Optional sAppType As String) As String
   On Error GoTo ErrHandle

   Dim tmpAppType As String

   If sAppType <> "" Then
      tmpAppType = sAppType
   Else
      tmpAppType = gCurrAppType
   End If

   '"EMSSB01"
  
   If tmpAppType = gAppType.App_Part_Type_P Then     'ระบบจัดซื้อครุภัณฑ์สำนักงาน
      If Trim$(pScreenNo) <> "" Then
         Format_ScreenNo = Mid(pScreenNo, 1, 4) & "C" & Mid(pScreenNo, 6, 7)
      Else
         Format_ScreenNo = pScreenNo
      End If
   ElseIf tmpAppType = gAppType.App_Part_Type_E Then     'ระบบจัดซื้อเครื่องจักรกล
      If Trim$(pScreenNo) <> "" Then
         Format_ScreenNo = Mid(pScreenNo, 1, 4) & "B" & Mid(pScreenNo, 6, 7)
      Else
         Format_ScreenNo = pScreenNo
      End If
   ElseIf tmpAppType = gAppType.App_Part_Type_S Then     'ระบบจัดจ้าง
      If Trim$(pScreenNo) <> "" Then
         Format_ScreenNo = Mid(pScreenNo, 1, 4) & "E" & Mid(pScreenNo, 6, 7)
      Else
         Format_ScreenNo = pScreenNo
      End If
   
   End If

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Format_ScreenNo")
   Err.Raise gErrhandler.LastErrNo, "Format_ScreenNo", gErrhandler.LastErrMsg
End Function

Public Function Validate_Machine(ByVal sDohNo As String, Optional isRequire As Boolean = True, Optional ByVal pCaption1 = "", Optional ByVal pCaption2 = "", Optional ByVal isShowError As Boolean = True) As Boolean
   On Error GoTo ErrHandle

   Validate_Machine = False
   Dim sFormat As String
   Dim intLenght As Integer
 
   If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then  'ในเงินทุน
      sFormat = gConstMachineFormat9
      intLenght = 9
   Else 'นอกเงินทุน
      sFormat = gConstMachineFormat8
      intLenght = 8
   End If
   
   If Not isRequire Then
      If sDohNo = sFormat Then Validate_Machine = True: GoTo BEFORE_EXIT
   Else
      If sDohNo = sFormat Then
         If isShowError Then Call GetResMsg(0, GetMsg(Missing_Data, pCaption1), , vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
      Else
         If Not IsNumeric(Replace(Replace(sDohNo, "-", ""), "_", "")) Then
            If isShowError Then Call GetResMsg(0, GetMsg(Missing_Data, pCaption1), , vbExclamation, MSG_TITLE_EXCLAMATION)
            GoTo BEFORE_EXIT
         End If
      End If
   End If
   
   If Len(Replace(Replace(sDohNo, "-", ""), "_", "")) < intLenght Then
      If isShowError Then Call GetResMsg(0, GetMsg(Invalid_Data, pCaption1, pCaption2), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   Else
      Validate_Machine = True
   End If

   Validate_Machine = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Machine")
   Err.Raise gErrhandler.LastErrNo, "Validate_Machine", gErrhandler.LastErrMsg
End Function

Public Function Validate_MskMachine(ByVal MskEd As MaskEdBox, Optional isRequire As Boolean = True, Optional ByVal pCaption1 = "", Optional ByVal pCaption2 = "", Optional ByVal isShowError As Boolean = True) As Boolean
   On Error GoTo ErrHandle

   Dim sFormat As String
   Dim intLenght As Integer
 
   Validate_MskMachine = False
   
   If Not Validate_Machine(MskEd.Text, isRequire, pCaption1, pCaption2, isShowError) Then GoTo BEFORE_EXIT
   
   '   If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then  'ในเงินทุน
   '      sFormat = gConstMachineFormat9
   '      intLenght = 9
   '   Else 'นอกเงินทุน
   '      sFormat = gConstMachineFormat8
   '      intLenght = 8
   '   End If
   '
   '   If Not isRequire Then
   '      If MskEd.Text = sFormat Then Validate_MskMachine = True: GoTo BEFORE_EXIT
   '   Else
   '      If MskEd.Text = sFormat Then
   '        If isShowError Then Call GetResMsg(0, GetMsg(Missing_Data, pCaption1), , vbExclamation, MSG_TITLE_EXCLAMATION)
   '        GoTo BEFORE_EXIT
   '      Else
   '          If Not IsNumeric(Replace(Replace(MskEd.Text, "-", ""), "_", "")) Then
   '            If isShowError Then Call GetResMsg(0, GetMsg(Missing_Data, pCaption1), , vbExclamation, MSG_TITLE_EXCLAMATION)
   '            GoTo BEFORE_EXIT
   '          End If
   '      End If
   '   End If
   '
   '   If Len(Replace(Replace(MskEd.Text, "-", ""), "_", "")) < intLenght Then
   '     If isShowError Then Call GetResMsg(0, GetMsg(Invalid_Data, pCaption1, pCaption2), , vbExclamation, MSG_TITLE_EXCLAMATION)
   '     GoTo BEFORE_EXIT
   '   Else
   '     Validate_MskMachine = True
   '   End If
   Validate_MskMachine = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_MskMachine")
   Err.Raise gErrhandler.LastErrNo, "Validate_MskMachine", gErrhandler.LastErrMsg
End Function

Public Function Validate_MskOrgAddress(ByVal MskEd As MaskEdBox, Optional isRequire As Boolean = True, Optional ByVal pCaption1 = "", Optional ByVal pCaption2 = "") As Boolean
   On Error GoTo ErrHandle
 
   Validate_MskOrgAddress = False
   
   If Not isRequire Then
      If MskEd.Text = gConstOrgAddressFormat Then Validate_MskOrgAddress = True: GoTo BEFORE_EXIT
   Else
      If MskEd.Text = gConstOrgAddressFormat Then
         Call GetResMsg(0, GetMsg(Missing_Data, pCaption1), , vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Len(Replace(Replace(MskEd.Text, "-", ""), "_", "")) < 5 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, pCaption1, pCaption2), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   Else
      Validate_MskOrgAddress = True
   End If

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_MskOrgAddress")
   Err.Raise gErrhandler.LastErrNo, "Validate_MskOrgAddress", gErrhandler.LastErrMsg
End Function

Public Function Validate_MskCardId(ByVal MskEd As MaskEdBox, Optional isRequire As Boolean = True, Optional ByVal pCaption1 = "", Optional ByVal pCaption2 = "") As Boolean
   On Error GoTo ErrHandle

   Dim sFormat As String
   Dim intLenght As Integer
 
   Validate_MskCardId = False
   intLenght = 13
   
   If Not isRequire Then
      If MskEd.Text = sFormat Then Validate_MskCardId = True: GoTo BEFORE_EXIT
   Else
      If MskEd.Text = sFormat Then
         Call GetResMsg(0, GetMsg(Missing_Data, pCaption1), , vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
      Else
         If Not IsNumeric(Replace(Replace(MskEd.Text, "-", ""), "_", "")) Then
            Call GetResMsg(0, GetMsg(Missing_Data, pCaption1), , vbExclamation, MSG_TITLE_EXCLAMATION)
            GoTo BEFORE_EXIT
         End If
      End If
   End If
   
   If Len(Replace(Replace(MskEd.Text, "-", ""), "_", "")) < intLenght Then
      Call GetResMsg(0, GetMsg(Invalid_Data, pCaption1, pCaption2), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   Else
      Validate_MskCardId = True
   End If

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_MskCardId")
   Err.Raise gErrhandler.LastErrNo, "Validate_MskCardId", gErrhandler.LastErrMsg
End Function

Public Function Unformat_TaxId(sData As String) As String
   On Error GoTo ErrHandle

   sData = Replace(sData, "-", "")
   sData = Replace(sData, "(", "")
   sData = Replace(sData, ")", "")
   Unformat_TaxId = Replace(sData, "_", "")

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Unformat_TaxId")
   Err.Raise gErrhandler.LastErrNo, "Unformat_TaxId", gErrhandler.LastErrMsg
End Function

Public Function Format_TaxId(ByVal sData As String, Optional ByVal format13 As Boolean = False) As String
   On Error GoTo ErrHandle

   If Len(Unformat_TaxId(sData)) = 10 Then
      If Not format13 Then
         Format_TaxId = Mid(sData, 1, 1) & "-" & Mid(sData, 2, 4) & "-" & Mid(sData, 6, 4) & "-" & Mid(sData, 10, 1)
      Else
         Format_TaxId = Mid(sData, 1, 1) & "-" & Mid(sData, 2, 4) & "-" & Mid(sData, 6, 4) & "_" & "-" & Mid(sData, 10, 1) & right$(gConstTaxId, Len(gConstTaxId) - 14)
      End If
   ElseIf Len(Unformat_TaxId(sData)) = 13 Then
      Format_TaxId = Mid(sData, 1, 1) & "-" & Mid(sData, 2, 4) & "-" & Mid(sData, 6, 5) & "-" & Mid(sData, 11, 2) & "-" & Mid(sData, 13, 1)
   Else
      Format_TaxId = sData
   End If

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Format_TaxId")
   Err.Raise gErrhandler.LastErrNo, "Format_TaxId", gErrhandler.LastErrMsg
End Function

Public Function FormatTaxId(ByVal sData As String) As String
   On Error GoTo ErrHandle

   FormatTaxId = Format_TaxId(sData, True)

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FormatTaxId")
   Err.Raise gErrhandler.LastErrNo, "FormatTaxId", gErrhandler.LastErrMsg
End Function

Public Function Unformat_BookBankNo(sData As String) As String
   On Error GoTo ErrHandle

   sData = Replace(sData, "-", "")
   sData = Replace(sData, "(", "")
   sData = Replace(sData, ")", "")
   Unformat_BookBankNo = Replace(sData, "_", "")

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Unformat_BookBankNo")
   Err.Raise gErrhandler.LastErrNo, "Unformat_BookBankNo", gErrhandler.LastErrMsg
End Function

Public Function Format_BookBankNo(sData As String) As String
   On Error GoTo ErrHandle

   If Len(sData) = 0 Then
      GoTo BEFORE_EXIT
   End If
   
   If Len(sData) = 10 Then
      Format_BookBankNo = Mid$(sData, 1, 3) & "-" & Mid$(sData, 4, 1) & "-" & Mid$(sData, 5, 5) & "-" & Mid$(sData, 10, 1)
   ElseIf Len(sData) = 12 Then
      Format_BookBankNo = Mid$(sData, 1, 1) & "-" & Mid$(sData, 2, 3) & "-" & Mid$(sData, 5, 4) & "-" & Mid$(sData, 9, 4)
   Else
      Format_BookBankNo = sData
      GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Format_BookBankNo")
   Err.Raise gErrhandler.LastErrNo, "Format_BookBankNo", gErrhandler.LastErrMsg
End Function

Public Sub CallSASDFree(ByRef mSaSc As SASc5CLI.SASc_5, Optional ByVal pSASD_In As Long = 0, Optional ByVal pSASD_Out As Long = 0)
   On Error GoTo ErrHandle

   gWaitCallService = False

   If mSaSc Is Nothing Then GoTo BEFORE_EXIT
   If pSASD_In > 0 Then
      Call mSaSc.SASDFree(pSASD_In)
   End If

   If pSASD_Out > 0 Then
      Call mSaSc.SASDFree(pSASD_Out)
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CallSASDFree")
   Err.Raise gErrhandler.LastErrNo, "CallSASDFree", gErrhandler.LastErrMsg
End Sub

Public Function CheckNumberFloating(ByVal sTxt As String, ByVal DigitFormat As String) As Boolean
   On Error GoTo ErrHandle

   Dim i As Long
   Dim lngDigitNumber As Long
   Dim lngDigitFloating As Long

   CheckNumberFloating = False
   sTxt = Trim$(Replace(sTxt, ",", ""))

   If Not IsNumeric(sTxt) Then GoTo BEFORE_EXIT

   i = InStr(1, DigitFormat, ".")
   If i <= 0 Then
      lngDigitNumber = Len(DigitFormat)
      lngDigitFloating = 0
   Else
      lngDigitFloating = Len(Mid(DigitFormat, i + 1))
      lngDigitNumber = Len(Mid(DigitFormat, 1, i - 1))
   End If

   i = InStr(1, sTxt, ".")
   If i <= 0 Then
      If lngDigitNumber < Len(sTxt) Then
         GoTo BEFORE_EXIT
      End If
      
   Else
      
      If lngDigitNumber < Len(Mid(sTxt, 1, i - 1)) Then
         GoTo BEFORE_EXIT
      End If
      
      If Len(Mid(sTxt, i + 1)) = 0 Then
         GoTo BEFORE_EXIT  ' เช่น  250.
      Else
      
         If lngDigitFloating < Len(Mid(sTxt, i + 1)) Then
            GoTo BEFORE_EXIT
         End If
      
      End If
      
   End If
   
   CheckNumberFloating = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckNumberFloating")
   Err.Raise gErrhandler.LastErrNo, "CheckNumberFloating", gErrhandler.LastErrMsg
End Function

Public Function GetCheckVersion(frm As Form, ByRef sApp_Msg As String, ByRef sMsgFileId As String) As Boolean
   On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim sData As String, sApp_Version_Msg As String
   Dim sServiceName As String
   Dim sCaption As String

   sCaption = "ไม่สามารถ check version ได้"
   sServiceName = "SEC_CheckVersion"
   GetCheckVersion = False
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "APP_CODE", APP_CODE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "APP_VERSION", gVersion) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, sServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT
   'rcode = gSASc.CallService(sServiceName, pSASD, CALL_SERVICE_TIMEOUT)
   frm.lblProcess.Caption = ""
   If rcode <= 0 Then
      Call GetResMsg(0, sCaption, sServiceName & " " & gSaSc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
      Call EndProgram
      GoTo BEFORE_EXIT
   End If
      
   sData = SASDGetValue(gSaSc, rcode, "RET_CODE")
   sApp_Msg = SASDGetValue(gSaSc, rcode, "APP_MSG")
   sMsgFileId = SASDGetValue(gSaSc, rcode, "MSG_FILE_ID")
   gCurrentDateTime = SASDGetValue(gSaSc, rcode, "CURRENT_DATETIME")
   
   gCurrentDate = Mid$(gCurrentDateTime, 1, 10)
   gDatabaseMode = SASDGetValue(gSaSc, rcode, "DATABASE_MODE")
   
   'Flag For Check ACC Implement
   gAccImplementDate = gSaSc.SASDGetValue(rcode, "ACC_IMPLEMENT_DATE")
   
   If (gAccImplementDate <> "") Then
      If DateDiff("d", modDate.Str2Date(gAccImplementDate), modDate.Str2Date(gCurrentDate)) < 0 Then
         gAccImplementFlag = False
      Else
         gAccImplementFlag = True
      End If
   Else
      gAccImplementFlag = False
   End If
   
   'gAccImplementFlag = True
   

   
   'SetCurrentTime (gCurrentDateTime)
   sApp_Version_Msg = gSaSc.SASDGetValue(rcode, "DEPLOY_MSG")
   frmMain.lblDeployMsg.Caption = sApp_Version_Msg
   
   If val(sData) = 0 Then '0 - Application is current version
      GetCheckVersion = True
   ElseIf val(sData) = 1 Then '1 - Applicaton is older version but allow to use.
      sApp_Version_Msg = gSaSc.SASDGetValue(rcode, "APP_VERSION_MSG")
      If Trim$(sApp_Version_Msg) <> "" Then Call GetResMsg(0, sApp_Version_Msg, , vbInformation, MSG_TITLE_INFORMATION)
      GetCheckVersion = True
   ElseIf val(sData) = 2 Then '2 - Application is older version and not allow to use.
      sApp_Version_Msg = gSaSc.SASDGetValue(rcode, "APP_VERSION_MSG")
      Call GetResMsg(0, sApp_Version_Msg, , vbCritical, MSG_TITLE_CRITICAL)
      GetCheckVersion = False
   ElseIf val(sData) = 6 Then 'จะมีการ Deploy version ใหม่
      sApp_Version_Msg = gSaSc.SASDGetValue(rcode, "DEPLOY_MSG")
      Call GetResMsg(0, sApp_Version_Msg, , vbCritical, MSG_TITLE_CRITICAL)
      GetCheckVersion = False
   Else
      sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
      Call GetResMsg(0, sCaption, sData, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   If gCurrentDateTime <> "" Then
      Call SaveSetting(HKEY_LOCAL_MACHINE, REGISTRY_PATH & "\" & APP_CODE, REG_LAST_LOGIN, gCurrentDateTime)
   End If
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetCheckVersion")
   Err.Raise gErrhandler.LastErrNo, "GetCheckVersion", gErrhandler.LastErrMsg
End Function

Public Function ClearAppNode(ByVal sAppCpde As String) As Boolean
   On Error GoTo ErrHandle

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearAppNode")
   Err.Raise gErrhandler.LastErrNo, "ClearAppNode", gErrhandler.LastErrMsg
End Function

Public Function GetCheckRegister(ByVal sMacAddress As String, ByVal sComputerName As String) As Boolean
   On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim sServiceName As String
   Dim sCaption As String
   Dim sData As String
   Dim sRet_Msg As String
   Dim sStatus As String
   Dim lRowcount As Long
   
   GetCheckRegister = False
   sCaption = "ไม่สามารถ check Register ได้"
   sServiceName = "SEC_GetClientRegister"
   
   If Len(sMacAddress) = 0 Then
      sMacAddress = modSysUtil.GetMacAddress
   End If
   If Len(sComputerName) = 0 Then
      sComputerName = modSysUtil.GetComputerName
   End If
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "MAC_ADDRESS", sMacAddress) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, sServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT
   If rcode <= 0 Then
      Call GetResMsg(0, sCaption, sServiceName & " " & gSaSc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
      Call EndProgram
      GoTo BEFORE_EXIT
   End If
   
   sData = gSaSc.SASDGetValue(rcode, "RET_CODE")
   sRet_Msg = gSaSc.SASDGetValue(rcode, "RET_MSG")
   sStatus = gSaSc.SASDGetValue(rcode, "STATUS")
   sCaption = gSaSc.SASDGetValue(rcode, "RECORD_COUNT")
   lRowcount = val(sCaption)
   
   If lRowcount = 0 Then
      MsgBox GetMsg(No_Data_Found, MSG_REGIS_NON_REGIS), vbExclamation, MSG_TITLE_EXCLAMATION
      Screen.MousePointer = vbDefault
      frmRegister.gMacAddress = sMacAddress
      frmRegister.gComputerName = sComputerName
      frmRegister.Show vbModal
      If Not frmRegister.REGIS_COMPLETE Then GoTo BEFORE_EXIT
      Unload frmRegister
   ElseIf lRowcount >= 1 Then
      If StrComp(Trim(sStatus), REGISTER_STATUS_APPROVE) = 0 Then
         GetCheckRegister = True
      Else
         GetCheckRegister = False
         MsgBox GetMsg(No_Data_Found, MSG_REGIS_NON_ACTIVE), vbExclamation, MSG_TITLE_EXCLAMATION
         GoTo BEFORE_EXIT
      End If
   Else
      MsgBox GetMsg(No_Data_Match, MSG_REGIS_CALL_BACK_ADMIN), vbExclamation, MSG_TITLE_EXCLAMATION
      GoTo BEFORE_EXIT
   End If
   GetCheckRegister = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetCheckRegister")
   Err.Raise gErrhandler.LastErrNo, "GetCheckRegister", gErrhandler.LastErrMsg
End Function

Public Function CheckLogin(ByVal sUsername As String, ByVal sPassword As String, ByRef retCode As String, ByRef retMsg As String) As Boolean
   On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim sData As String
   Dim sServiceName As String
   Dim in_APP_VERSION As String

   'in_APP_VERSION = App.Major & "." & App.Minor & "." & App.Revision & "." & "0"
   in_APP_VERSION = App.Major & "." & App.Minor & "." & App.Revision

   CheckLogin = False

   sServiceName = "DOH_Authenticate"
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "USER_NAME", UCase$(sUsername)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "USER_PASSWORD", sPassword) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "APP_CODE", APP_CODE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "APP_VERSION", in_APP_VERSION) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "MAC_ADDRESS", modSysUtil.GetMacAddress) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "COMPUTER_NAME", modSysUtil.GetComputerName) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, sServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT
   'rcode = gSASc.CallService(sServiceName, pSASD, CALL_SERVICE_TIMEOUT)

   If rcode <= 0 Then
      Call GetResMsg(ERR_CODE_LOGIN_FAIL, , sServiceName & " " & gSaSc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
      Call EndProgram
      GoTo BEFORE_EXIT
   End If

   sData = gSaSc.SASDGetValue(rcode, "RET_CODE")
   If val(sData) = 1001 Then
      sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
      Call GetResMsg(0, GetMsg(Invalid_UserOrPassWord), sData, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT

   ElseIf val(sData) = 2000 Then

      sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
      Call GetResMsg(ERR_CODE_LOGIN_FAIL, " เนื่องจาก" & vbNewLine & sData, sData, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT

   ElseIf val(sData) > 0 And val(sData) <> RET_CODE_WARNING_CHANGE_PASSWORD And val(sData) <> RET_CODE_PASSWORD_EXPIRE Then
      sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
      Call GetResMsg(ERR_CODE_LOGIN_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If

   retCode = sData
   retMsg = gSaSc.SASDGetValue(rcode, "RET_MSG_TH")
   'GoTo BEFORE_EXIT
   gUser.UserID = SASDGetValue(gSaSc, rcode, "USER_ID")
   gUser.UserName = UCase$(SASDGetValue(gSaSc, rcode, "USER_NAME"))
   gUser.FirstName = SASDGetValue(gSaSc, rcode, "FIRSTNAME")
   gUser.LastName = SASDGetValue(gSaSc, rcode, "LASTNAME")
   gUser.Org_ID = SASDGetValue(gSaSc, rcode, "ORG_ID")
   gUser.org_code = SASDGetValue(gSaSc, rcode, "ORG_CODE")
   gUser.org_subcode = SASDGetValue(gSaSc, rcode, "ORG_SUBCODE")
   gUser.org_name = SASDGetValue(gSaSc, rcode, "ORG_NAME")
   gUser.org_level = SASDGetValue(gSaSc, rcode, "ORG_LEVEL")
   gUser.org_center = SASDGetValue(gSaSc, rcode, "ORG_CENTER")
   gUser.org_task = SASDGetValue(gSaSc, rcode, "ORG_TASK")
   gUser.Parent_Org_ID = SASDGetValue(gSaSc, rcode, "ORG_ID_PARENT")
   gUser.Parent_Org_Name = SASDGetValue(gSaSc, rcode, "ORG_NAME_PARENT")
   gUser.Parent_Org_Name = SASDGetValue(gSaSc, rcode, "ORG_NAME_PARENT")
   gUser.Org_Tel = SASDGetValue(gSaSc, rcode, "TEL")

   gUser.Org_ADDR_NO = SASDGetValue(gSaSc, rcode, "ADDR_NO")
   gUser.Org_ADDR_MOO = SASDGetValue(gSaSc, rcode, "ADDR_MOO")
   gUser.Org_ADDR_BUILDING = SASDGetValue(gSaSc, rcode, "ADDR_BUILDING")
   gUser.Org_ADDR_ROAD = SASDGetValue(gSaSc, rcode, "ADDR_ROAD")
   gUser.Org_ADDR_TUMBON = SASDGetValue(gSaSc, rcode, "ADDR_TUMBON")
   gUser.Org_ADDR_AMPHUR = SASDGetValue(gSaSc, rcode, "ADDR_AMPHUR")
   gUser.Org_ADDR_POSTCODE = SASDGetValue(gSaSc, rcode, "ADDR_POSTCODE")
   gUser.PRV_CODE = SASDGetValue(gSaSc, rcode, "PRV_CODE")
   gUser.PRV_NAME = SASDGetValue(gSaSc, rcode, "PRV_NAME")
   gUser.Default_Budget_Year = GetBudgetYear(ThaiDate((left$(gCurrentDateTime, 10))))

   Call ConCatAddress
   glblExpire = SASDGetValue(gSaSc, rcode, "EXPIRE_DATE")
   If glblExpire <> "" Then
      glblExpire = ThaiDate(glblExpire)
      glblExpire = "กรุณาเปลี่ยนรหัสผ่านก่อนวันที่ " & glblExpire & " (วันที่รหัสผ่านหมดอายุ)"
   End If
   APP_ID = val(SASDGetValue(gSaSc, rcode, "APP_ID"))

   Call SaveSetting(HKEY_LOCAL_MACHINE, REGISTRY_PATH & "\" & APP_CODE, REG_DEF_USER, gUser.UserName)

   CheckLogin = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "CheckLogin")
   Err.Raise gErrhandler.LastErrNo, "CheckLogin", gErrhandler.LastErrMsg
End Function

Public Function Format_Address(ByRef tAddress As OrgAddressType, Optional addrtype As Enum_Format_address = SHORT_ADDR) As String
   On Error GoTo ErrHandle
      
   Dim strFullAddress As String
   Dim strShortAddress As String
   
   strFullAddress = IIf(tAddress.addrNo <> "", "เลขที่ " & tAddress.addrNo, "") & IIf(tAddress.addrMoo <> "", " หมู่ " & tAddress.addrMoo, "") & IIf(tAddress.addrSoi <> "", " ซอย " & tAddress.addrSoi, "") & IIf(tAddress.addrBuilding <> "", " อาคาร" & tAddress.addrBuilding, "") & IIf(tAddress.addrRoad <> "", " ถนน" & tAddress.addrRoad, "")
   
   If tAddress.addrPrvCode = CONST_PROVINCE_CODE_BANGKOK Then
      strFullAddress = strFullAddress & IIf(tAddress.addrTumbon <> "", " แขวง" & tAddress.addrTumbon, "") & IIf(tAddress.addrAmphur <> "", " เขต" & tAddress.addrAmphur, "") & IIf(tAddress.addrPrvName <> "", " " & tAddress.addrPrvName, "")
   Else
      strFullAddress = strFullAddress & IIf(tAddress.addrTumbon <> "", " ตำบล" & tAddress.addrTumbon, "") & IIf(tAddress.addrAmphur <> "", " อำเภอ" & tAddress.addrAmphur, "") & IIf(tAddress.addrPrvName <> "", " จังหวัด " & tAddress.addrPrvName, "")
   End If
   
   strFullAddress = strFullAddress & IIf(tAddress.addrPostCode <> "", " " & tAddress.addrPostCode, "")
   
   strShortAddress = IIf(tAddress.addrNo <> "", "เลขที่ " & tAddress.addrNo, "") & IIf(tAddress.addrMoo <> "", " ม. " & tAddress.addrMoo, "") & IIf(tAddress.addrSoi <> "", " ซ. " & tAddress.addrSoi, "") & IIf(tAddress.addrBuilding <> "", " อาคาร" & tAddress.addrBuilding, "") & IIf(tAddress.addrRoad <> "", " ถ." & tAddress.addrRoad, "")
   
   If tAddress.addrPrvCode = CONST_PROVINCE_CODE_BANGKOK Then
      strShortAddress = strShortAddress & IIf(tAddress.addrTumbon <> "", " แขวง" & tAddress.addrTumbon, "") & IIf(tAddress.addrAmphur <> "", " เขต" & tAddress.addrAmphur, "") & IIf(tAddress.addrPrvName <> "", " " & tAddress.addrPrvName, "")
   Else
      strShortAddress = strShortAddress & IIf(tAddress.addrTumbon <> "", " ต." & tAddress.addrTumbon, "") & IIf(tAddress.addrAmphur <> "", " อ." & tAddress.addrAmphur, "") & IIf(tAddress.addrPrvName <> "", " จ. " & tAddress.addrPrvName, "")
   End If
   
   strShortAddress = strShortAddress & IIf(tAddress.addrPostCode <> "", " " & tAddress.addrPostCode, "")
   
   tAddress.fullAddr = strFullAddress
   tAddress.shortAddr = strShortAddress
   
   If addrtype = FUll_ADDR Then
      Format_Address = strFullAddress
   Else
      Format_Address = strShortAddress
   End If

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Format_Address")
   Err.Raise gErrhandler.LastErrNo, "Format_Address", gErrhandler.LastErrMsg
End Function

Public Sub ConCatAddress()
   
   Dim strFullAddress As String
   Dim strShortAddress As String
   
   strFullAddress = IIf(gUser.Org_ADDR_NO <> "", "เลขที่ " & gUser.Org_ADDR_NO, "") & IIf(gUser.Org_ADDR_MOO <> "", " หมู่ " & gUser.Org_ADDR_MOO, "") & IIf(gUser.Org_ADDR_BUILDING <> "", " อาคาร" & gUser.Org_ADDR_BUILDING, "") & IIf(gUser.Org_ADDR_ROAD <> "", " ถนน" & gUser.Org_ADDR_ROAD, "")
   
   If gUser.PRV_CODE = CONST_PROVINCE_CODE_BANGKOK Then
      strFullAddress = strFullAddress & IIf(gUser.Org_ADDR_TUMBON <> "", " แขวง" & gUser.Org_ADDR_TUMBON, "") & IIf(gUser.Org_ADDR_AMPHUR <> "", " เขต" & gUser.Org_ADDR_AMPHUR, "") & IIf(gUser.PRV_NAME <> "", " " & gUser.PRV_NAME, "")
   Else
      strFullAddress = strFullAddress & IIf(gUser.Org_ADDR_TUMBON <> "", " ตำบล" & gUser.Org_ADDR_TUMBON, "") & IIf(gUser.Org_ADDR_AMPHUR <> "", " อำเภอ" & gUser.Org_ADDR_AMPHUR, "") & IIf(gUser.PRV_NAME <> "", " จังหวัด " & gUser.PRV_NAME, "")
   End If
   
   strFullAddress = strFullAddress & IIf(gUser.Org_ADDR_POSTCODE <> "", " " & gUser.Org_ADDR_POSTCODE, "")
   
   strShortAddress = IIf(gUser.Org_ADDR_NO <> "", "เลขที่ " & gUser.Org_ADDR_NO, "") & IIf(gUser.Org_ADDR_MOO <> "", " ม. " & gUser.Org_ADDR_MOO, "") & IIf(gUser.Org_ADDR_BUILDING <> "", " อาคาร" & gUser.Org_ADDR_BUILDING, "") & IIf(gUser.Org_ADDR_ROAD <> "", " ถ." & gUser.Org_ADDR_ROAD, "")
   
   If gUser.PRV_CODE = CONST_PROVINCE_CODE_BANGKOK Then
      strShortAddress = strShortAddress & IIf(gUser.Org_ADDR_TUMBON <> "", " แขวง" & gUser.Org_ADDR_TUMBON, "") & IIf(gUser.Org_ADDR_AMPHUR <> "", " เขต" & gUser.Org_ADDR_AMPHUR, "") & IIf(gUser.PRV_NAME <> "", " " & gUser.PRV_NAME, "")
   Else
      strShortAddress = strShortAddress & IIf(gUser.Org_ADDR_TUMBON <> "", " ต." & gUser.Org_ADDR_TUMBON, "") & IIf(gUser.Org_ADDR_AMPHUR <> "", " อ." & gUser.Org_ADDR_AMPHUR, "") & IIf(gUser.PRV_NAME <> "", " จ. " & gUser.PRV_NAME, "")
   End If
   
   strShortAddress = strShortAddress & IIf(gUser.Org_ADDR_POSTCODE <> "", " " & gUser.Org_ADDR_POSTCODE, "")
   
   gUser.Org_FULL_ADDR = strFullAddress
   gUser.Org_SHORT_ADDR = strShortAddress
   
End Sub

Public Sub EndProgram()
   On Error GoTo ErrHandle

   '######### ใช้ออกจากโปรแกรมเฉพาะ service ตายเท่านั้นน่ะคร้าบ ########
   DebugPrint ("-----------------------------------------------------------")
   DebugPrint ("At = " & Now)
   DebugPrint ("gRunTime = " & gRuntime)
   If Not gSaSc Is Nothing Then
      Call DisConnect(gSaSc)
      Set gSaSc = Nothing
   End If
   DebugPrint ("2")
   DebugPrint ("FORMS = " & Forms.count)
   Call UnloadAllForm
   DebugPrint ("3")
   DebugPrint ("FORMS = " & Forms.count)
   If Not gErrhandler Is Nothing Then Set gErrhandler = Nothing
   If Not gConColl Is Nothing Then Set gConColl = Nothing
   If Not gConHwnd Is Nothing Then Set gConHwnd = Nothing
   If Not gUser Is Nothing Then Set gUser = Nothing
   DebugPrint ("4")
   DebugPrint ("FORMS = " & Forms.count)
   'DebugPrint ("Before End")
   End
   'DebugPrint ("After End")

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EndProgram")
   Err.Raise gErrhandler.LastErrNo, "EndProgram", gErrhandler.LastErrMsg
End Sub

Public Sub Get_Default_Username(txtUsername As SmartTextBox)
   On Error GoTo ErrHandle

   Dim strData As String

   strData = Trim$(GetSetting(HKEY_LOCAL_MACHINE, REGISTRY_PATH & "\" & APP_CODE, REG_DEF_USER))
   If strData <> "" Then
      txtUsername.Text = strData
   Else
      txtUsername.Text = ""
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Get_Default_Username")
   Err.Raise gErrhandler.LastErrNo, "Get_Default_Username", gErrhandler.LastErrMsg
End Sub

'Public Function CallService(ByRef mSASc As SASc5CLI.SASc_5, ByVal pServiceName As String, ByVal pSASD As Long, ByRef pSout As Long, Optional ByVal pTimeout As Long = 60, Optional ByVal Enum_Msg As Enum_MsgType = Run_Data_Fail) As Boolean
'On Error GoTo ErrHandle
'
'   CallService = False
'
'   If Not SASDAddVar(mSASc, pSASD, "USER_NAME", gUserName) Then
'      GoTo BEFORE_EXIT
'   End If
'
'   pSout = gSASc.CallService(pServiceName, pSASD, pTimeout)
'   If pSout <= 0 Then
'      If mSASc Is Nothing Then GoTo BEFORE_EXIT
'
'      gDetail = "[Service] " & pServiceName & vbCrLf & mSASc.GetLastError
'      If Enum_Msg = Run_Data_Fail Then
'         MsgBox GetMsg(Run_Data_Fail, "ประมวลผล"), vbCritical, MSG_TITLE_CRITICAL
'      Else
'         MsgBox GetMsg(Enum_Msg), vbCritical, MSG_TITLE_CRITICAL
'      End If
'      Call EndProgram
'      GoTo BEFORE_EXIT
'   End If
'   gWaitCallService = False
'   CallService = True
'
'BEFORE_EXIT:
'   Exit Function
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "CallService")
'   Err.Raise gErrhandler.LastErrNo, "CallService", gErrhandler.LastErrMsg
'End Function

'!!!!!CallService with Write Log!!!!!
Public Function CallService(ByRef mSaSc As SASc5CLI.SASc_5, ByVal pServiceName As String, ByVal pSASD As Long, ByRef pSout As Long, Optional ByVal pTimeout As Long = 60, Optional ByVal Enum_Msg As Enum_MsgType = Run_Data_Fail) As Boolean
   On Error GoTo ErrHandle
   
   Dim sIn As String
   Dim dataIn As String
   
   Dim sOut As String
   Dim dataOut As String
   
   Dim isAuthenticate As Boolean
      
   CallService = False
   
   'เช็ค Service Login? เพื่อไม่ต้อง Write log Password
   If pServiceName = "DOH_Authenticate" Then
      isAuthenticate = True
   Else
      isAuthenticate = False
   End If
   
   If Not isAuthenticate Then
      If Not SASDAddVar(mSaSc, pSASD, "USER_NAME", gUserName) Then
         GoTo BEFORE_EXIT
      End If
      '      If SASDGetValue(mSasc, pSASD, "ORG_ID") = "" Then
      '         If Not SASDAddVar(mSasc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
      '      End If
   End If
   
   'Log Input
   sIn = gSaSc.SASDGetFirstVar(pSASD)
   
   Call gLog.LogSimpleMessage(gSaSc.LogDir, "#Service: " & pServiceName)
   'Call LogSimpleMessage(gSASc.LogDir, "#Service Map To: " & "")
   Call gLog.LogSimpleMessage(gSaSc.LogDir, "#Time : " & Now)
   Call gLog.LogSimpleMessage(gSaSc.LogDir, "#Input : ")
      
   Do While Len(sIn) > 0
      dataIn = gSaSc.SASDGetValue(pSASD, sIn)
      
      If isAuthenticate Then
         If sIn = "USER_PASSWORD" Then
            Call gLog.LogSimpleMessage(gSaSc.LogDir, gLog.FormatLogInput_Output(sIn, ""))
         Else
            Call gLog.LogSimpleMessage(gSaSc.LogDir, gLog.FormatLogInput_Output(sIn, dataIn))
         End If
      Else
         Call gLog.LogSimpleMessage(gSaSc.LogDir, gLog.FormatLogInput_Output(sIn, dataIn))
      End If
      
      sIn = gSaSc.SASDGetNextVar(pSASD)
   Loop
   
   pSout = gSaSc.CallService(pServiceName, pSASD, pTimeout)
   If pSout <= 0 Then
      If mSaSc Is Nothing Then GoTo BEFORE_EXIT
   
      gDetail = "[Service] " & pServiceName & vbCrLf & mSaSc.GetLastError
      If Enum_Msg = Run_Data_Fail Then
         MsgBox GetMsg(Run_Data_Fail, "ประมวลผล"), vbCritical, MSG_TITLE_CRITICAL
      Else
         MsgBox GetMsg(Enum_Msg), vbCritical, MSG_TITLE_CRITICAL
      End If
      
      Call gLog.LogSimpleMessage(gSaSc.LogDir, "!!!!!!!!!!Call service fail!!!!!!!!!!!!")
      Call EndProgram
      GoTo BEFORE_EXIT
   End If
   
   sOut = gSaSc.SASDGetFirstVar(pSout)
   
   Call gLog.LogSimpleMessage(gSaSc.LogDir, "====================================================")
   Call gLog.LogSimpleMessage(gSaSc.LogDir, "#Time : " & Now)
   Call gLog.LogSimpleMessage(gSaSc.LogDir, "#Output : ")
   Do While Len(sOut) > 0
      dataOut = gSaSc.SASDGetValue(pSout, sOut)
      Call gLog.LogSimpleMessage(gSaSc.LogDir, gLog.FormatLogInput_Output(sOut, dataOut))
      sOut = gSaSc.SASDGetNextVar(pSout)
   Loop
   
   Call gLog.LogSimpleMessage(gSaSc.LogDir, "----------------------------------------------------")
   Call gLog.LogSimpleMessage(gSaSc.LogDir, "====================================================")
      
   gWaitCallService = False
   CallService = True
   
   mHavePartialData = CheckHavePartial(gSaSc, pSout)
      
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CallService")
   Err.Raise gErrhandler.LastErrNo, "CallService", gErrhandler.LastErrMsg
End Function

Public Function AddEXtra_Var(ByRef mSaSc As SASc5CLI.SASc_5, ByVal pSASD As Long) As Boolean
   On Error GoTo ErrHandle

   '   AddEXtra_Var = False
   '   If Not SASDAddVar(mSASc, pSASD, "USER_NAME", gUser.UserName) Then
   '      GoTo BEFORE_EXIT
   '   End If
   
   MsgBox "!!!!!! ประกาศ !!!!!! -Msg Box นี้มาจาก Function AddExtra_Var ซึ่งยกเลิกใช้แล้ว และต้องเปลี่ยนวิธีการ Call Service ให้เรียกจาก modUtil.CallService เพื่อ Write Log ครับ ^(•_•)^", vbExclamation, "ประกาศ"
   
   AddEXtra_Var = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddEXtra_Var")
   Err.Raise gErrhandler.LastErrNo, "AddEXtra_Var", gErrhandler.LastErrMsg
End Function

'********** BOMBY ****************
'********** pUserDate ใช้format เป็นปี พ.ศ. (วัน/เดือน/ปี) ***********
Public Function GetBudgetYear(pUserDate As String) As String
   On Error GoTo ErrHandle

   Dim temp As String
   Dim strCompare As String
   Dim final As String
   Dim i As Long
   Dim j As Long
   
   GetBudgetYear = ""
   If pUserDate = gConstMskDate Then
      MsgBox GetMsg(Missing_Data, "วันที่"), vbExclamation, MSG_TITLE_EXCLAMATION
      GoTo BEFORE_EXIT:
   Else
      If Not Validate_Date(pUserDate, , , , False, False) Then
         'MsgBox GetMsg(Invalid_Data, "วันที่"), vbExclamation, MSG_TITLE_EXCLAMATION
         GoTo BEFORE_EXIT
      End If
   End If
   
   strCompare = ""
   strCompare = BUDGET_DD_LAST & "/" & BUDGET_MM_LAST & "/"
   final = BUDGET_DD_END & "/" & BUDGET_MM_END & "/"
   If Len(pUserDate) = 0 Then Exit Function
   temp = pUserDate
   final = final & right(temp, 4)
   strCompare = strCompare & right(temp, 4)
   i = DateCompare(final, strCompare)
   j = DateCompare(pUserDate, strCompare)
   
   If i <= j Then
      GetBudgetYear = right(temp, 4)
   Else
      GetBudgetYear = val(right(temp, 4)) + 1
   End If

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetBudgetYear")
   Err.Raise gErrhandler.LastErrNo, "GetBudgetYear", gErrhandler.LastErrMsg
End Function

'*************BOMBY**************
'********** pData ใช้format เป็นปี ใดก็ได้(พ.ศ. หรือ ค.ศ.) (วัน/เดือน/ปี) ***********
Public Function GetPeriod(pData As String) As Long
   On Error GoTo ErrHandle

   Dim lDay As Long
   Dim lMonth As Long
   Dim total As Long
   
   lDay = val(left$(pData, 2))
   lMonth = val(Mid$(pData, 4, 2))
   
   If lMonth < START_MM_PERIOD Then
      total = (lMonth - 1) * 2
      total = total + 6
   Else
      lMonth = lMonth - START_MM_PERIOD
      total = lMonth * 2
   End If
   
   If lDay <= 15 Then
      total = total + 1
   Else
      total = total + 2
   End If

   GetPeriod = total
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetPeriod")
   Err.Raise gErrhandler.LastErrNo, "GetPeriod", gErrhandler.LastErrMsg
End Function

Public Function GetBudgetYearMonth(ByVal pMonth As Integer, ByVal pBudgetYear As String) As String
   On Error GoTo ErrHandle
   
   Dim strDate As String
   
   If Not IsNumeric(pMonth) Or Not IsNumeric(pBudgetYear) Then
      GetBudgetYearMonth = ""
      GoTo BEFORE_EXIT
   End If
   
   If pMonth >= 10 And pMonth <= 12 Then
      GetBudgetYearMonth = val(pBudgetYear) - 1 & Format$(pMonth, "00")
   ElseIf pMonth >= 1 And pMonth <= 9 Then
      GetBudgetYearMonth = pBudgetYear & Format$(pMonth, "00")
   Else
      GetBudgetYearMonth = ""
   End If
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetBudgetYearMonth")
   Err.Raise gErrhandler.LastErrNo, "GetBudgetYearMonth", gErrhandler.LastErrMsg
End Function

Public Function GetBDYearOfBudgetYear(ByVal pMonth As Integer, ByVal pBudgetYear As String) As String
   On Error GoTo ErrHandle
   
   Dim strDate As String
   
   If Not IsNumeric(pMonth) Or Not IsNumeric(pBudgetYear) Then
      GetBDYearOfBudgetYear = ""
      GoTo BEFORE_EXIT
   End If
   
   If pMonth >= 10 And pMonth <= 12 Then
      GetBDYearOfBudgetYear = val(pBudgetYear) - 1
   ElseIf pMonth >= 1 And pMonth <= 9 Then
      GetBDYearOfBudgetYear = pBudgetYear
   Else
      GetBDYearOfBudgetYear = ""
   End If
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetBDYearOfBudgetYear")
   Err.Raise gErrhandler.LastErrNo, "GetBDYearOfBudgetYear", gErrhandler.LastErrMsg
End Function

Public Sub UnloadAllForm()
   On Error Resume Next

   Dim i As Long
   Dim ctrl As control

   For i = Forms.count - 1 To 0 Step -1
      '   For Each ctrl In Forms(i).control
      '      If TypeOf ctrl Is Timer Then
      '         ctrl.Enable = False
      '      End If
      '      ctrl.Clear
      '       Unload ctrl
      '   Next ctrl
      Unload Forms(i)
   Next

End Sub

Public Sub UnloadFormLogOut()
   On Error Resume Next

   Dim i As Long

   For i = Forms.count - 1 To 0 Step -1
      If Forms(i).name <> frmMain.name Then Unload Forms(i)
   Next

End Sub

Public Function MsgBox_UnloadProgram() As Boolean
   On Error GoTo ErrHandle

   MsgBox_UnloadProgram = False
   If MsgBox("ต้องการจบโปรแกรม หรือไม่ ?", vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
   MsgBox_UnloadProgram = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MsgBox_UnloadProgram")
   Err.Raise gErrhandler.LastErrNo, "MsgBox_UnloadProgram", gErrhandler.LastErrMsg
End Function

Public Sub GetData_Record_Array(ByRef mSaSc As SASc5CLI.SASc_5, ByVal rcode As Long, ByRef pData() As String, ByVal pRow As Long, Optional pRecordName As String = VAR_RECORD)
   On Error GoTo ErrHandle

   Dim blnEOF As Boolean
   Dim iStart As Long, i As Long
   Dim sOut_Data As String

   iStart = 1
   ReDim pData(UBound(pData)) As String
   sOut_Data = SASDGetValue_Array(mSaSc, rcode, pRecordName, pRow)

   For i = 0 To UBound(pData)
      pData(i) = Trim$(GetParam(sOut_Data, iStart, blnEOF))
   Next

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetData_Record_Array")
   Err.Raise gErrhandler.LastErrNo, "GetData_Record_Array", gErrhandler.LastErrMsg
End Sub

Public Sub GetData_Record_Array_2(ByRef mSaSc As SASc5CLI.SASc_5, ByVal rcode As Long, ByRef pData() As String, ByVal pRow As Long)
   On Error GoTo ErrHandle

   Dim blnEOF As Boolean
   Dim iStart As Long, i As Long
   Dim sOut_Data As String

   iStart = 1
   ReDim pData(UBound(pData)) As String
   sOut_Data = SASDGetValue_Array(mSaSc, rcode, VAR_RECORD_2, pRow)

   For i = 0 To UBound(pData)
      pData(i) = Trim$(GetParam(sOut_Data, iStart, blnEOF))
   Next

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetData_Record_Array_2")
   Err.Raise gErrhandler.LastErrNo, "GetData_Record_Array_2", gErrhandler.LastErrMsg
End Sub

Public Function Get_HostSmartis() As Boolean
   On Error GoTo ErrHandle

   Dim pSASD As Long, i As Long
   Dim rcode As Long, Rowcount As Long
   Dim sData As String
   Dim pData(2) As String

   Dim sMsgThai As String
   Dim mServiceName As String
   Get_HostSmartis = False

   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar_Array(gSaSc, pSASD, "COMMON_NAME", "SMARTIS_HOST", 0) Then GoTo BEFORE_EXIT
   If Not SASDAddVar_Array(gSaSc, pSASD, "COMMON_NAME", "SMARTIS_PORT", 1) Then GoTo BEFORE_EXIT
   If Not SASDAddVar_Array(gSaSc, pSASD, "COMMON_NAME", "SMARTIS_HOST_INSURE", 2) Then GoTo BEFORE_EXIT
   If Not SASDAddVar_Array(gSaSc, pSASD, "COMMON_NAME", "SMARTIS_PORT_INSURE", 3) Then GoTo BEFORE_EXIT
   If Not SASDAddVar_Array(gSaSc, pSASD, "COMMON_NAME", "SMARTIS_HOST_NOTICE", 4) Then GoTo BEFORE_EXIT
   If Not SASDAddVar_Array(gSaSc, pSASD, "COMMON_NAME", "SMARTIS_PORT_NOTICE", 5) Then GoTo BEFORE_EXIT
   If Not SASDAddVar_Array(gSaSc, pSASD, "COMMON_NAME", "SMARTIS_HOST_TEMPLATE", 6) Then GoTo BEFORE_EXIT
   If Not SASDAddVar_Array(gSaSc, pSASD, "COMMON_NAME", "SMARTIS_PORT_TEMPLATE", 7) Then GoTo BEFORE_EXIT
   If Not SASDAddVar_Array(gSaSc, pSASD, "COMMON_NAME", "SMARTIS_HOST_REGISTER", 8) Then GoTo BEFORE_EXIT
   If Not SASDAddVar_Array(gSaSc, pSASD, "COMMON_NAME", "SMARTIS_PORT_REGISTER", 9) Then GoTo BEFORE_EXIT
   If Not SASDAddVar_Array(gSaSc, pSASD, "COMMON_NAME", "SMARTIS_HOST_GPS", 10) Then GoTo BEFORE_EXIT
   If Not SASDAddVar_Array(gSaSc, pSASD, "COMMON_NAME", "SMARTIS_PORT_GPS", 11) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar_Array(gSaSc, pSASD, "COMMON_NAME", "TEMPLATE_FILE_ID_EQUIP", 12) Then GoTo BEFORE_EXIT
   If Not SASDAddVar_Array(gSaSc, pSASD, "COMMON_NAME", "TEMPLATE_FILE_ID_EQUIP_REPL", 13) Then GoTo BEFORE_EXIT
   If Not SASDAddVar_Array(gSaSc, pSASD, "COMMON_NAME", "TEMPLATE_FILE_ID_E2_P126", 14) Then GoTo BEFORE_EXIT
   If Not SASDAddVar_Array(gSaSc, pSASD, "COMMON_NAME", "TEMPLATE_FILE_ID_EC1", 15) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar_Array(gSaSc, pSASD, "COMMON_NAME", "TEMPLATE_FILE_ID_OFF_EQ", 16) Then GoTo BEFORE_EXIT
   If Not SASDAddVar_Array(gSaSc, pSASD, "COMMON_NAME", "TEMPLATE_FILE_ID_SURVEY", 17) Then GoTo BEFORE_EXIT
   If Not SASDAddVar_Array(gSaSc, pSASD, "COMMON_NAME", "TEMPLATE_FILE_BANK_ONLINE", 18) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "ROW_COUNT", 19) Then GoTo BEFORE_EXIT
   
   mServiceName = "EMS_LstCommonProperty"
   If Not CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT
   If rcode <= 0 Then
      Call GetResMsg(ERR_CODE_LOAD_FAIL, , mServiceName & " " & gSaSc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
      Call EndProgram
      GoTo BEFORE_EXIT
   End If

   sData = gSaSc.SASDGetValue(rcode, "RET_CODE")
   If val(sData) = RET_DATA_NOT_FOUND Then
      Call GetResMsg(0, GetMsg(No_Data_Found), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   ElseIf val(sData) = RET_INVALID_PRECONDITION Or val(sData) = RET_DUPLICATE_DATA Then
      sMsgThai = gSaSc.SASDGetValue(rcode, RET_MSG_TH)
      Call GetResMsg(0, GetMsg(Invalid_Data, , sMsgThai), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
      sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
      Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If

   sData = gSaSc.SASDGetValue(rcode, "ROW_COUNT")
   Rowcount = val(sData)

   For i = 0 To Rowcount - 1
      pData(0) = SASDGetValue_Array(gSaSc, rcode, "COMMON_NAME", i)
      pData(1) = SASDGetValue_Array(gSaSc, rcode, "COMMON_VALUE", i)
   
      If Trim$(pData(0)) = "SMARTIS_HOST" Then
         gHostSmtis = Trim$(pData(1))
      ElseIf Trim$(pData(0)) = "SMARTIS_PORT" Then
         gPortSmtis = Trim$(pData(1))
      ElseIf Trim$(pData(0)) = "SMARTIS_HOST_INSURE" Then
         gHostSmtisInsure = Trim$(pData(1))
      ElseIf Trim$(pData(0)) = "SMARTIS_PORT_INSURE" Then
         gPortSmtisInsure = Trim$(pData(1))
      ElseIf Trim$(pData(0)) = "SMARTIS_HOST_NOTICE" Then
         gHostSmtisNotice = Trim$(pData(1))
      ElseIf Trim$(pData(0)) = "SMARTIS_PORT_NOTICE" Then
         gPortSmtisNotice = Trim$(pData(1))
      ElseIf Trim$(pData(0)) = "SMARTIS_HOST_TEMPLATE" Then
         gHostSmtisImportTemplate = Trim$(pData(1))
      ElseIf Trim$(pData(0)) = "SMARTIS_PORT_TEMPLATE" Then
         gPortSmtisImportTemplate = Trim$(pData(1))
      ElseIf Trim$(pData(0)) = "SMARTIS_HOST_REGISTER" Then
         gHostSmtisRegister = Trim$(pData(1))
      ElseIf Trim$(pData(0)) = "SMARTIS_PORT_REGISTER" Then
         gPortSmtisRegister = Trim$(pData(1))
      ElseIf Trim$(pData(0)) = "SMARTIS_HOST_GPS" Then
         gHostSmtisGps = Trim$(pData(1))
      ElseIf Trim$(pData(0)) = "SMARTIS_PORT_GPS" Then
         gPortSmtisGps = Trim$(pData(1))
      ElseIf Trim$(pData(0)) = "TEMPLATE_FILE_ID_EQUIP" Then
         gTemplateFileIdEquip = Trim$(pData(1))
      ElseIf Trim$(pData(0)) = "TEMPLATE_FILE_ID_EQUIP_REPL" Then
         gTemplateFileIdEquipRepl = Trim$(pData(1))
      ElseIf Trim$(pData(0)) = "TEMPLATE_FILE_ID_E2_P126" Then
         gTemplateFileIdE2P126 = Trim$(pData(1))
      ElseIf Trim$(pData(0)) = "TEMPLATE_FILE_ID_EC1" Then
         gTemplateFileIdEc1 = Trim$(pData(1))
      ElseIf Trim$(pData(0)) = "TEMPLATE_FILE_ID_OFF_EQ" Then
         gTemplateFileIdOffEq = Trim$(pData(1))
      ElseIf Trim$(pData(0)) = "TEMPLATE_FILE_ID_SURVEY" Then
         gTemplateFileIdSurvey = Trim$(pData(1))
      ElseIf Trim$(pData(0)) = "TEMPLATE_FILE_BANK_ONLINE" Then
         gTemplateFileIdBankOnline = Trim$(pData(1))
      End If
   Next
   
   Get_HostSmartis = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "Get_HostSmartis")
   Err.Raise gErrhandler.LastErrNo, "Get_HostSmartis", gErrhandler.LastErrMsg
End Function

Public Function Get_DBMode() As Boolean
   On Error GoTo ErrHandle

   Dim pSASD As Long, i As Long
   Dim rcode As Long, Rowcount As Long
   Dim sData As String
   Dim pData(2) As String

   Dim sMsgThai As String
   Dim mServiceName As String
   Get_DBMode = False

   'pSASD = gSASc.SASDAlloc
   'If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   'If Not SASDAddVar_Array(gSASc, pSASD, "COMMON_NAME", "DATABASE_MODE", 0) Then GoTo BEFORE_EXIT
   'If Not SASDAddVar(gSASc, pSASD, "ROW_COUNT", 1) Then GoTo BEFORE_EXIT
   '
   'If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
   'mServiceName = "EMS_LstDBMode"
   'rcode = gSASc.CallService(mServiceName, pSASD, CALL_SERVICE_TIMEOUT)
   '
   'If rcode <= 0 Then
   '   Call GetResMsg(ERR_CODE_LOAD_FAIL, , mServiceName & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
   '   Call EndProgram
   '   GoTo BEFORE_EXIT
   'End If
   '
   'sData = gSASc.SASDGetValue(rcode, "RET_CODE")
   'If val(sData) = RET_DATA_NOT_FOUND Then
   '   Call GetResMsg(0, GetMsg(No_Data_Found), , vbExclamation, MSG_TITLE_EXCLAMATION)
   '   GoTo BEFORE_EXIT
   'ElseIf val(sData) = RET_INVALID_PRECONDITION Or val(sData) = RET_DUPLICATE_DATA Then
   '   sMsgThai = gSASc.SASDGetValue(rcode, RET_MSG_TH)
   '   Call GetResMsg(0, GetMsg(Invalid_Data, , sMsgThai), , vbExclamation, MSG_TITLE_EXCLAMATION)
   '   GoTo BEFORE_EXIT
   'ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   '   sData = gSASc.SASDGetValue(rcode, "RET_MSG")
   '   Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
   '   GoTo BEFORE_EXIT
   'End If
   '
   'sData = gSASc.SASDGetValue(rcode, "ROW_COUNT")
   'Rowcount = val(sData)
   'For i = 0 To Rowcount - 1
   '   pData(0) = SASDGetValue_Array(gSASc, rcode, "COMMON_NAME", i)
   '   pData(1) = SASDGetValue_Array(gSASc, rcode, "COMMON_VALUE", i)
   '   gDBMode = Trim$(pData(1))
   'Next

   Get_DBMode = True

BEFORE_EXIT:
   'Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   'Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "Get_DBMode")
   Err.Raise gErrhandler.LastErrNo, "Get_DBMode", gErrhandler.LastErrMsg
End Function

Public Function FormatMask(pData As String, pformat As String, Optional pPromptChar As String = "_", Optional pMaskChar As String = "#") As String
   On Error GoTo ErrHandle

   Dim lngNext As Long
   Dim lngFormatNext As Long
   Dim lngLenFormat As Long
   Dim strTemp As String
   Dim strResult As String

   FormatMask = ""
   
   lngFormatNext = 1
   lngNext = 1
   lngLenFormat = Len(pformat)
   Do While (lngLenFormat >= lngFormatNext)
      strTemp = Mid$(pformat, lngFormatNext, 1)
      If Not strTemp = pMaskChar Then
         strResult = strResult & strTemp
      Else
         strTemp = Mid$(pData, lngNext, 1)
         If Len(Trim$(strTemp)) = 0 Then
            strTemp = pPromptChar
         End If
         strResult = strResult & strTemp
         lngNext = lngNext + 1
      End If
      lngFormatNext = lngFormatNext + 1
   Loop
   
   FormatMask = strResult

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FormatMask")
   Err.Raise gErrhandler.LastErrNo, "FormatMask", gErrhandler.LastErrMsg
End Function

Public Sub DrawLineHorizonSpecial(pVSP As SVSP, pCol() As Long, pformat As String, pStartCol As Long, pEndCol As Long)
   On Error GoTo ErrHandle

   Dim TmpCol() As String
   Dim StartX As Double
   Dim endX As Double
   Dim i As Long
   Dim tmpSUM As Double

   With pVSP
      TmpCol = Split(VSP_CalTable(pformat, CLng(.PageWidth) - CLng(.MarginLeft) - CLng(.MarginRight), pCol(), pVSP.newlineSymbol), "|")
   
      For i = LBound(TmpCol) To UBound(TmpCol)
         TmpCol(i) = Replace(TmpCol(i), "<", "")
         TmpCol(i) = Replace(TmpCol(i), "^", "")
         TmpCol(i) = Replace(TmpCol(i), ">", "")
         TmpCol(i) = Replace(TmpCol(i), "~", "")
         TmpCol(i) = Replace(TmpCol(i), "!", "")
         TmpCol(i) = Replace(TmpCol(i), pVSP.newlineSymbol, "")
      Next i
   
      If pStartCol > 1 Then
         For i = 1 To pStartCol - 1
            tmpSUM = tmpSUM + CLng(TmpCol(i - 1))
         Next i
      End If
      StartX = tmpSUM + .MarginLeft
   
      tmpSUM = 0
      For i = pStartCol - 1 To pEndCol - 1
         tmpSUM = tmpSUM + CLng(TmpCol(i))
      Next i
      endX = StartX + tmpSUM
   
      Call .DrawLine(StartX, .currentY, endX, .currentY)
   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DrawLineHorizonSpecial")
   Err.Raise gErrhandler.LastErrNo, "DrawLineHorizonSpecial", gErrhandler.LastErrMsg
End Sub

Public Sub DrawLineVerticalSpecial(pVSP As SVSP, pCol() As Long, pformat As String, pStartCol As Long, pStartY As Double, pEndY As Double)
   On Error GoTo ErrHandle

   Dim TmpCol() As String
   Dim StartX As Double
   Dim endX As Double
   Dim i As Long
   Dim tmpSUM As Double

   With pVSP
      TmpCol = Split(VSP_CalTable(pformat, CLng(.PageWidth) - CLng(.MarginLeft) - CLng(.MarginRight), pCol(), pVSP.newlineSymbol), "|")
   
      For i = LBound(TmpCol) To UBound(TmpCol)
         TmpCol(i) = Replace(TmpCol(i), "<", "")
         TmpCol(i) = Replace(TmpCol(i), "^", "")
         TmpCol(i) = Replace(TmpCol(i), ">", "")
         TmpCol(i) = Replace(TmpCol(i), "~", "")
         TmpCol(i) = Replace(TmpCol(i), "!", "")
         TmpCol(i) = Replace(TmpCol(i), .newlineSymbol, "")
      Next i
   
      If pStartCol > 1 Then
         For i = 1 To pStartCol - 1
            tmpSUM = tmpSUM + CLng(TmpCol(i - 1))
         Next i
      End If
      StartX = tmpSUM + .MarginLeft
   
      Call .DrawLine(StartX, pStartY, StartX, pEndY)
   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DrawLineVerticalSpecial")
   Err.Raise gErrhandler.LastErrNo, "DrawLineVerticalSpecial", gErrhandler.LastErrMsg
End Sub

Public Sub DrawRectangle(pVSP As SVSP, pCol() As Long, pformat As String, pStartY As Double, pEndY As Double, pCurCol As Long)
   On Error GoTo ErrHandle

   Dim TmpCol() As String
   Dim StartX As Double
   Dim endX As Double
   Dim i As Long
   Dim tmpSUM As Double
   Dim lineHeight As Long
   
   With pVSP
      TmpCol = Split(VSP_CalTable(pformat, CLng(.PageWidth) - CLng(.MarginLeft) - CLng(.MarginRight), pCol(), pVSP.newlineSymbol), "|")
   
      For i = LBound(TmpCol) To UBound(TmpCol)
         TmpCol(i) = Replace(TmpCol(i), "<", "")
         TmpCol(i) = Replace(TmpCol(i), "^", "")
         TmpCol(i) = Replace(TmpCol(i), ">", "")
         TmpCol(i) = Replace(TmpCol(i), "~", "")
         TmpCol(i) = Replace(TmpCol(i), "!", "")
         TmpCol(i) = Replace(TmpCol(i), .newlineSymbol, "")
      Next i
   
      If pCurCol > 1 Then
         For i = 1 To pCurCol - 1
            tmpSUM = tmpSUM + CLng(TmpCol(i - 1))
         Next i
      End If
      StartX = tmpSUM + .MarginLeft
   
      endX = StartX + CLng(TmpCol(pCurCol - 1))
   
      Call .DrawLine(StartX, pStartY, endX, pStartY)   'top
      Call .DrawLine(StartX, pEndY, endX, pEndY)      'bottom
      Call .DrawLine(StartX, pStartY, StartX, pEndY)    'left
      Call .DrawLine(endX, pStartY, endX, pEndY)   'right
      
   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DrawRectangle")
   Err.Raise gErrhandler.LastErrNo, "DrawRectangle", gErrhandler.LastErrMsg
End Sub

Public Sub DrawDotLine(mvsp As SVSP, ByVal strFormat As String, ByVal pStartCol As Long, ByVal pEndCol As Long)
   On Error GoTo ErrHandle
   
   Dim mLastY As Double
   Dim mCol() As Long
   
   With mvsp
      
      mLastY = .currentY
      .currentY = .currentY - 100
      .penStyle = psDot
      Call DrawLineHorizonSpecial(mvsp, mCol, strFormat, pStartCol, pEndCol)
      .penStyle = psSolid
      .currentY = mLastY
      
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DrawLineDot")
   Err.Raise gErrhandler.LastErrNo, "DrawLineDot", gErrhandler.LastErrMsg
End Sub

Public Function GetBudgetEquiptTypeDesc(pCode As String) As String
   On Error GoTo ErrHandle

   Dim strDesc As String

   GetBudgetEquiptTypeDesc = ""

   Select Case pCode
      Case gBudgetEquipType.Gov_Code
         strDesc = gBudgetEquipType.Gov_Desc
      Case gBudgetEquipType.NonGov_Code
         strDesc = gBudgetEquipType.NonGov_Desc
   End Select
   
   GetBudgetEquiptTypeDesc = strDesc
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetBudgetEquiptTypeDesc")
   Err.Raise gErrhandler.LastErrNo, "GetBudgetEquiptTypeDesc", gErrhandler.LastErrMsg
End Function

Public Sub PrintHeaderReportGlobal(mvsp As SVSP, pCenterLine1 As String, pCenterLine2 As String, pPage As String, pPrintDate As String, pHeaderSize As Long, Optional ByVal pPrintBudgetTypeOnTopLeft As Boolean = False)
   On Error GoTo ErrHandle

   Call PrintHeaderGlobal(mvsp, pCenterLine1, pCenterLine2, pPrintDate, , pPrintBudgetTypeOnTopLeft)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeaderReport")
   Err.Raise gErrhandler.LastErrNo, "PrintHeaderReport", gErrhandler.LastErrMsg
End Sub

Public Sub PrintHeaderGlobal(mvsp As SVSP, pCenterLine1 As String, pCenterLine2 As String, pPrintDate As String, Optional pHeaderSize As Long = G_FONTSIZETOP, Optional ByVal pPrintBudgetTypeOnTopLeft As Boolean = False, Optional ByVal fmtHeader1 As String = C_REPORT_HEADER_FORMAT_LINE1, Optional ByVal fmtHeader2 As String = C_REPORT_HEADER_FORMAT_LINE2, Optional ByVal fmtCondition As String = C_REPORT_HEADER_FORMAT_CONDITION, Optional ByVal condition As String = "", Optional bStartOnTop As Boolean = True, Optional ByVal bPrintDate As Boolean = True, Optional ByVal bFontBold As Boolean = True)
   On Error GoTo ErrHandle

   Dim blnFBold As Boolean
   Dim lngFSize As Long
   Dim tblBorder As TableBorderSettings
   Dim sCaption1 As String, sCaption2 As String, sCaption3 As String
   Dim sHeader As String
   Dim StartCurX As Long
   Dim StartCurY As Long
   Dim curX As Long
   Dim curY As Long
   Dim pCol() As Long

   If (InStrRev(fmtHeader1, ";") = Len(fmtHeader1)) Then
      fmtHeader1 = left$(fmtHeader1, Len(fmtHeader1) - 1) & mvsp.newlineSymbol
   End If
   If (InStrRev(fmtHeader2, ";") = Len(fmtHeader2)) Then
      fmtHeader2 = left$(fmtHeader2, Len(fmtHeader2) - 1) & mvsp.newlineSymbol
   End If
   If (InStrRev(fmtCondition, ";") = Len(fmtCondition)) Then
      fmtCondition = left$(fmtCondition, Len(fmtCondition) - 1) & mvsp.newlineSymbol
   End If

   blnFBold = mvsp.FontBold And bFontBold
   lngFSize = mvsp.FontSize
   tblBorder = mvsp.TableBorder
   If pPrintDate = "" Then pPrintDate = GetServerUserDate(True)
   
   If pPrintBudgetTypeOnTopLeft Then
      sCaption1 = modUtil.GetBudgetEquiptTypeDesc(gCurrBudgetEquipType) & "|" & pCenterLine1 & "|" & mvsp.newlineSymbol
   Else
      sCaption1 = "|" & pCenterLine1 & "|" & mvsp.newlineSymbol
   End If
   
   If pCenterLine2 <> "" Then
      sCaption2 = "|" & pCenterLine2 & "|" & IIf(bPrintDate, "วันที่พิมพ์ : " & pPrintDate & "|", "|")
      sCaption3 = "|" & condition & "|"
   Else
      sCaption2 = condition & "|" & IIf(bPrintDate, "วันที่พิมพ์ : " & pPrintDate & "|", "||")
   End If

   With mvsp

      .FontName = G_FONTNAMETOP
      .TableBorder = tbNone
      .TextAlign = taCenterTop
      If bStartOnTop Then
         .currentX = .MarginLeft       'กำหนดจุดเริ่มต้นของ x
         .currentY = .MarginTop       'กำหนดจุดเริ่มต้นของ y
      End If
      .FontSize = pHeaderSize
      .FontBold = True And bFontBold
      .StartTable
      Call .AddTable(fmtHeader1, "", sCaption1, pCol(), , , , , False)
      Call .TableCell(False, tcFontBold, 1, 1)
      Call .TableCell(pHeaderSize, tcFontSize, 1, 1)
      Call .TableCell(taLeftBottom, tcColAlign, 1, 1)
      Call .TableCell(taCenterBottom, tcColAlign, 1, 2)
      Call .TableCell(G_FONTSIZETOP, tcFontSize, 1, 2)
      .EndTable

      .FontBold = False
      If pCenterLine2 <> "" Then
         .StartTable
         Call .AddTable(fmtHeader2, "", sCaption2, pCol(), , , , , True)
         Call .TableCell(True, tcFontBold, 1, 2)
         Call .TableCell(pHeaderSize, tcFontSize, 1, 2)
         Call .TableCell(False, tcFontBold, 1, 3)
         Call .TableCell(G_FONTSIZEPAGEDATE, tcFontSize, 1, 3)
         Call .TableCell(taRightBottom, tcColAlign, 1, 3)
         Call .TableCell(taCenterBottom, tcColAlign, 1, 2)
         .EndTable
         .FontSize = G_FONTSIZEPAGEDATE
         .StartTable
         Call .AddTable("<0|<100|0" & mvsp.newlineSymbol, "", sCaption3, pCol(), , , , , True)
         Call .TableCell(False, tcFontBold, 1, 2)
         Call .TableCell(taLeftBottom, tcColAlign, 1, 2)
         .EndTable
         .FontSize = pHeaderSize
      Else
         .FontSize = G_FONTSIZEPAGEDATE
         .StartTable
         Call .AddTable(fmtCondition, "", sCaption2, pCol(), , , , , True)
         .EndTable
      End If
   End With

   mvsp.FontBold = blnFBold
   mvsp.FontSize = lngFSize
   mvsp.TableBorder = tblBorder

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeaderGlobal")
   Err.Raise gErrhandler.LastErrNo, "PrintHeaderGlobal", gErrhandler.LastErrMsg
End Sub

Public Sub PrintReportHeader(mvsp As SVSP, _
   pCenterLine1 As String, Optional pCenterLine2 As String, Optional pCenterLine3 As String, _
   Optional pHeaderSize1 As Long = G_FONTSIZETOP, _
   Optional pHeaderSize2 As Long = 0, _
   Optional pHeaderSize3 As Long = 0, _
   Optional ByVal fmtHeader1 As String = C_REPORT_HEADER_FORMAT_LINE1, _
   Optional ByVal fmtHeader2 As String = C_REPORT_HEADER_FORMAT_LINE2, _
   Optional ByVal fmtHeader3 As String = C_REPORT_HEADER_FORMAT_LINE3, _
   Optional ByVal pPrintBudgetTypeOnTopLeft As Boolean = False, Optional bStartOnTop As Boolean = True, Optional ByVal bPrintDate As Boolean = True, Optional ByVal bFontBold As Boolean = True)
   
   On Error GoTo ErrHandle

   Dim sPrintDate As String
   Dim blnPrintFlag As Boolean
   Dim blnFBold As Boolean
   Dim lngFSize As Long
   Dim tblBorder As TableBorderSettings
   Dim sCaption1 As String, sCaption2 As String, sCaption3 As String
   Dim sHeader As String
   Dim StartCurX As Long
   Dim StartCurY As Long
   Dim curX As Long
   Dim curY As Long
   Dim pCol() As Long

   If (InStrRev(fmtHeader1, ";") = Len(fmtHeader1)) Then
      fmtHeader1 = left$(fmtHeader1, Len(fmtHeader1) - 1) & mvsp.newlineSymbol
   End If
   If (InStrRev(fmtHeader2, ";") = Len(fmtHeader2)) Then
      fmtHeader2 = left$(fmtHeader2, Len(fmtHeader2) - 1) & mvsp.newlineSymbol
   End If
   If (InStrRev(fmtHeader3, ";") = Len(fmtHeader3)) Then
      fmtHeader3 = left$(fmtHeader3, Len(fmtHeader3) - 1) & mvsp.newlineSymbol
   End If
   
   blnFBold = mvsp.FontBold And bFontBold
   lngFSize = mvsp.FontSize
   tblBorder = mvsp.TableBorder
   sPrintDate = GetServerUserDate(True)
   
   If pHeaderSize2 = 0 Then pHeaderSize2 = pHeaderSize1
   If pHeaderSize3 = 0 Then pHeaderSize3 = pHeaderSize1
   
   If pPrintBudgetTypeOnTopLeft Then
      sCaption1 = modUtil.GetBudgetEquiptTypeDesc(gCurrBudgetEquipType) & "|" & pCenterLine1 & "|" & mvsp.newlineSymbol
   Else
      sCaption1 = "|" & pCenterLine1 & "|" & mvsp.newlineSymbol
   End If
   
   If pCenterLine2 <> "" Then
      sCaption2 = "|" & pCenterLine2 & "|" & IIf(bPrintDate, "วันที่พิมพ์ : " & sPrintDate & "|", "|")
      blnPrintFlag = True
   End If
  
   If pCenterLine3 <> "" Then
      sCaption3 = "|" & pCenterLine3 & "|" & IIf(blnPrintFlag = False, IIf(bPrintDate, "วันที่พิมพ์ : " & sPrintDate & "|", "|"), "")
      blnPrintFlag = True
   End If
  
   If blnPrintFlag = False And pCenterLine2 = "" Then
      sCaption2 = "|" & "" & "|" & IIf(bPrintDate, "วันที่พิมพ์ : " & sPrintDate & "|", "|")
      pCenterLine2 = sCaption2
      blnPrintFlag = True
   End If
  
   With mvsp

      .FontName = G_FONTNAMETOP
      .TableBorder = tbNone
      .TextAlign = taCenterTop
      If bStartOnTop Then
         .currentX = .MarginLeft       'กำหนดจุดเริ่มต้นของ x
         .currentY = .MarginTop       'กำหนดจุดเริ่มต้นของ y
      End If
      .FontSize = pHeaderSize1
      .FontBold = True And bFontBold
      
      'Header1
      .StartTable
      Call .AddTable(fmtHeader1, "", sCaption1, pCol(), , , , , False)
      Call .TableCell(False, tcFontBold, 1, 1)
      Call .TableCell(G_FONTSIZETOP, tcFontSize, 1, 1)
      Call .TableCell(taLeftBottom, tcColAlign, 1, 1)
      Call .TableCell(True, tcFontBold, 1, 2)
      Call .TableCell(pHeaderSize1, tcFontSize, 1, 2)
      Call .TableCell(taCenterBottom, tcColAlign, 1, 2)
      .EndTable
      
      'Header2
      If pCenterLine2 <> "" Then
         .StartTable
         Call .AddTable(fmtHeader2, "", sCaption2, pCol(), , , , , True)
         Call .TableCell(True, tcFontBold, 1, 2)
         Call .TableCell(pHeaderSize2, tcFontSize, 1, 2)
         Call .TableCell(taCenterBottom, tcColAlign, 1, 2)
                  
         Call .TableCell(False, tcFontBold, 1, 3)
         Call .TableCell(G_FONTSIZEPAGEDATE, tcFontSize, 1, 3)
         Call .TableCell(taRightMiddle, tcColAlign, 1, 3)

         .EndTable
      End If
      
      'Header3
      If pCenterLine3 <> "" Then
         .StartTable
         Call .AddTable(fmtHeader3, "", sCaption3, pCol(), , , , , True)
         Call .TableCell(True, tcFontBold, 1, 2)
         Call .TableCell(pHeaderSize3, tcFontSize, 1, 2)
         Call .TableCell(taCenterBottom, tcColAlign, 1, 2)
                  
         Call .TableCell(False, tcFontBold, 1, 3)
         Call .TableCell(G_FONTSIZEPAGEDATE, tcFontSize, 1, 3)
         Call .TableCell(taRightMiddle, tcColAlign, 1, 3)

         .EndTable
      End If
   End With

   mvsp.FontBold = blnFBold
   mvsp.FontSize = lngFSize
   mvsp.TableBorder = tblBorder

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeaderGlobal")
   Err.Raise gErrhandler.LastErrNo, "PrintHeaderGlobal", gErrhandler.LastErrMsg
End Sub

Public Sub PrintFooterGlobal(mvsp As SVSP, SCREEN_ID As String)
   Dim yy As String
   Dim XX As String
   Dim blnFBold As Boolean
   Dim lngFSize As Long
   Dim tblBorder As TableBorderSettings

   With mvsp
   
      lngFSize = .FontSize
      blnFBold = .FontBold
      tblBorder = .TableBorder
   
      .FontName = G_FONTNAMEBOTTOM
      .FontSize = G_FONTSIZEBOTTOM
      .FontBold = G_FONTBOLDBOTTOM
   
      yy = mvsp.currentY
      XX = mvsp.currentX
      .currentX = mvsp.MarginLeft
      '      .currentY = mVSP.PageHeight - (mVSP.MarginBottom + 400) 'Comment 26/5/2004
      .currentY = mvsp.PageHeight - (mvsp.MarginBottom - 100) 'Add 26/5/2004
      .DrawLine mvsp.MarginLeft, mvsp.currentY, mvsp.PageWidth - mvsp.MarginRight, mvsp.currentY
      .TextAlign = taLeftMiddle
      .Text = "รหัสรายงาน : " & SCREEN_ID
      .TextAlign = taCenterMiddle
      .Text = "กรมทางหลวง"
      .TextAlign = taRightMiddle
      '.Text = "ผู้พิมพ์ : " & gUser.UserName
      .Text = "ผู้พิมพ์ : " & gUser.UserName & " (" & gUser.org_code & "-" & gUser.org_subcode & ")"
      .currentX = XX
      .currentY = yy
      
      .FontSize = lngFSize
      .FontBold = blnFBold
      .TableBorder = tblBorder
      
   End With
End Sub

Public Sub DrawHeaderFooter(VSP1 As SVSP, pReportCode As String, pREPORT_NAME As String, pReportNameLine2 As String, printDate As String, Optional HeaderSize As Long = 12)
   Call PrintHeaderReportGlobal(VSP1, pREPORT_NAME, pReportNameLine2, VSP1.CurrentPage, printDate, HeaderSize)
   Call PrintFooterGlobal(VSP1, pReportCode)
End Sub

Public Function SEC_GetPermission(ByVal pObjectCode As String, ByRef aPermission() As Type_Permission) As Boolean
   On Error GoTo ErrHandle
   
   Dim i As Long
   Dim lngRow As Long
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRecordCount As Long
   Dim pCode As Long
   Dim pMsg As String
   Dim pMsgThai As String
   
   SEC_GetPermission = False
   If gUser.UserID = "" Then
      GoTo BEFORE_EXIT
   End If
   strServiceName = "SEC_GetPermission"
   
   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "USER_ID", gUser.UserID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "APP_ID", APP_ID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "APP_CODE", APP_CODE) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "OBJ_CODE", pObjectCode) Then
      GoTo BEFORE_EXIT
   End If

   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT) Then
      GoTo BEFORE_EXIT
   End If

   '----------------------------------------------------------
   pCode = val(gSaSc.SASDGetValue(lngSout, "RET_CODE"))
   pMsg = gSaSc.SASDGetValue(lngSout, "RET_MSG")
   pMsgThai = gSaSc.SASDGetValue(lngSout, "RET_MSG_TH")

   If pCode <> 0 Then
      gDetail = pMsg
      If Len(pMsgThai) > 0 Then
         MsgBox pMsgThai, vbExclamation
      Else
         MsgBox "ไม่สามารถกำหนดสิทธิการใช้งานได้", vbExclamation
      End If
      GoTo BEFORE_EXIT
   End If
   '----------------------------------------------------------
   
   lngRecordCount = val(gSaSc.SASDGetValue(lngSout, "RECORD_COUNT"))
   If lngRecordCount = 0 Then
      SEC_GetPermission = False
      GoTo BEFORE_EXIT
   End If
   
   ReDim aPermission(lngRecordCount) As Type_Permission
   
   For i = 1 To lngRecordCount
      lngRow = i - 1
      aPermission(i).ObjectId = SASDGetValue_Array(gSaSc, lngSout, "SERVICE_ID", lngRow)
      aPermission(i).ObjectCode = SASDGetValue_Array(gSaSc, lngSout, "SERVICE_CODE", lngRow)
      aPermission(i).status = SASDGetValue_Array(gSaSc, lngSout, "STATUS", lngRow)
   Next i
   
   SEC_GetPermission = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SEC_GetPermission")
   Err.Raise gErrhandler.LastErrNo, "SEC_GetPermission", gErrhandler.LastErrMsg
End Function

Public Function GetRowGroup(GridRow As Long, ByRef startRow As Long, ByRef endRow As Long)
   On Error GoTo ErrHandle

   If GridRow Mod RENT_TYPE_NUM <> 0 Then
      endRow = (Fix(GridRow / RENT_TYPE_NUM) + 1) * RENT_TYPE_NUM
   Else
      endRow = (Fix(GridRow / RENT_TYPE_NUM)) * RENT_TYPE_NUM
   End If
   startRow = (endRow - RENT_TYPE_NUM) + 1
      
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetRowGroup")
   Err.Raise gErrhandler.LastErrNo, "GetRowGroup", gErrhandler.LastErrMsg
End Function

Public Function SetTagPermission(pForm As Form, Optional ByVal pTagForm As String, Optional ByVal pSetDisabled As Boolean = True) As Boolean
   On Error GoTo ErrHandle

   Dim i As Long
   Dim ctl As control
   Dim strTag As String
   Dim blnErr As Boolean
   Dim aPermission() As Type_Permission
   Dim haveObjCode As Boolean
   Dim isEnabled As Boolean
   
   SetTagPermission = False

   If Not CHECK_PERMISSION Then
      SetTagPermission = True
      GoTo BEFORE_EXIT
   End If

   If Len(pTagForm) = 0 Then
      pTagForm = pForm.tag
   End If

   If Len(pTagForm) = 0 Then
      SetTagPermission = True
      GoTo BEFORE_EXIT
   End If

   blnErr = False
   If Not SEC_GetPermission(pTagForm, aPermission) Then
      blnErr = True
   End If
   
   For Each ctl In pForm.Controls
      If (TypeOf ctl Is CommandButton Or TypeOf ctl Is OptionButton) And Len(ctl.tag) > 0 Then
         strTag = ctl.tag
         If blnErr Then  'Cannot get permission
            ctl.tag = gPERMISSION_DISABLED
            ctl.enabled = False
         Else
            haveObjCode = False
            isEnabled = False
            For i = 1 To UBound(aPermission) 'Find that Ctrl have permission ?
               If strTag = aPermission(i).ObjectCode Then
                  haveObjCode = True
                  ctl.tag = aPermission(i).status
                  If aPermission(i).status = gPERMISSION_ENABLED Then
                     isEnabled = True
                  End If
                  If pSetDisabled And aPermission(i).status = gPERMISSION_DISABLED Then
                     ctl.enabled = False
                  End If
                  Exit For
               End If
            Next i
            If Not haveObjCode And ctl.tag <> gPERMISSION_ENABLED And ctl.tag <> gPERMISSION_DISABLED Then
               ctl.tag = gPERMISSION_DISABLED
               ctl.enabled = False
            End If
            If ctl.tag = gPERMISSION_DISABLED And isEnabled Then
               ctl.tag = gPERMISSION_ENABLED
            End If
         End If
         
      End If
   Next ctl
   
   SetTagPermission = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTagPermission")
   Err.Raise gErrhandler.LastErrNo, "SetTagPermission", gErrhandler.LastErrMsg
End Function

Public Sub SetCommandPermission(pForm As Form)
   On Error GoTo ErrHandle

   Dim ctl As control

   For Each ctl In pForm.Controls
      If TypeOf ctl Is CommandButton Then
         ctl.enabled = cBoolTag(ctl.tag)
      End If
   Next ctl
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetCommandPermission")
   Err.Raise gErrhandler.LastErrNo, "SetCommandPermission", gErrhandler.LastErrMsg
End Sub

'Be Careful >> cBoolTag("False") = True
Public Function cBoolTag(pTag As String) As Boolean
   On Error GoTo ErrHandle

   cBoolTag = False
   
   If left$(pTag, 1) = gPERMISSION_DISABLED Then
      GoTo BEFORE_EXIT
   End If
   
   cBoolTag = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cBoolTag")
   Err.Raise gErrhandler.LastErrNo, "cBoolTag", gErrhandler.LastErrMsg
End Function

Public Sub ShowMsgOverLimitRows(ByRef mSaSc As SASc5CLI.SASc_5, ByVal Rowcount As Long)
   On Error GoTo ErrHandle

   Call GetResMsg(0, GetMsg(Over_Limit_Data_Return, "[" & Rowcount & " Records]" & vbNewLine), , vbInformation, MSG_TITLE_INFORMATION)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowMsgOverLimitRows")
   Err.Raise gErrhandler.LastErrNo, "ShowMsgOverLimitRows", gErrhandler.LastErrMsg
End Sub

Public Function CheckKeyPress_Permission(ByVal pTag As String, ByRef pKeyAssci As Integer) As Boolean
   On Error GoTo ErrHandle

   CheckKeyPress_Permission = False

   If pKeyAssci = 13 Then

      If Not cBoolTag(pTag) Then
         pKeyAssci = 0
         MsgBox GetMsg(No_Permission, "ค้นหา"), vbExclamation, MSG_TITLE_EXCLAMATION
         GoTo BEFORE_EXIT
      End If
   
   End If
   
   CheckKeyPress_Permission = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckKeyPress_Permission")
   Err.Raise gErrhandler.LastErrNo, "CheckKeyPress_Permission", gErrhandler.LastErrMsg
End Function

Public Function CheckKeyDown_Permission(ByVal pTag As String, ByRef pKeyCode As Integer) As Boolean
   On Error GoTo ErrHandle

   CheckKeyDown_Permission = False
   
   If pKeyCode = 13 Then

      If Not cBoolTag(pTag) Then
         MsgBox GetMsg(No_Permission, "ค้นหา"), vbExclamation, MSG_TITLE_EXCLAMATION
         GoTo BEFORE_EXIT
      End If
   
   End If
   
   CheckKeyDown_Permission = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckKeyDown_Permission")
   Err.Raise gErrhandler.LastErrNo, "CheckKeyDown_Permission", gErrhandler.LastErrMsg
End Function

Public Sub SetLabelScreenName(p_lblShowScreenName As Label, p_lblOrg_Name As Label, Optional p_lblShowScreenNameShadow As Label)
   On Error GoTo ErrHandle

   Dim bln As Boolean
   Dim lngfontsize As Single

   lngfontsize = 20
   
   Do While Not bln
   
      If lngfontsize > 0 Then
         p_lblShowScreenName.FontSize = lngfontsize
      Else
         GoTo BEFORE_EXIT
      End If
      
      If p_lblOrg_Name.left + p_lblOrg_Name.Width + 40 > p_lblShowScreenName.left Then
         lngfontsize = lngfontsize - 2
      Else
         bln = True
      End If
      
   Loop

BEFORE_EXIT:
   If Not p_lblShowScreenNameShadow Is Nothing Then
      p_lblShowScreenNameShadow.Caption = p_lblShowScreenName.Caption
      p_lblShowScreenNameShadow.FontSize = p_lblShowScreenName.FontSize
      p_lblShowScreenNameShadow.left = p_lblShowScreenName.left + 30
      p_lblShowScreenNameShadow.Top = p_lblShowScreenName.Top + 30
   End If
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLabelScreenName")
   Err.Raise gErrhandler.LastErrNo, "SetLabelScreenName", gErrhandler.LastErrMsg
End Sub

Public Sub SetTreePermission(ByVal ScreenID As String, treeReport As TreeView, Optional ByVal pCurrBudgetEquipType As String)
   On Error GoTo ErrHandle

   Dim i As Long
   Dim j As Long
   Dim Permission() As Type_Permission
   
   If Not CHECK_PERMISSION Then GoTo BEFORE_EXIT
   If Len(ScreenID) = 0 Then GoTo BEFORE_EXIT
   If Len(pCurrBudgetEquipType) > 0 Then
      pCurrBudgetEquipType = "-" & pCurrBudgetEquipType
   End If

   Call SEC_GetPermission(ScreenID, Permission)

   For i = 1 To treeReport.Nodes.count
      treeReport.Nodes.Item(i).tag = gPERMISSION_DISABLED 'Error , Not found
      For j = 1 To UBound(Permission)
         If Permission(j).ObjectCode = (treeReport.Nodes.Item(i).key & pCurrBudgetEquipType) Then
            treeReport.Nodes.Item(i).tag = Permission(j).status 'Found
            Exit For
         End If
      Next j
   Next i
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTreePermission")
   Err.Raise gErrhandler.LastErrNo, "SetTreePermission", gErrhandler.LastErrMsg
End Sub

Public Function Format_DohId(ByVal pData As String, Optional ByVal isIncludeSpace As Boolean = True) As String
   On Error GoTo ErrHandle

   If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then  'ในเงินทุน
      If pData <> "" Then
         If isIncludeSpace Then
            '"##-#####-####-##-#"
            Format_DohId = Mid(pData, 1, 2) & "-" & Mid(pData, 3, 5) & "-" & Mid(pData, 8, 4) & "-" & Mid(pData, 12, 2) & "-" & Mid(pData, 14, 1)
         Else
            Format_DohId = Replace(pData, "-", "")
         End If
      Else
         Format_DohId = gConstMachineFormat9
      End If
   ElseIf gCurrBudgetEquipType = gBudgetEquipType.Gov_Code Then 'นอกเงินทุน
      If pData <> "" Then
         If isIncludeSpace Then
            '"##-#####-####-##"
            Format_DohId = Mid(pData, 1, 2) & "-" & Mid(pData, 3, 5) & "-" & Mid(pData, 8, 4) & "-" & Mid(pData, 12, 2)
         Else
            Format_DohId = Replace(pData, "-", "")
         End If
      Else
         Format_DohId = gConstMachineFormat8
      End If

   Else                                                        ' report
      If pData <> "" Then
         If Len(pData) = 14 Then
            '"##-#####-####-##-#"
            Format_DohId = Mid(pData, 1, 2) & "-" & Mid(pData, 3, 5) & "-" & Mid(pData, 8, 4) & "-" & Mid(pData, 12, 2) & "-" & Mid(pData, 14, 1)
         Else   ' 13
            '"##-#####-####-##
            Format_DohId = Mid(pData, 1, 2) & "-" & Mid(pData, 3, 5) & "-" & Mid(pData, 8, 4) & "-" & Mid(pData, 12, 2) '& "-" & Mid(pData, 14, 1)
         End If
      End If

   End If

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Format_DohId")
   Err.Raise gErrhandler.LastErrNo, "Format_DohId", gErrhandler.LastErrMsg
End Function

Public Sub CheckNewPageOfReport(ByRef pVSP As SVSP, ByRef pCol() As Long, ByVal pformat As String, ByVal pData As String, ByVal pFooterPosition As Double)
   On Error GoTo ErrHandle

   Dim tmpFormat As String
   With pVSP
      tmpFormat = VSP_CalTable(pformat, .PageWidth - .MarginLeft - .MarginRight, pCol, pVSP.newlineSymbol)
      .CalcTable = tmpFormat & pData
      If .currentY + .TextHei > pFooterPosition Then
         Call .NewPage
      End If
   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckNewPageOfReport")
   Err.Raise gErrhandler.LastErrNo, "CheckNewPageOfReport", gErrhandler.LastErrMsg
End Sub

Public Function Check_PathFile(ByVal mstrFileName As String) As Boolean
   On Error GoTo ErrHandle

   Dim pPath() As String
   Dim i As Long
   Dim path As String
   
   Check_PathFile = False
   If Len(Trim$(mstrFileName)) = 0 Then
      Call MsgBox("กรุณาเลือกหรือสร้างชื่อ File ที่จะบันทึก", vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   
   pPath = Split(mstrFileName, "\")
   If UBound(pPath()) > 1 Then
      path = pPath(0)
      For i = 1 To UBound(pPath) - 1 'ไม่รวมพวก C:\ และไม่นับชื่อไฟล์
         path = path & "\" & pPath(i)
         If Len(Dir$(path, vbDirectory)) = 0 Then
            Call MkDir(path)
         End If
      Next i
   Else
      Call MsgBox("ที่อยู่ File ไม่ถูกต้อง", vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
  
   Check_PathFile = True

BEFORE_EXIT:

   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Check_PathFile")
   Err.Raise gErrhandler.LastErrNo, "Check_PathFile", gErrhandler.LastErrMsg
End Function

Public Sub DebugPrint(ByVal pMsg As String)
   'On Error Resume Next
   '   Dim lngFile As Long
   '   Dim pFileName As String
   '   pFileName = "C:\EMS_Unload.txt"
   '   lngFile = FreeFile
   '   Open pFileName For Append As #lngFile
   '      Print #lngFile, APP_CODE & ": " & pMsg
   '   Close #lngFile
End Sub

Public Function ConvertNumbertoText(numIndex As Integer, numIndex1 As Integer, numIndex2 As Integer, nFlag As Integer) As String
   On Error GoTo ErrHandle

   ConvertNumbertoText = ""
   Select Case nFlag
      Case 0
         Select Case numIndex
            Case 0
               ConvertNumbertoText = "ศูนย์"
            Case 1
               ConvertNumbertoText = "หนึ่ง"
            Case 2
               ConvertNumbertoText = "สอง"
            Case 3
               ConvertNumbertoText = "สาม"
            Case 4
               ConvertNumbertoText = "สี่"
            Case 5
               ConvertNumbertoText = "ห้า"
            Case 6
               ConvertNumbertoText = "หก"
            Case 7
               ConvertNumbertoText = "เจ็ด"
            Case 8
               ConvertNumbertoText = "แปด"
            Case 9
               ConvertNumbertoText = "เก้า"
         End Select

      Case 1
         Select Case numIndex1
            Case 1
               ConvertNumbertoText = "สิบ"
            Case 2
               ConvertNumbertoText = "ร้อย"
            Case 3
               ConvertNumbertoText = "พัน"
            Case 4
               ConvertNumbertoText = "หมื่น"
            Case 5
               ConvertNumbertoText = "แสน"
            Case 6
               ConvertNumbertoText = "ล้าน"
         End Select

      Case 2
         Select Case numIndex2
            Case 1
               ConvertNumbertoText = "สิบ"
            Case 2
               ConvertNumbertoText = "ยี่สิบ"
            Case 3
               ConvertNumbertoText = "สามสิบ"
            Case 4
               ConvertNumbertoText = "สี่สิบ"
            Case 5
               ConvertNumbertoText = "ห้าสิบ"
            Case 6
               ConvertNumbertoText = "หกสิบ"
            Case 7
               ConvertNumbertoText = "เจ็ดสิบ"
            Case 8
               ConvertNumbertoText = "แปดสิบ"
            Case 9
               ConvertNumbertoText = "เก้าสิบ"
         End Select

   End Select

   Exit Function

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ConvertNumbertoText")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Public Function ConvertNumtoString(TNum As Double) As String
   On Error GoTo ErrHandle

   Dim tempString As String
   Dim Numstring As String
   Dim SavePoint As String
   Dim MaxLen As Integer
   Dim MaxRem As Integer
   Dim MaxMain As Integer
   Dim i As Integer
   Dim ret As Integer
  
   If CStr(TNum) = "" Then
      'ret = MsgBox(gErrMsgs.GetMsg(1), vbOKOnly)
      'MsgBox "ไม่ได้ทำการใส่ข้อมูล"
      ConvertNumtoString = ""
      Exit Function
   End If
   tempString = CStr(TNum)
   MaxLen = Len(tempString)
   MaxRem = 0
   MaxMain = 0
   SavePoint = ""
   If TNum = 0 Then
      ConvertNumtoString = "ศูนย์"
      Exit Function
   End If
   For i = 0 To MaxLen - 1
      If Mid(tempString, i + 1, 1) <> "." And SavePoint = "" Then
         MaxMain = MaxMain + 1
      Else
         If Mid(tempString, i + 1, 1) = "." Then
            SavePoint = "."
            i = i + 1
         End If
         MaxRem = MaxRem + 1
      End If
   Next i
   If MaxMain > 13 Then
      'MsgBox "การนำค่าข้อมูลเกิน 12 หลัก "
      ret = MsgBox("ไม่สามารถพิมพ์จำนวนเงินได้(ค่าเกิน 12 หลัก) ", vbOKOnly, vbExclamation, MSG_TITLE_EXCLAMATION)
      ConvertNumtoString = ""
      Exit Function
   End If
   Numstring = ""
   SavePoint = ""
   For i = 0 To MaxMain
      If MaxMain - i < 7 Then
         If Mid(tempString, i + 1, 1) <> "." And SavePoint = "" Then
            If (MaxMain - i) <> 2 And val(Mid(tempString, i + 1, 1)) <> 0 Then
               If ((i = MaxMain - 1) And Mid(tempString, i + 1, 1) = 1) Then
                  If i = 0 Then
                     Numstring = Numstring & "หนึ่ง"
                  Else
                     Numstring = Numstring & "เอ็ด"
                  End If
               Else
                  Numstring = Numstring & ConvertNumbertoText(CInt(Mid(tempString, i + 1, 1)), 0, 0, 0)
               End If
               Numstring = Numstring & ConvertNumbertoText(0, CInt(MaxMain) - 1 - i, 0, 1)
            Else
               Numstring = Numstring & ConvertNumbertoText(0, 0, val(Mid(tempString, i + 1, 1)), 2)
            End If
         Else
            If Mid(tempString, i + 1, 1) = "." Then
               If Numstring <> "" Then
                  Numstring = Numstring & "จุด"
               End If
               SavePoint = "."
               i = i + 1
            End If
         End If
      Else
         If (MaxMain - i) <> 8 And val(Mid(tempString, i + 1, 1)) <> 0 Then
            If (i = MaxMain - 7) And Mid(tempString, i + 1, 1) = 1 Then
               If i = 0 Then
                  Numstring = Numstring & "หนึ่ง"
               Else
                  Numstring = Numstring & "เอ็ด"
               End If
            Else
               Numstring = Numstring & ConvertNumbertoText(CInt(Mid(tempString, i + 1, 1)), 0, 0, 0)
            End If
            Numstring = Numstring & ConvertNumbertoText(0, CInt(MaxMain) - 7 - i, 0, 1)
         Else
            Numstring = Numstring & ConvertNumbertoText(0, 0, val(Mid(tempString, i + 1, 1)), 2)
         End If
         If (i = MaxMain - 7) Then
            Numstring = Numstring & "ล้าน"
         End If
      End If
   Next i
   SavePoint = ""
   For i = MaxMain + 1 To MaxLen - 1
      If (CInt(MaxLen) - i) <> 2 And Mid(tempString, i + 1, 1) <> 0 Then
         If (i = MaxLen - 1) And Mid(tempString, i + 1, 1) = 1 And (MaxLen - (MaxMain + 1)) <> 1 Then
            Numstring = Numstring & "หนึ่ง"
         Else
            Numstring = Numstring & ConvertNumbertoText(CInt(Mid(tempString, i + 1, 1)), 0, 0, 0)
         End If
      Else
         Numstring = Numstring & ConvertNumbertoText(CInt(Mid(tempString, i + 1, 1)), 0, 0, 0)
      End If
   Next i
   If MaxRem <> 0 Then
      ConvertNumtoString = Numstring
   Else
      Numstring = Numstring
      ConvertNumtoString = Numstring
   End If
   Exit Function

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ConvertNumtoString")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

'kam add 21/6/2547
Public Function ConvertBathtoString(TNum As Double) As String
   Dim tempString As String
   Dim Bathstring As String
   Dim SavePoint As String
   Dim MaxLen As Integer
   Dim MaxRem As Integer
   Dim MaxMain As Integer
   Dim i As Integer
  
   If CStr(TNum) = "" Then
      MsgBox "ไม่ได้ทำการใส่ข้อมูล"
      ConvertBathtoString = ""
      Exit Function
   End If
   tempString = CStr(TNum)
   MaxLen = Len(tempString)
   MaxRem = 0
   MaxMain = 0
   SavePoint = ""
   If TNum = 0 Then
      ConvertBathtoString = "ศูนย์ บาทถ้วน"
      Exit Function
   End If
   For i = 0 To MaxLen - 1
      If Mid(tempString, i + 1, 1) <> "." And SavePoint = "" Then
         MaxMain = MaxMain + 1
      Else
         If Mid(tempString, i + 1, 1) = "." Then
            SavePoint = "."
            i = i + 1
         End If
         MaxRem = MaxRem + 1
      End If
   Next i
   If MaxMain > 13 Then
      MsgBox "การนำค่าข้อมูลเกิน 12 หลัก "
      ConvertBathtoString = ""
      Exit Function
   End If
   Bathstring = ""
   SavePoint = ""
   For i = 0 To MaxMain
      If MaxMain - i < 7 Then
         If Mid(tempString, i + 1, 1) <> "." And SavePoint = "" Then
            If (MaxMain - i) <> 2 And val(Mid(tempString, i + 1, 1)) <> 0 Then
               If ((i = MaxMain - 1) And Mid(tempString, i + 1, 1) = 1) Then
                  If MaxMain = 1 Then
                     Bathstring = Bathstring & "หนึ่ง"
                  Else
                     Bathstring = Bathstring & "เอ็ด"
                  End If
               Else
                  Bathstring = Bathstring & ConvertNumbertoText(CInt(Mid(tempString, i + 1, 1)), 0, 0, 0)
               End If
               Bathstring = Bathstring & ConvertNumbertoText(0, CInt(MaxMain) - 1 - i, 0, 1)
            Else
               Bathstring = Bathstring & ConvertNumbertoText(0, 0, val(Mid(tempString, i + 1, 1)), 2)
            End If
         Else
            If Mid(tempString, i + 1, 1) = "." Then
               If Bathstring <> "" Then
                  Bathstring = Bathstring & "บาท"
               End If
               SavePoint = "."
               i = i + 1
            End If
         End If
      Else
         If (MaxMain - i) <> 8 And val(Mid(tempString, i + 1, 1)) <> 0 Then
            If (i = MaxMain - 7) And Mid(tempString, i + 1, 1) = 1 Then
               If MaxMain = 7 Then
                  Bathstring = Bathstring & "หนึ่ง"
               Else
                  Bathstring = Bathstring & "เอ็ด"
               End If
            Else
               Bathstring = Bathstring & ConvertNumbertoText(CInt(Mid(tempString, i + 1, 1)), 0, 0, 0)
            End If
            Bathstring = Bathstring & ConvertNumbertoText(0, CInt(MaxMain) - 7 - i, 0, 1)
         Else
            Bathstring = Bathstring & ConvertNumbertoText(0, 0, val(Mid(tempString, i + 1, 1)), 2)
         End If
         If (i = MaxMain - 7) Then
            Bathstring = Bathstring & "ล้าน"
         End If
      End If
   Next i
   SavePoint = ""
   For i = MaxMain + 1 To MaxLen - 1
      If (CInt(MaxLen) - i) <> 2 And Mid(tempString, i + 1, 1) <> 0 Then
         If (i = MaxLen - 1) And Mid(tempString, i + 1, 1) = 1 And (MaxLen - (MaxMain + 1)) <> 1 Then
            If Mid(tempString, i, 1) = "0" Then
               Bathstring = Bathstring & "หนึ่ง"
            Else
               Bathstring = Bathstring & "เอ็ด"
            End If
         Else
            If MaxLen - (MaxMain + 1) = 1 Then
               Bathstring = Bathstring & ConvertNumbertoText(0, 0, CInt(Mid(tempString, i + 1, 1)), 2)
            Else
               Bathstring = Bathstring & ConvertNumbertoText(CInt(Mid(tempString, i + 1, 1)), 0, 0, 0)
            End If
         End If
         Bathstring = Bathstring & ConvertNumbertoText(0, CInt(MaxLen) - i - 1, 0, 1)
      Else
         Bathstring = Bathstring & ConvertNumbertoText(0, 0, CInt(Mid(tempString, i + 1, 1)), 2)
      End If
   Next i
   If MaxRem <> 0 Then
      ConvertBathtoString = Bathstring & "สตางค์"
   Else
      Bathstring = Bathstring & "บาทถ้วน"
      ConvertBathtoString = Bathstring
   End If
End Function

Public Sub PictureDrawTopCenter(ByVal vsp As SVSP, ByVal pic As IPictureDisp, ByVal pStartYofBorder As Variant, ByVal pStartXofBorder As Variant, ByVal pPicHeight As Variant, ByVal pPicWidth As Variant, ByVal pBorderHeight As Variant, ByVal pBorderWidth As Variant)
   On Error GoTo ErrHandle

   Dim HalfWidthPic As Double
   Dim HalfWidthBorder As Double

   Dim startXofPic As Double
   Dim startYofPic As Double

   With vsp
      HalfWidthPic = pPicWidth / 2
      HalfWidthBorder = pBorderWidth / 2
   
      startXofPic = (HalfWidthBorder - HalfWidthPic) + pStartXofBorder

      Call .DrawPicture(pic, startXofPic, startYofPic, pPicWidth, pPicHeight)
   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PictureDrawCenter")
   Err.Raise gErrhandler.LastErrNo, "PictureDrawCenter", gErrhandler.LastErrMsg
End Sub

Public Sub PictureDrawCenter(ByVal vsp As SVSP, ByVal pic As IPictureDisp, ByVal pStartYofBorder As Variant, ByVal pStartXofBorder As Variant, ByVal pPicHeight As Variant, ByVal pPicWidth As Variant, ByVal pBorderHeight As Variant, ByVal pBorderWidth As Variant)
   On Error GoTo ErrHandle

   Dim HalfHeightPic As Double
   Dim HalfWidthPic As Double
   Dim HalfHeightBorder As Double
   Dim HalfWidthBorder As Double

   Dim startXofPic As Double
   Dim startYofPic As Double

   With vsp

      HalfHeightPic = pPicHeight / 2
      HalfWidthPic = pPicWidth / 2
      HalfHeightBorder = pBorderHeight / 2
      HalfWidthBorder = pBorderWidth / 2
   
      startYofPic = (HalfHeightBorder - HalfHeightPic) + pStartYofBorder
      startXofPic = (HalfWidthBorder - HalfWidthPic) + pStartXofBorder

      Call .DrawPicture(pic, startXofPic, startYofPic, pPicWidth, pPicHeight)
   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PictureDrawCenter")
   Err.Raise gErrhandler.LastErrNo, "PictureDrawCenter", gErrhandler.LastErrMsg
End Sub

Public Sub PictureResize(ByVal pInOriginalPicHeight As Variant, ByVal pInOriginalPicWidth As Variant, ByVal pInBorderHeight As Variant, ByVal pInBorderWidth As Variant, ByRef pOutPicHeight As Variant, ByRef pOutPicWidth As Variant)
   On Error GoTo ErrHandle

   Dim ResizeHeightPercent As Double
   Dim ResizeWidthPercent As Double

   pInBorderHeight = pInBorderHeight - 100 'ลบ พื้นที่ว่าง ด้านละ 50
   pInBorderWidth = pInBorderWidth - 50 'ลบ พื้นที่ว่าง ด้านละ 25

   ResizeHeightPercent = ((pInOriginalPicHeight - pInBorderHeight) * 100) / pInOriginalPicHeight
   ResizeWidthPercent = ((pInOriginalPicWidth - pInBorderWidth) * 100) / pInOriginalPicWidth

   If ResizeHeightPercent < 0 And ResizeWidthPercent < 0 Then 'Picture small than border
      pOutPicHeight = pInOriginalPicHeight
      pOutPicWidth = pInOriginalPicWidth
      GoTo BEFORE_EXIT
   End If

   If ResizeHeightPercent >= ResizeWidthPercent Then
      pOutPicHeight = pInOriginalPicHeight - (pInOriginalPicHeight * ResizeHeightPercent) / 100
      pOutPicWidth = pInOriginalPicWidth - (pInOriginalPicWidth * ResizeHeightPercent) / 100
   Else
      pOutPicHeight = pInOriginalPicHeight - (pInOriginalPicHeight * ResizeWidthPercent) / 100
      pOutPicWidth = pInOriginalPicWidth - (pInOriginalPicWidth * ResizeWidthPercent) / 100
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ResizePicture")
   Err.Raise gErrhandler.LastErrNo, "ResizePicture", gErrhandler.LastErrMsg
End Sub

Public Sub CheckNewPageAfterAddtable(pVSP As SVSP, ByRef pLastYBeforeAddtable As Long, ByVal pCurPage As Long, ByVal pLastYofHeader As Long)
   On Error GoTo ErrHandle

   If pCurPage <> pVSP.CurrentPage Then 'New page
      pLastYBeforeAddtable = pLastYofHeader
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckNewPageAfterAddtable")
   Err.Raise gErrhandler.LastErrNo, "CheckNewPageAfterAddtable", gErrhandler.LastErrMsg
End Sub

Public Function FormatFullName(pTitle As String, pFName As String, pLName As String) As String
   On Error GoTo ErrHandle

   FormatFullName = pTitle & pFName & Space(1) & pLName

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FormatFullName")
   Err.Raise gErrhandler.LastErrNo, "FormatFullName", gErrhandler.LastErrMsg
End Function

Public Function FormatCardId(pCardID As String, Optional CheckFormat As Boolean = True) As String
   On Error GoTo ErrHandle
   
   Dim strTmp As String
   
   FormatCardId = ""
   If Len(pCardID) <> 13 And CheckFormat Then
      MsgBox ("รูปแบบบัตรประชาชนไม่ถูกต้อง")
      FormatCardId = ""
      GoTo BEFORE_EXIT
   End If
   
   If Not IsNumeric(pCardID) Then
      pCardID = ""
   End If
   
   strTmp = ReplaceNull(left$(pCardID, 1), 1, "_") & "-"
   strTmp = strTmp & ReplaceNull(Mid$(pCardID, 2, 4), 4, "_") & "-"
   strTmp = strTmp & ReplaceNull(Mid$(pCardID, 6, 5), 5, "_") & "-"
   strTmp = strTmp & ReplaceNull(Mid$(pCardID, 11, 2), 2, "_") & "-"
   strTmp = strTmp & ReplaceNull(right$(pCardID, 1), 1, "_")
   
   FormatCardId = strTmp
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FormatFullName")
   Err.Raise gErrhandler.LastErrNo, "FormatFullName", gErrhandler.LastErrMsg
End Function

Public Function ReplaceNull(pData As String, pLength As Integer, pChar As String) As String
   On Error GoTo ErrHandle
   
   Dim strTmp As String
   Dim i As Integer
   
   strTmp = pData
   For i = 0 To pLength - Len(strTmp) - 1
      strTmp = strTmp & pChar
   Next i
   
   ReplaceNull = strTmp
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ReplaceNullWithBlank")
   Err.Raise gErrhandler.LastErrNo, "ReplaceNullWithBlank", gErrhandler.LastErrMsg
End Function

Public Function GetDocStatus(pOptionCode As String, pDocStatus As String, pPartReqDesc As String, Optional pPartialFlag As Boolean = False, Optional pFlagSameOrg As Boolean = True) As String
   On Error GoTo ErrHandle

   Select Case pOptionCode
   
      Case "E"
         If Not pPartReqDesc = "" Then
            GetDocStatus = "จัดจ้าง (" & pPartReqDesc & ")"
         Else
            GetDocStatus = GetDocStatusDesc2(pDocStatus)
         End If
         
      Case "B"
         If pFlagSameOrg Then
            If pDocStatus = CONST_DOC_STATUS_OPEN Then
               GetDocStatus = GetDocStatusDesc(pDocStatus)
            ElseIf pDocStatus = CONST_DOC_STATUS_PROCUMENT Then
               If pPartialFlag Then
                  GetDocStatus = "จัดซื้อ (" & pPartReqDesc & ", ได้รับอะไหล่บางส่วน)"
               Else
                  GetDocStatus = "จัดซื้อ (" & pPartReqDesc & ")"
               End If
            Else
               If pPartialFlag Then
                  GetDocStatus = GetDocStatusDesc(pDocStatus) & " (ได้รับอะไหล่บางส่วน)"
               Else
                  GetDocStatus = GetDocStatusDesc(pDocStatus)
               End If
            End If
         Else
            If pDocStatus = "P" And pPartReqDesc = "" Then
               GetDocStatus = "จัดซื้อ (จัดทำ พ.20 แล้ว)"
            ElseIf pDocStatus = "P" Then
               If pPartialFlag Then
                  GetDocStatus = "จัดซื้อ (" & pPartReqDesc & ", ได้รับอะไหล่บางส่วน)"
               Else
                  GetDocStatus = "จัดซื้อ (" & pPartReqDesc & ")"
               End If
            Else
               If pPartialFlag Then
                  GetDocStatus = GetDocStatusDesc(pDocStatus) & " (ได้รับอะไหล่บางส่วน)"
               Else
                  GetDocStatus = GetDocStatusDesc(pDocStatus)
               End If
            End If
         End If
         
   End Select

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetDocStatus")
   Err.Raise gErrhandler.LastErrNo, "GetDocStatus", gErrhandler.LastErrMsg
End Function

Public Function GetDocStatusDesc(pDocStatus As String) As String
   On Error GoTo ErrHandle

   Select Case pDocStatus
      Case "O"
         GetDocStatusDesc = CONST_DOC_STATUS_O
      Case "A"
         GetDocStatusDesc = CONST_DOC_STATUS_A
      Case "P"
         GetDocStatusDesc = CONST_DOC_STATUS_P
      Case "C"
         GetDocStatusDesc = CONST_DOC_STATUS_C
      Case "X"
         GetDocStatusDesc = CONST_DOC_STATUS_X
   End Select

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetDocStatusDesc")
   Err.Raise gErrhandler.LastErrNo, "GetDocStatusDesc", gErrhandler.LastErrMsg
End Function

Public Function GetDocStatusDesc2(pDocStatus As String) As String
   On Error GoTo ErrHandle

   Select Case pDocStatus
      Case "O"
         GetDocStatusDesc2 = CONST_DOC_STATUS_O
      Case "A"
         GetDocStatusDesc2 = CONST_DOC_STATUS_A
      Case "P"
         GetDocStatusDesc2 = CONST_DOC_STATUS_P2
      Case "C"
         GetDocStatusDesc2 = CONST_DOC_STATUS_C2
   End Select

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetDocStatusDesc")
   Err.Raise gErrhandler.LastErrNo, "GetDocStatusDesc", gErrhandler.LastErrMsg
End Function

Public Sub LstEngineerComboSelect(cbs As ComboSelect)
   Dim i As Long
   Dim lRowcount  As Long
   Dim lngRow As Long
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim strServiceOption As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   Dim pData() As String
   Dim strLike As String
   Dim strCardID As String
   Dim sData As String
   Dim sRowCount As String
   Dim sRet_Msg As String
   Dim blnEOF As Boolean
   Dim temp_FIRST_NAME As String
   Dim temp_LAST_NAME As String
   Dim temp_TITLE_NAME As String
   Dim temp_ENGINEER_ID As String
   Dim temp_CARD_ID As String
   Dim temp_Status As String
   Dim out_FIRST_NAME As String
   Dim out_LAST_NAME As String
   Dim out_TITLE_NAME As String
   Dim out_ENGINEER_ID As String
   Dim out_CARD_ID As String
   Dim out_status As String
   Dim lng_FIRST_NAME As Long
   Dim lng_LAST_NAME As Long
   Dim lng_TITLE_NAME As Long
   Dim lng_ENGINEER_ID As Long
   Dim lng_CARD_ID As Long
   Dim lng_STATUS As Long
   Dim lENGINEER_ID As Long
   strServiceName = "E3_SrhEngineer"

   lngSin = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If

   strServiceOption = "1"
   If Not SASDAddVar(gSaSc, lngSin, "SERVICE_OPTION", "1") Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", gUser.Org_ID) Then
      GoTo BEFORE_EXIT
   End If

   If Not CallService(gSaSc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_Get(gSaSc, lngSout, lngRetCode, strRetMsg, False) Then
      GoTo BEFORE_EXIT
   End If
   
   sData = gSaSc.SASDGetValue(lngSout, "RET_CODE")
   sRet_Msg = gSaSc.SASDGetValue(lngSout, "RET_MSG")
   sRowCount = gSaSc.SASDGetValue(lngSout, "ROW_COUNT")
   out_FIRST_NAME = gSaSc.SASDGetValue(lngSout, "FIRSTNAME")
   out_LAST_NAME = gSaSc.SASDGetValue(lngSout, "LASTNAME")
   out_TITLE_NAME = gSaSc.SASDGetValue(lngSout, "TITLE_NAME")
   out_ENGINEER_ID = gSaSc.SASDGetValue(lngSout, "ENGINEER_ID")
   out_CARD_ID = gSaSc.SASDGetValue(lngSout, "CARD_ID")
   out_status = gSaSc.SASDGetValue(lngSout, "STATUS")
   lENGINEER_ID = val(out_ENGINEER_ID)
   lng_FIRST_NAME = 1
   lng_LAST_NAME = 1
   lng_TITLE_NAME = 1
   lng_ENGINEER_ID = 1
   lng_CARD_ID = 1
   lng_STATUS = 1
   lRowcount = val(sRowCount)

   If lRowcount > 0 Then
      For i = 0 To lRowcount - 1
         temp_FIRST_NAME = Trim$(GetParam(out_FIRST_NAME, lng_FIRST_NAME, blnEOF))
         temp_LAST_NAME = Trim$(GetParam(out_LAST_NAME, lng_LAST_NAME, blnEOF))
         temp_TITLE_NAME = Trim$(GetParam(out_TITLE_NAME, lng_TITLE_NAME, blnEOF))
         temp_ENGINEER_ID = Trim$(GetParam(out_ENGINEER_ID, lng_ENGINEER_ID, blnEOF))
         temp_CARD_ID = Trim$(GetParam(out_CARD_ID, lng_CARD_ID, blnEOF))
         temp_Status = Trim$(GetParam(out_status, lng_STATUS, blnEOF))
         lENGINEER_ID = val(temp_ENGINEER_ID)
         With cbs
            If temp_Status = "Y" Then .AddItemData temp_FIRST_NAME & " " & temp_LAST_NAME, temp_CARD_ID, , lENGINEER_ID, temp_FIRST_NAME, temp_LAST_NAME
         End With
      Next i
   End If

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Sub
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "LstOfficerComboSelect")
   Err.Raise gErrhandler.LastErrNo, "LstOfficerComboSelect", gErrhandler.LastErrMsg
End Sub

Public Sub LstOfficerComboSelect(cbs As ComboSelect, ByRef sORG_ID As String)
   On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim lngRetCode As Long
   Dim strRetMsg As String
   Dim i As Long
   Dim sServiceName As String
   Dim sData As String
   Dim sRet_Msg As String
   Dim sRowCount As String
   Dim lRowcount As Long

   Dim out_FIRST_NAME As String
   Dim out_LAST_NAME As String
   Dim out_TITLE_NAME As String
   Dim out_POSITION As String
   Dim out_CARD_ID As String
   Dim out_status As String

   Dim temp_FIRST_NAME As String
   Dim temp_LAST_NAME As String
   Dim temp_TITLE_NAME As String
   Dim temp_POSITION As String
   Dim temp_CARD_ID As String
   Dim temp_Status As String

   Dim lng_FIRST_NAME As Long
   Dim lng_LAST_NAME As Long
   Dim lng_TITLE_NAME As Long
   Dim lng_POSITION As Long
   Dim lng_CARD_ID As Long
   Dim lng_STATUS As Long

   Dim blnEOF As Boolean

   sServiceName = "E1_LstOfficer"
   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", sORG_ID) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_Get(gSaSc, lngSout, lngRetCode, strRetMsg, False) Then
      GoTo BEFORE_EXIT
   End If

   sData = gSaSc.SASDGetValue(lngSout, "RET_CODE")
   sRet_Msg = gSaSc.SASDGetValue(lngSout, "RET_MSG")
   sRowCount = gSaSc.SASDGetValue(lngSout, "ROW_COUNT")
   out_FIRST_NAME = gSaSc.SASDGetValue(lngSout, "FIRST_NAME")
   out_LAST_NAME = gSaSc.SASDGetValue(lngSout, "LAST_NAME")
   out_TITLE_NAME = gSaSc.SASDGetValue(lngSout, "TITLE_NAME")
   out_POSITION = gSaSc.SASDGetValue(lngSout, "POS_NAME")
   out_CARD_ID = gSaSc.SASDGetValue(lngSout, "CARD_ID")
   out_status = gSaSc.SASDGetValue(lngSout, "STATUS")
   lng_STATUS = 1
   lng_FIRST_NAME = 1
   lng_LAST_NAME = 1
   lng_TITLE_NAME = 1
   lng_POSITION = 1
   lng_CARD_ID = 1
   lRowcount = val(sRowCount)

   cbs.ClearItems

   If lRowcount > 0 Then
      For i = 0 To lRowcount - 1
         temp_FIRST_NAME = Trim$(GetParam(out_FIRST_NAME, lng_FIRST_NAME, blnEOF))
         temp_LAST_NAME = Trim$(GetParam(out_LAST_NAME, lng_LAST_NAME, blnEOF))
         temp_TITLE_NAME = Trim$(GetParam(out_TITLE_NAME, lng_TITLE_NAME, blnEOF))
         temp_POSITION = Trim$(GetParam(out_POSITION, lng_POSITION, blnEOF))
         temp_CARD_ID = Trim$(GetParam(out_CARD_ID, lng_CARD_ID, blnEOF))
         temp_Status = Trim$(GetParam(out_status, lng_STATUS, blnEOF))
         With cbs
            If temp_Status = "Y" Then .AddItemData FormatFullName(temp_TITLE_NAME, temp_FIRST_NAME, temp_LAST_NAME), temp_POSITION, temp_CARD_ID
         End With
      Next i
   End If

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Sub
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "LstOfficerComboSelect")
   Err.Raise gErrhandler.LastErrNo, "LstOfficerComboSelect", gErrhandler.LastErrMsg
End Sub

Public Function CheckOrgFromTo(ByVal pUserOrgFrom As String, ByVal pUserOrgTo As String, pStr1 As String, pStr2 As String) As Boolean
   On Error GoTo ErrHandle

   CheckOrgFromTo = False
   pUserOrgFrom = Replace(pUserOrgFrom, "-", "")
   pUserOrgTo = Replace(pUserOrgTo, "-", "")
   pUserOrgFrom = Replace(pUserOrgFrom, "_", "")
   pUserOrgTo = Replace(pUserOrgTo, "_", "")
   
   If Trim$(pUserOrgTo) <> "" Then
      If Trim$(pUserOrgTo) = "" Then
         Call GetResMsg(0, GetMsg(Missing_Data, pStr1), , vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
      End If
   End If
   
   If pUserOrgTo <> "" Then

      If pUserOrgFrom = "" Then
         MsgBox GetMsg(Missing_Data, pStr1), vbExclamation, MSG_TITLE_EXCLAMATION
         GoTo BEFORE_EXIT
      End If

      If pUserOrgTo < pUserOrgFrom Then
         Call GetResMsg(0, "ข้อมูล" & pStr1 & " มากกว่า " & pStr2 & " โปรดระบุใหม่", , vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
      End If
         
   End If
   
   CheckOrgFromTo = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckOrgFromTo")
   Err.Raise gErrhandler.LastErrNo, "CheckOrgFromTo", gErrhandler.LastErrMsg
End Function

Public Function CheckPartTypeFromTo(ByVal pPartTypeFrom As String, ByVal pPartTypeTo As String, pStr1 As String, pStr2 As String) As Boolean
   On Error GoTo ErrHandle

   CheckPartTypeFromTo = False

   If pPartTypeTo <> "" Then
      If pPartTypeFrom = "" Then
         MsgBox GetMsg(Missing_Data, pStr1), vbExclamation, MSG_TITLE_EXCLAMATION
         GoTo BEFORE_EXIT
      End If

      If pPartTypeTo < pPartTypeFrom Then
         Call GetResMsg(0, "ข้อมูล" & pStr1 & " มากกว่า " & pStr2 & " โปรดระบุใหม่", , vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
      End If
   End If
   
   CheckPartTypeFromTo = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckPartTypeFromTo")
   Err.Raise gErrhandler.LastErrNo, "CheckPartTypeFromTo", gErrhandler.LastErrMsg
End Function

Public Function CheckFromTo(ByVal pDataFrom As String, ByVal pDataTo As String, pCaptionFrom As String, pCaptionTo As String) As Boolean
   On Error GoTo ErrHandle

   CheckFromTo = False

   If pDataTo <> "" Then
      If pDataFrom = "" Then
         MsgBox GetMsg(Missing_Data, pCaptionFrom), vbExclamation, MSG_TITLE_EXCLAMATION
         GoTo BEFORE_EXIT
      End If

      If pDataTo < pDataFrom Then
         Call GetResMsg(0, "ข้อมูล" & pCaptionFrom & " มากกว่า " & pCaptionTo & " โปรดระบุใหม่", , vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
      End If
   End If
   
   CheckFromTo = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckFromTo")
   Err.Raise gErrhandler.LastErrNo, "CheckFromTo", gErrhandler.LastErrMsg
End Function

Public Function printNotice(ByRef dialog As CommonDialog, ByRef rtfField As RichTextBox, EMS As String) As Boolean
   On Error GoTo ErrHandle

   Dim FileName As String
   Dim tmpIndex As Integer
   Dim insStr As String
   Dim tmpstr As String
   Dim SPACIAL_CHARACTER As String
   Dim textIsNothing As Boolean
   printNotice = False
   
   FileName = rtfField.FileName
   SPACIAL_CHARACTER = "`"

   If rtfField.Text = "" Then
      textIsNothing = True
   End If
       
   dialog.CancelError = True
   dialog.Flags = cdlPDReturnDC + cdlPDNoPageNums + cdlPDAllPages + cdlPDNoSelection + cdlPDDisablePrintToFile
   On Error GoTo CancelPrint
   
   dialog.ShowPrinter
   On Error GoTo ErrHandle
   
   insStr = vbNewLine & "ชื่อระบบ : " & APP_NAME & "  วันที่พิมพ์ : " & GetServerUserDate & vbNewLine
   rtfField.SelStart = 0
   rtfField.SelRTF = insStr

   rtfField.SelStart = 0
   rtfField.SelLength = Len(insStr) - 1

   rtfField.SelBold = 0
   rtfField.SelItalic = 0
   rtfField.SelUnderline = 0
   rtfField.SelFontSize = 14
   rtfField.SelFontName = DEFAULT_FONT_NAME
   rtfField.SelColor = vbBlack
   rtfField.SelAlignment = 2

   rtfField.SelStart = 0
   rtfField.Span SPACIAL_CHARACTER, True, True
   rtfField.SelLength = rtfField.SelLength
      
   rtfField.SelPrint dialog.hdc
   
   If FileName = "" Or textIsNothing Then
      rtfField.TextRTF = ""
   End If
   
   printNotice = True

CancelPrint:
   rtfField.LoadFile (FileName)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "printNotice")
   Err.Raise gErrhandler.LastErrNo, "printNotice", gErrhandler.LastErrMsg
End Function

Public Function logOut() As Boolean
   On Error GoTo ErrHandle

   logOut = False
   
   gUserName = ""
   TerminateMain
   ModMain.logOut = True
   ModMain.Main
   
   logOut = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "logOut")
   Err.Raise gErrhandler.LastErrNo, "logOut", gErrhandler.LastErrMsg
End Function

Public Function ClearMskEd(ctrl As MaskEdBox) As String
   On Error GoTo ErrHandle

   Dim msk As String
   msk = ctrl.Mask
   msk = Replace(msk, "#", "_")
   msk = Replace(msk, "A", "_")
   ClearMskEd = msk

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearMskEd")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Public Function FormatAccChkMinus(value As Double) As String
   On Error GoTo ErrHandle
   
   If value < 0 Then
      FormatAccChkMinus = "(" & Format_Number((value * -1)) & ")"
   Else
      FormatAccChkMinus = Format_Number(value)
   End If
      
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FormatAccChkMinus")
   Err.Raise gErrhandler.LastErrNo, "FormatAccChkMinus", gErrhandler.LastErrMsg
End Function

Public Function GetDrprecRemark(dateType As String, assetFoward As Double, assetOfMonth As Double, deprecValue As Double) As String
   On Error GoTo ErrHandle
   
   If dateType = "2" Then
      If assetFoward <= 0 Then
         GetDrprecRemark = "จำหน่าย (หมดมูลค่าตั้งแต่ได้มา)"
      ElseIf deprecValue > 0 Then
         GetDrprecRemark = "จำหน่าย (ไม่หมดมู,ค่า)"
      ElseIf deprecValue <= 0 Then
         GetDrprecRemark = "จำหน่าย (หมดมูลค่า)"
      End If
   ElseIf dateType = "1" Then
      If assetFoward <= 0 And assetOfMonth <= 0 Then
         GetDrprecRemark = "รับใหม่ (หมดมูลค่าตั้งแต่ได้มา)"
      ElseIf assetFoward <= 0 And assetOfMonth > 0 Then
         GetDrprecRemark = "รับใหม่"
      End If
   ElseIf dateType = "" Then
      If deprecValue <= 0 Then GetDrprecRemark = "หมดมูลค่าตั้งแต่ได้มา"
   End If
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "getDrprecRemark")
   Err.Raise gErrhandler.LastErrNo, "getDrprecRemark", gErrhandler.LastErrMsg
End Function

Public Function GetRenterTypeCode(renterTypeDesc As String) As String
   On Error GoTo ErrHandle

   Select Case renterTypeDesc
      Case RENTER_TYPE_DESC_A: GetRenterTypeCode = RENTER_TYPE_CODE_A
      Case RENTER_TYPE_DESC_B: GetRenterTypeCode = RENTER_TYPE_CODE_B
      Case RENTER_TYPE_DESC_C: GetRenterTypeCode = RENTER_TYPE_CODE_C
      Case RENTER_TYPE_DESC_D: GetRenterTypeCode = RENTER_TYPE_CODE_D
   End Select

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetRenterTypeCode")
   Err.Raise gErrhandler.LastErrNo, "GetRenterTypeCode", gErrhandler.LastErrMsg
End Function

Public Function GetRenterTypeDesc(renterTypeCode As String) As String
   On Error GoTo ErrHandle

   Select Case renterTypeCode
      Case RENTER_TYPE_CODE_A: GetRenterTypeDesc = RENTER_TYPE_DESC_A
      Case RENTER_TYPE_CODE_B: GetRenterTypeDesc = RENTER_TYPE_DESC_B
      Case RENTER_TYPE_CODE_C: GetRenterTypeDesc = RENTER_TYPE_DESC_C
      Case RENTER_TYPE_CODE_D: GetRenterTypeDesc = RENTER_TYPE_DESC_D
   End Select

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetRenterTypeDesc")
   Err.Raise gErrhandler.LastErrNo, "GetRenterTypeDesc", gErrhandler.LastErrMsg
End Function

Public Function SASDShow_Return_Get(ByRef mSaSc As SASc5CLI.SASc_5, ByVal pSASD As Long, Optional ByRef pCode As Long, Optional ByRef pMsg As String, Optional ShowDataNotFound As Boolean = True, Optional sDetailtxt As String, Optional haveNewLineMsg As Boolean = True, Optional ByVal haveOkCancel As Boolean = False) As Boolean
   On Error GoTo ErrHandle

   Dim pMsgDetail  As String
   Dim lngRowCount As Long
   Dim i As Long
   SASDShow_Return_Get = False

   pCode = val(mSaSc.SASDGetValue(pSASD, "RET_CODE"))
   pMsg = mSaSc.SASDGetValue(pSASD, "RET_MSG")
   pMsgDetail = mSaSc.SASDGetValue(pSASD, RET_MSG_TH)
   If pCode <> 0 Then
      If pCode = RET_DATA_NOT_FOUND Then
         If ShowDataNotFound Then
            gDetail = pMsg
            If sDetailtxt = "" Then
               Call MsgBox(GetMsg(No_Data_Found, pMsgDetail), vbExclamation, MSG_TITLE_EXCLAMATION, , , haveNewLineMsg)
            Else
               Call MsgBox(GetMsg(No_Data_Found) + sDetailtxt, vbExclamation, MSG_TITLE_EXCLAMATION, , , haveNewLineMsg)
            End If
         End If
      ElseIf val(pCode) = RET_OVER_MAX_LIMIT_ROW Then  ' มีข้อมูลเกิน limit ที่ตั้งไว้
         i = InStr(1, pMsg, "Maximum Limit Rows ")
         lngRowCount = val(Mid$(pMsg, i + Len("Maximum Limit Rows ")))
         Call GetResMsg(0, GetMsg(Over_Limit_Data_Return, "[" & lngRowCount & " Records]" & vbNewLine), , vbInformation, MSG_TITLE_INFORMATION, haveNewLineMsg)
         SASDShow_Return_Get = True
         GoTo BEFORE_EXIT
      ElseIf val(pCode) = RET_ERROR_CUSTOM Then
         If Not haveOkCancel Then
            gDetail = pMsg
            Call MsgBox(pMsgDetail, vbExclamation, MSG_TITLE_EXCLAMATION, , , haveNewLineMsg)
         Else
            If MsgBox(pMsgDetail, vbExclamation + vbYesNo, MSG_TITLE_EXCLAMATION, , , haveNewLineMsg) = vbNo Then
               GoTo BEFORE_EXIT
            End If
            SASDShow_Return_Get = True
            GoTo BEFORE_EXIT
         End If
         GoTo BEFORE_EXIT
      Else
         gDetail = pMsg
         Call MsgBox(GetMsg(Load_Data_Fail, pMsgDetail), vbExclamation, MSG_TITLE_EXCLAMATION, , , haveNewLineMsg)
      End If
      GoTo BEFORE_EXIT
   End If
   
   SASDShow_Return_Get = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SASDShow_Return_Get")
   Err.Raise gErrhandler.LastErrNo, "SASDShow_Return_Get", gErrhandler.LastErrMsg
End Function

Public Function SASDShow_Return_Insert(ByRef mSaSc As SASc5CLI.SASc_5, ByVal pSASD As Long, Optional ByRef pCode As Long, Optional ByRef pMsg As String, Optional ShowDataNotFound As Boolean = True, Optional haveNewLineMsg As Boolean = True, Optional ByVal haveOkCancel As Boolean = False) As Boolean
   On Error GoTo ErrHandle

   Dim pMsgDetail  As String

   SASDShow_Return_Insert = False

   pCode = val(mSaSc.SASDGetValue(pSASD, "RET_CODE"))
   pMsg = mSaSc.SASDGetValue(pSASD, "RET_MSG")
   pMsgDetail = mSaSc.SASDGetValue(pSASD, RET_MSG_TH)
   
   If pCode <> 0 Then
      Select Case val(pCode)
         Case RET_INVALID_NOT_NULL To RET_INVALID_FORMAT ' 1001-1002
            gDetail = pMsg
            Call MsgBox(GetMsg(Invalid_Data, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL, , , haveNewLineMsg)
            GoTo BEFORE_EXIT
         Case RET_DUPLICATE_DATA ' 1003
            gDetail = pMsg
            Call MsgBox(GetMsg(Duplicate_Data, pMsgDetail), vbExclamation, MSG_TITLE_EXCLAMATION, , , haveNewLineMsg)
            GoTo BEFORE_EXIT
         Case RET_DATA_NOT_FOUND ' 1004
            gDetail = pMsg
            MsgBox GetMsg(No_Data_Found, pMsgDetail), vbExclamation, MSG_TITLE_EXCLAMATION, , , haveNewLineMsg
            GoTo BEFORE_EXIT
         Case RET_ERROR_CUSTOM '2003
            If Not haveOkCancel Then
               gDetail = pMsg
               Call MsgBox(pMsgDetail, vbExclamation, MSG_TITLE_EXCLAMATION, , , haveNewLineMsg)
            Else
               If MsgBox(pMsgDetail, vbExclamation + vbYesNo, MSG_TITLE_EXCLAMATION, , , haveNewLineMsg) = vbNo Then
                  GoTo BEFORE_EXIT
               End If
               SASDShow_Return_Insert = True
               GoTo BEFORE_EXIT
            End If
            GoTo BEFORE_EXIT
         Case Else
            gDetail = pMsg
            MsgBox GetMsg(Add_Data_Fail, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL, , , haveNewLineMsg
            GoTo BEFORE_EXIT
      End Select

   End If
   
   SASDShow_Return_Insert = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SASDShow_Return_Insert")
   Err.Raise gErrhandler.LastErrNo, "SASDShow_Return_Insert", gErrhandler.LastErrMsg
End Function

Public Function SASDShow_Return_Update(ByRef mSaSc As SASc5CLI.SASc_5, ByVal pSASD As Long, Optional ByRef pCode As Long, Optional ByRef pMsg As String, Optional ShowDataNotFound As Boolean = True, Optional haveNewLineMsg As Boolean = True, Optional ByVal haveOkCancel As Boolean = False) As Boolean
   On Error GoTo ErrHandle

   Dim pMsgDetail  As String

   SASDShow_Return_Update = False

   pCode = val(mSaSc.SASDGetValue(pSASD, "RET_CODE"))
   pMsg = mSaSc.SASDGetValue(pSASD, "RET_MSG")
   pMsgDetail = mSaSc.SASDGetValue(pSASD, RET_MSG_TH)
   
   If pCode <> 0 Then
      Select Case val(pCode)
         Case RET_INVALID_NOT_NULL To RET_INVALID_FORMAT ' 1001-1002
            gDetail = pMsg
            Call MsgBox(GetMsg(Invalid_Data), vbCritical, MSG_TITLE_CRITICAL, , , haveNewLineMsg)
         Case RET_DUPLICATE_DATA ' 1003
            gDetail = pMsg
            Call MsgBox(GetMsg(Duplicate_Data, pMsgDetail), vbExclamation, MSG_TITLE_EXCLAMATION, , , haveNewLineMsg)
         Case RET_DATA_NOT_FOUND ' 1004
            gDetail = pMsg
            MsgBox GetMsg(No_Data_Found, pMsgDetail), vbExclamation, MSG_TITLE_EXCLAMATION, , , haveNewLineMsg
         Case RET_STOCK_NOT_ENOUGH '2002
            'Do Nothing  - Dev Handle
         Case RET_ERROR_CUSTOM '2003
            If Not haveOkCancel Then
               gDetail = pMsg
               Call MsgBox(pMsgDetail, vbExclamation, MSG_TITLE_EXCLAMATION, , , haveNewLineMsg)
            Else
               If MsgBox(pMsgDetail, vbExclamation + vbYesNo, MSG_TITLE_EXCLAMATION, , , haveNewLineMsg) = vbNo Then
                  GoTo BEFORE_EXIT
               End If
               SASDShow_Return_Update = True
               GoTo BEFORE_EXIT
            End If
            GoTo BEFORE_EXIT
         Case Else
            If pMsg = "[E2_CancelApprRent] Invalid Precondition CANCEL_RENT" Then
               gDetail = pMsg
               MsgBox GetMsg(edit_cancel_app, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL, , , haveNewLineMsg
               GoTo BEFORE_EXIT
            End If
            If pMsg = "[E2_CancelApprRent] Invalid Precondition " Then
               gDetail = pMsg
               MsgBox GetMsg(edit_cancel_app, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL, , , haveNewLineMsg
               GoTo BEFORE_EXIT
            End If
            If pMsg = "[E2_CancelAdjustReportNoRent] Invalid Precondition " Then
               gDetail = pMsg
               MsgBox pMsgDetail, vbCritical, MSG_TITLE_CRITICAL, , , haveNewLineMsg
               GoTo BEFORE_EXIT
            End If
            If pMsg = "[E2_SendInstalRent] Invalid Precondition " Then
               gDetail = pMsg
               MsgBox pMsgDetail, vbCritical, MSG_TITLE_CRITICAL, , , haveNewLineMsg
               GoTo BEFORE_EXIT
            End If
            If pMsg = "[E2_ApprEquipRent] Invalid Precondition " Then
               gDetail = pMsg
               MsgBox "ไม่สามารถยืนยันข้อมูลได้ เนื่องจาก" & pMsgDetail, vbCritical, MSG_TITLE_CRITICAL, , , haveNewLineMsg
               GoTo BEFORE_EXIT
            End If
            gDetail = pMsg
            MsgBox GetMsg(edit_Data_Fail, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL, , , haveNewLineMsg
      End Select

      GoTo BEFORE_EXIT
   End If
   
   SASDShow_Return_Update = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SASDShow_Return_Update")
   Err.Raise gErrhandler.LastErrNo, "SASDShow_Return_Update", gErrhandler.LastErrMsg
End Function

Public Function SASDShow_Return_Delete(ByRef mSaSc As SASc5CLI.SASc_5, ByVal pSASD As Long, Optional ByRef pCode As Long, Optional ByRef pMsg As String, Optional ShowDataNotFound As Boolean = True, Optional haveNewLineMsg As Boolean = True) As Boolean
   On Error GoTo ErrHandle

   Dim pMsgDetail  As String

   SASDShow_Return_Delete = False

   pCode = val(mSaSc.SASDGetValue(pSASD, "RET_CODE"))
   pMsg = mSaSc.SASDGetValue(pSASD, "RET_MSG")
   pMsgDetail = mSaSc.SASDGetValue(pSASD, RET_MSG_TH)
   If pCode <> 0 Then
      Select Case val(pCode)
         Case RET_INVALID_NOT_NULL To RET_INVALID_FORMAT ' 1001-1002
            gDetail = pMsg
            Call MsgBox(GetMsg(Invalid_Data), vbCritical, MSG_TITLE_CRITICAL, , , haveNewLineMsg)
            GoTo BEFORE_EXIT
         Case RET_DUPLICATE_DATA ' 1003
            gDetail = pMsg
            Call MsgBox(GetMsg(Duplicate_Data, pMsgDetail), vbExclamation, MSG_TITLE_EXCLAMATION, , , haveNewLineMsg)
            GoTo BEFORE_EXIT
         Case RET_ERROR_CUSTOM '2003
            gDetail = pMsg
            Call MsgBox(pMsgDetail, vbExclamation, MSG_TITLE_EXCLAMATION, , , haveNewLineMsg)
            GoTo BEFORE_EXIT
         Case Else
            gDetail = pMsg
            MsgBox GetMsg(Delete_Data_Fail, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL, , , haveNewLineMsg
            GoTo BEFORE_EXIT
      End Select

   End If
   
   SASDShow_Return_Delete = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SASDShow_Return_Delete")
   Err.Raise gErrhandler.LastErrNo, "SASDShow_Return_Delete", gErrhandler.LastErrMsg
End Function

Public Function SASDShow_Return_Save(ByRef mSaSc As SASc5CLI.SASc_5, ByVal pSASD As Long, Optional ByRef pCode As Long, Optional ByRef pMsg As String, Optional ShowDataNotFound As Boolean = True, Optional haveNewLineMsg As Boolean = True, Optional ByVal haveOkCancel As Boolean = False) As Boolean
   On Error GoTo ErrHandle

   Dim pMsgDetail  As String

   SASDShow_Return_Save = False

   pCode = val(mSaSc.SASDGetValue(pSASD, "RET_CODE"))
   pMsg = mSaSc.SASDGetValue(pSASD, "RET_MSG")
   pMsgDetail = mSaSc.SASDGetValue(pSASD, RET_MSG_TH)
   
   If pCode <> 0 Then
      Select Case val(pCode)
         Case RET_INVALID_NOT_NULL To RET_INVALID_FORMAT ' 1001-1002
            gDetail = pMsg
            Call MsgBox(GetMsg(Invalid_Data), vbCritical, MSG_TITLE_CRITICAL, , , haveNewLineMsg)
         Case RET_DUPLICATE_DATA ' 1003
            gDetail = pMsg
            Call MsgBox(GetMsg(Duplicate_Data, pMsgDetail), vbExclamation, MSG_TITLE_EXCLAMATION, , , haveNewLineMsg)
         Case RET_DATA_NOT_FOUND ' 1004
            gDetail = pMsg
            MsgBox GetMsg(No_Data_Found, pMsgDetail), vbExclamation, MSG_TITLE_EXCLAMATION, , , haveNewLineMsg
         Case RET_STOCK_NOT_ENOUGH '2002
            'Do Nothing  - Dev Handle
         Case RET_ERROR_CUSTOM '2003
            If Not haveOkCancel Then
               gDetail = pMsg
               Call MsgBox(pMsgDetail, vbExclamation, MSG_TITLE_EXCLAMATION, , , haveNewLineMsg)
            Else
               If MsgBox(pMsgDetail, vbExclamation + vbYesNo, MSG_TITLE_EXCLAMATION, , , haveNewLineMsg) = vbNo Then
                  GoTo BEFORE_EXIT
               End If
               SASDShow_Return_Save = True
               GoTo BEFORE_EXIT
            End If
            GoTo BEFORE_EXIT
         Case Else
            gDetail = pMsg
            MsgBox GetMsg(Save_Data_Fail, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL, , , haveNewLineMsg
      End Select

      GoTo BEFORE_EXIT
   End If
   
   SASDShow_Return_Save = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SASDShow_Return_Save")
   Err.Raise gErrhandler.LastErrNo, "SASDShow_Return_Save", gErrhandler.LastErrMsg
End Function

Public Function SASDShow_Return_Import(ByRef mSaSc As SASc5CLI.SASc_5, ByVal pSASD As Long, Optional ByRef pCode As Long, Optional ByRef pMsg As String, Optional ShowDataNotFound As Boolean = True, Optional haveNewLineMsg As Boolean = True, Optional ByVal haveOkCancel As Boolean = False) As Boolean
   On Error GoTo ErrHandle

   Dim pMsgDetail  As String

   SASDShow_Return_Import = False

   pCode = val(mSaSc.SASDGetValue(pSASD, "RET_CODE"))
   pMsg = mSaSc.SASDGetValue(pSASD, "RET_MSG")
   pMsgDetail = mSaSc.SASDGetValue(pSASD, RET_MSG_TH)
   
   If pCode <> 0 Then
      Select Case val(pCode)
         Case RET_INVALID_NOT_NULL To RET_INVALID_FORMAT ' 1001-1002
            gDetail = pMsg
            Call MsgBox(GetMsg(Invalid_Data), vbCritical, MSG_TITLE_CRITICAL, , , haveNewLineMsg)
         Case RET_DUPLICATE_DATA ' 1003
            gDetail = pMsg
            Call MsgBox(GetMsg(Duplicate_Data, pMsgDetail), vbExclamation, MSG_TITLE_EXCLAMATION, , , haveNewLineMsg)
         Case RET_DATA_NOT_FOUND ' 1004
            gDetail = pMsg
            MsgBox GetMsg(No_Data_Found, pMsgDetail), vbExclamation, MSG_TITLE_EXCLAMATION, , , haveNewLineMsg
         Case RET_STOCK_NOT_ENOUGH '2002
            'Do Nothing  - Dev Handle
         Case RET_ERROR_CUSTOM '2003
            If Not haveOkCancel Then
               gDetail = pMsg
               Call MsgBox(pMsgDetail, vbExclamation, MSG_TITLE_EXCLAMATION, , , haveNewLineMsg)
            Else
               If MsgBox(pMsgDetail, vbExclamation + vbYesNo, MSG_TITLE_EXCLAMATION, , , haveNewLineMsg) = vbNo Then
                  GoTo BEFORE_EXIT
               End If
               SASDShow_Return_Import = True
               GoTo BEFORE_EXIT
            End If
            GoTo BEFORE_EXIT
         Case Else
            gDetail = pMsg
            MsgBox GetMsg(Import_Data_Fail, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL, , , haveNewLineMsg
      End Select

      GoTo BEFORE_EXIT
   End If
   
   SASDShow_Return_Import = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SASDShow_Return_Import")
   Err.Raise gErrhandler.LastErrNo, "SASDShow_Return_Import", gErrhandler.LastErrMsg
End Function

Public Function SASDShow_Return_List(ByRef mSaSc As SASc5CLI.SASc_5, ByVal pSASD As Long, Optional ByRef pCode As Long, Optional ByRef pMsg As String, Optional ShowDataNotFound As Boolean = False, Optional haveNewLineMsg As Boolean = True) As Boolean
   On Error GoTo ErrHandle
   
   Dim pMsgDetail As String
   
   SASDShow_Return_List = False

   pCode = val(mSaSc.SASDGetValue(pSASD, "RET_CODE"))
   pMsg = mSaSc.SASDGetValue(pSASD, "RET_MSG")
   pMsgDetail = SASDGetValue(mSaSc, pSASD, "RET_MSG_TH")
   
   If pCode <> 0 Then
      If pCode = RET_DATA_NOT_FOUND Then
         If ShowDataNotFound Then
            gDetail = pMsg
            MsgBox GetMsg(No_Data_Found), vbInformation, MSG_TITLE_INFORMATION, , , haveNewLineMsg
         End If
      ElseIf pCode = RET_OVER_MAX_LIMIT_ROW Then
         gDetail = pMsg
         MsgBox GetMsg(Over_Limit_Data_Return), vbInformation, MSG_TITLE_INFORMATION
      ElseIf pCode = RET_ERROR_CUSTOM Then
         gDetail = pMsg
         Call MsgBox(pMsgDetail, vbExclamation, MSG_TITLE_EXCLAMATION, , , haveNewLineMsg)
         GoTo BEFORE_EXIT
      Else
         gDetail = pMsg
         MsgBox GetMsg(Load_Data_Fail), vbExclamation, MSG_TITLE_EXCLAMATION, , , haveNewLineMsg
         GoTo BEFORE_EXIT
      End If
   End If
   
   SASDShow_Return_List = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SASDShow_Return_List")
   Err.Raise gErrhandler.LastErrNo, "SASDShow_Return_List", gErrhandler.LastErrMsg
End Function

Public Function SASDShow_Return_None(ByRef mSaSc As SASc5CLI.SASc_5, ByVal pSASD As Long, Optional ByRef pCode As Long, Optional ByRef pMsg As String, Optional ShowDataNotFound As Boolean = False, Optional pMsgDetail As String, Optional ByRef pMsgThai As String) As Boolean
   On Error GoTo ErrHandle

   SASDShow_Return_None = False

   pCode = val(mSaSc.SASDGetValue(pSASD, "RET_CODE"))
   pMsg = mSaSc.SASDGetValue(pSASD, "RET_MSG")
   pMsgThai = mSaSc.SASDGetValue(pSASD, "RET_MSG_TH")

   If pCode <> 0 Then
      gDetail = pMsg
      If Len(pMsgThai) > 0 Then
         MsgBox pMsgThai, vbExclamation, MSG_TITLE_EXCLAMATION
      Else
         If pCode = RET_DATA_NOT_FOUND Then
            If ShowDataNotFound Then
               gDetail = pMsg
               If Len(pMsgThai) > 0 Then
                  MsgBox GetMsg(No_Data_Found, pMsgThai), vbInformation, MSG_TITLE_INFORMATION
               Else
                  MsgBox GetMsg(No_Data_Found, pMsgDetail), vbInformation, MSG_TITLE_INFORMATION
               End If
            End If
         Else
            MsgBox GetMsg(Run_Data_Fail, "ประมวลผล"), vbExclamation, MSG_TITLE_EXCLAMATION
         End If
      End If
      GoTo BEFORE_EXIT
   End If
   
   SASDShow_Return_None = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SASDShow_Return_None")
   Err.Raise gErrhandler.LastErrNo, "SASDShow_Return_None", gErrhandler.LastErrMsg
End Function

Public Sub CalTable(mvsp As SVSP, mCol() As Long, ByVal strFormat As String, ByVal strPrint As String, ByRef textHeight As Double, Optional ByVal pAdjFormat As String = "")
   On Error GoTo ErrHandle

   Dim strBodyTemp As String
   Dim strFormatTemp As String
   Dim blnPrintData As Boolean
   Dim blnExportData As Boolean
   
   With mvsp
      blnPrintData = .ForcePrintData
      blnExportData = .ForceExportData
      .ForcePrintData = False
      .ForceExportData = False
      Call .AddTable(strFormat, "", strPrint, mCol, , , , , , , True, , , pAdjFormat, strBodyTemp, strFormatTemp)
      .ForcePrintData = blnPrintData
      .ForceExportData = blnExportData
      If strBodyTemp = "" Then strBodyTemp = strPrint
      If strFormatTemp = "" Then
         .CalcTable = VSP_CalTable(strFormat, .PageWidth - .MarginLeft - .MarginRight, mCol, mvsp.newlineSymbol) & strBodyTemp
      Else
         .CalcTable = strFormatTemp & strBodyTemp
      End If

      textHeight = textHeight + .TextHei
   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CalculateTable")
   Err.Raise gErrhandler.LastErrNo, "CalculateTable", gErrhandler.LastErrMsg
End Sub

Public Sub CalText_MAdj(ByVal mvsp As SVSP, ByVal strFormat As String, ByVal pData As String, ByVal pDataPos As Long, ByVal pAdjust As String, ByRef retData() As String, Optional SplitData As Boolean = False)
   On Error GoTo ErrHandle
   
   Dim tmpFormat As String
   Dim sttt As String
   Dim pLenght() As String
   Dim pMAdjust() As String
   Dim dblpMAdjust As Double
   Dim pss() As String
   Dim mCol() As Long
   
   tmpFormat = VSP_CalTable(strFormat, CLng(mvsp.PageWidth) - CLng(mvsp.MarginLeft) - CLng(mvsp.MarginRight), mCol, mvsp.newlineSymbol)
   tmpFormat = Replace(tmpFormat, "<", "")
   tmpFormat = Replace(tmpFormat, "^", "")
   tmpFormat = Replace(tmpFormat, ">", "")
   tmpFormat = Replace(tmpFormat, "~", "")
   tmpFormat = Replace(tmpFormat, "!", "")
   tmpFormat = Replace(tmpFormat, mvsp.newlineSymbol, "")
   
   pLenght = Split(tmpFormat, "|")
   pMAdjust = Split(pAdjust, "|")
   
   If SplitData Then
      pData = Replace(pData, mvsp.newlineSymbol, "")
      
      pss = Split(pData, "|")
      pData = pss(pDataPos - 1)
   End If
   
   frmThaiCut.Text1.FontName = mvsp.FontName
   frmThaiCut.Text1.FontSize = mvsp.FontSize
   
   If Not pMAdjust(pDataPos - 1) = "" Then
      dblpMAdjust = CDbl(pMAdjust(pDataPos - 1))
   Else
      dblpMAdjust = 1
   End If
   
   sttt = modThaiCut.ThaiCut(frmThaiCut.Text1, pData, CDbl(pLenght(pDataPos - 1)), False, dblpMAdjust)
   retData = Split(sttt, vbCrLf)
   
BEFORE_EXIT:
   Unload frmThaiCut
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CalText_MAdj")
   Err.Raise gErrhandler.LastErrNo, "CalText_MAdj", gErrhandler.LastErrMsg
End Sub

Public Sub CalText(ByVal mvsp As SVSP, ByVal strFormat As String, ByVal pData As String, ByVal pDataPos As Long, ByRef retData() As String, Optional SplitData As Boolean = False)
   On Error GoTo ErrHandle
   
   Dim tmpFormat As String
   Dim sttt As String
   Dim pLenght() As String
   Dim pss() As String
   Dim mCol() As Long
   
   tmpFormat = VSP_CalTable(strFormat, CLng(mvsp.PageWidth) - CLng(mvsp.MarginLeft) - CLng(mvsp.MarginRight), mCol, mvsp.newlineSymbol)
   tmpFormat = Replace(tmpFormat, "<", "")
   tmpFormat = Replace(tmpFormat, "^", "")
   tmpFormat = Replace(tmpFormat, ">", "")
   tmpFormat = Replace(tmpFormat, "~", "")
   tmpFormat = Replace(tmpFormat, "!", "")
   tmpFormat = Replace(tmpFormat, mvsp.newlineSymbol, "")
   pLenght = Split(tmpFormat, "|")
   
   If SplitData Then
      pData = Replace(pData, mvsp.newlineSymbol, "")
      
      pss = Split(pData, "|")
      pData = pss(pDataPos - 1)
   End If
   
   frmThaiCut.Text1.FontName = mvsp.FontName
   frmThaiCut.Text1.FontSize = mvsp.FontSize
   sttt = modThaiCut.ThaiCut(frmThaiCut.Text1, pData, CDbl(pLenght(pDataPos - 1)), True)
   retData = Split(sttt, vbCrLf)
   
BEFORE_EXIT:
   Unload frmThaiCut
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CalText")
   Err.Raise gErrhandler.LastErrNo, "CalText", gErrhandler.LastErrMsg
End Sub

Public Function SmartIIf(ByVal condition As Boolean, ByVal TruePart As String, ByVal FalsePart As String) As String
   On Error GoTo ErrHandle
   
   Select Case condition
      Case True
         SmartIIf = TruePart
      Case False
         SmartIIf = FalsePart
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "iif")
   Err.Raise gErrhandler.LastErrNo, "iif", gErrhandler.LastErrMsg
End Function

Public Function GetLenght(ByVal txt As String) As Long
   On Error GoTo ErrHandle

   GetLenght = Len(Trim$(txt))

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetLenght")
   Err.Raise gErrhandler.LastErrNo, "GetLenght", gErrhandler.LastErrMsg
End Function

Public Function Nvl(ByRef s1 As String, ByRef s2 As String) As String
   If Len(s1) = 0 Then
      Nvl = s2
   Else
      Nvl = s1
   End If
End Function

Public Function GetDohMask() As String
   If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
      GetDohMask = gConstMachineMask9
   Else ' นอกเงินทุน
      GetDohMask = gConstMachineMask8
   End If
End Function

Public Function Validate_Org_FullCode(orgFullCode As String, pCaption As String, Optional isRequire As Boolean = True, Optional isGetOrgId As Boolean = False) As Boolean
   On Error GoTo ErrHandle

   Validate_Org_FullCode = False
   Dim sFormat As String
   Dim sOrg As String
   Dim sOrg_Code As String
   Dim sOrg_subcode As String
   Dim intLenght As Integer
   intLenght = 5
   
   If orgFullCode = gConstOrgFormat And isRequire Then
      Call GetResMsg(0, GetMsg(Missing_Data, pCaption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   
   If orgFullCode = sFormat Then
      Call GetResMsg(0, GetMsg(Missing_Data, pCaption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   sOrg = Replace(orgFullCode, "-", "")
   sOrg_Code = Mid(Replace(sOrg, "_", ""), 1, 3)
   sOrg_subcode = Mid(sOrg, 4, 2)
   If Len(sOrg_Code) = 3 And Trim$(sOrg_subcode) = "__" Then
      orgFullCode = sOrg_Code & "-00"
   End If
   
   If Len(Replace(Replace(orgFullCode, "-", ""), "_", "")) < intLenght Then
      Call GetResMsg(0, GetMsg(Invalid_Data, pCaption, "กรุณาระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT

   End If
   
   Validate_Org_FullCode = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Org_FullCode")
   Err.Raise gErrhandler.LastErrNo, "Validate_Org_FullCode", gErrhandler.LastErrMsg
End Function

Public Function Validate_Date_InBudgetYear(ByVal pData As String, ByVal pBudgetYear As String) As Boolean
   On Error GoTo ErrHandle

   Dim lBudgetYear As Long
   Dim lYear As Long
   Dim lMonth As Long
   Dim lDay As Long
   Validate_Date_InBudgetYear = False
   
   If Trim$(pBudgetYear) = "" Then
      Call GetResMsg(ERR_CODE_DATA_NOT_NULL, "ประจำปีงบประมาณ", , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   Else
      If Not IsNumeric(pBudgetYear) Or Len(pBudgetYear) <> 4 Then
         Call GetResMsg(0, GetMsg(Invalid_Data, "ประจำปีงบประมาณ", " [ตัวเลข 4 หลัก]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
      End If
      If val(Trim$(pBudgetYear)) < val(gConstYearLimit) Then
         Call GetResMsg(0, GetMsg(Invalid_Data, "ประจำปีงบประมาณ", " [YYYY ไม่น้อยกว่า " & gConstYearLimit & "]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
      End If
   End If

   lBudgetYear = val(pBudgetYear)
   lYear = val(right$(pData, 4))
   lMonth = val(Mid(pData, 4, 2))
   lDay = val(left$(pData, 2))
   
   If lMonth >= 10 Then
      lYear = lYear + 1
   End If
   
   If lBudgetYear <> lYear Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "", vbNewLine & "[DD/MM/YYYY พ.ศ. ไม่ใช่วันที่ ในปีงบประมาณ " & lBudgetYear & "]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   Validate_Date_InBudgetYear = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Date_InBudgetYear")
   Err.Raise gErrhandler.LastErrNo, "Validate_Date_InBudgetYear", gErrhandler.LastErrMsg
End Function

Public Function ValidateBudgetMonth(LockUI As clsLockUI, lblMonthFr As Label, cboMonthFr As ComboBox, lblMonthTo As Label, cboMonthTo As ComboBox, lblBudgetYear As Label, txtBudgetYear As SmartTextBox, _
   Optional isRequireBudgetYear As Boolean = True, Optional isRequireMonth As Boolean = True) As Boolean
On Error GoTo ErrHandle

   ValidateBudgetMonth = False
   
   '======= Validate Budget Year =========
   If isRequireBudgetYear Then
      If Trim$(txtBudgetYear.Text) = "" Then
         Call GetResMsg(0, GetMsg(Missing_Data, lblBudgetYear.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
         'mLock.UnlockUI: If txtBudgetYear.Enabled Then txtBudgetYear.
         LockUI.UnlockUI: If txtBudgetYear.enabled Then SetFocus (txtBudgetYear.hWnd)
         GoTo BEFORE_EXIT
      End If
   End If

   If Len(Trim$(txtBudgetYear.Text)) < 4 Or val(Trim$(txtBudgetYear.Text)) < 2500 Then
      Call GetResMsg(0, GetMsg(No_Data_Match, lblBudgetYear.Caption, "ค่าที่ระบุต้องไม่ตำกว่า 2500"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      'mLock.UnlockUI: If txtBudgetYear.Enabled Then txtBudgetYear.SetFocus
      LockUI.UnlockUI: If txtBudgetYear.enabled Then SetFocus (txtBudgetYear.hWnd)
      GoTo BEFORE_EXIT
   End If
   '==================================

   If isRequireMonth Then
      If cboMonthFr.listindex < 0 Then
         Call MsgBox(GetMsg(Missing_Data, lblMonthFr.Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
         LockUI.UnlockUI: If cboMonthFr.enabled Then cboMonthFr.SetFocus
         GoTo BEFORE_EXIT
      End If
   Else
      If cboMonthFr.listindex < 0 And cboMonthTo.listindex < 0 Then
         ValidateBudgetMonth = True
         GoTo BEFORE_EXIT
      End If
   End If
   
   If cboMonthFr.listindex >= 0 Then
      If cboMonthTo.listindex < 0 Then
         cboMonthTo.listindex = cboMonthFr.listindex
      End If
   End If

   If cboMonthFr.listindex < 0 And cboMonthTo.listindex >= 0 Then
      Call MsgBox(GetMsg(Missing_Data, lblMonthFr.Caption, lblMonthFr.Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
      LockUI.UnlockUI: If cboMonthFr.enabled Then cboMonthFr.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If cboMonthFr.listindex > cboMonthTo.listindex Then
      Call MsgBox(GetMsg(Invalid_Data, lblMonthFr.Caption, lblMonthFr.Caption & " ต้องไม่มากกว่า " & lblMonthTo.Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
      LockUI.UnlockUI: If cboMonthFr.enabled Then cboMonthFr.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   ValidateBudgetMonth = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateBudgetMonth")
   Err.Raise gErrhandler.LastErrNo, "ValidateBudgetMonth", gErrhandler.LastErrMsg
End Function

Public Function ValidateFileName(value As String) As Boolean
   On Error GoTo ErrHandle
   
   Dim lngTmp As Long
   Dim lngDelimeter As Long
   Dim pPath() As String
   Dim path As String
   Dim pDelimeter As String
   Dim i As Long
   
   ValidateFileName = False
   
   'Case ไม่มีที่อยู่ไฟล์
   If GetLenght(value) = 0 Then
      MsgBox GetMsg(Missing_Data, "ที่อยู่ไฟล์"), vbExclamation, MSG_TITLE_EXCLAMATION
      GoTo BEFORE_EXIT
   End If
   
   If InStrRev(value, "\") > InStrRev(value, "/") Then
      lngDelimeter = InStrRev(value, "\")
      pDelimeter = "\"
   Else
      lngDelimeter = InStrRev(value, "/")
      pDelimeter = "/"
   End If
   
   'Case ที่อยู่ไฟล์ไม่ถูกต้อง
   pPath = Split(value, pDelimeter)
   If UBound(pPath) > 0 Then
      If InStr(pPath(0), ":") < Len(pPath(0)) Then
         MsgBox GetMsg(Invalid_Data, "ที่อยู่ไฟล์"), vbExclamation, MSG_TITLE_EXCLAMATION
         GoTo BEFORE_EXIT
      End If
      path = pPath(0)
      If Len(Replace(path, ":", "")) = 0 Then
         MsgBox GetMsg(Invalid_Data, "ที่อยู่ไฟล์"), vbExclamation, MSG_TITLE_EXCLAMATION
         GoTo BEFORE_EXIT
      End If
      For i = 1 To UBound(pPath) - 1
         path = path & "\" & pPath(i)
         If Len(Dir$(path, vbDirectory)) = 0 Then
            Call MkDir(path)
         End If
      Next i
   Else
      MsgBox GetMsg(Invalid_Data, "ที่อยู่ไฟล์"), vbExclamation, MSG_TITLE_EXCLAMATION
      GoTo BEFORE_EXIT
   End If
   
   'Case ไม่มีชื่อไฟล์
   If GetLenght(Mid$(value, lngDelimeter)) = 0 Then
      MsgBox GetMsg(Missing_Data, "ชื่อไฟล์"), vbExclamation, MSG_TITLE_EXCLAMATION
      GoTo BEFORE_EXIT
   End If
   
   'Case ชื่อไฟล์ไม่ถูกต้อง
   lngTmp = InStr(Mid$(value, lngDelimeter), ".")
   
   If lngTmp = 0 Then
      MsgBox GetMsg(Invalid_Data, "ชื่อไฟล์"), vbExclamation, MSG_TITLE_EXCLAMATION
      GoTo BEFORE_EXIT
   End If
   
   ValidateFileName = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateFileName")
   Err.Raise gErrhandler.LastErrNo, "ValidateFileName", gErrhandler.LastErrMsg
End Function

Public Function ExtractFileName(value As String) As String
   On Error GoTo ErrHandle
   
   Dim lngDelimeter As Long
   Dim lngDot As Long
   
   If InStrRev(value, "\") > InStrRev(value, "/") Then
      lngDelimeter = InStrRev(value, "\")
   Else
      lngDelimeter = InStrRev(value, "/")
   End If
   
   lngDot = InStrRev(value, ".")
   
   ExtractFileName = Mid$(value, lngDelimeter + 1)
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ExtractFileName")
   Err.Raise gErrhandler.LastErrNo, "ExtractFileName", gErrhandler.LastErrMsg
End Function

Public Function GetFileName(cmdDialog As CommonDialog) As String
   On Error GoTo ErrHandle
   
   Dim strFileName As String
   Dim strFileNameFilter As String
   Dim strFilter As String
   Dim strSplitFileName() As String
   Dim strSplitFilter() As String
   Dim lngDelimeterPos As Long
   Dim i As Long
   
   strFileName = cmdDialog.FileName
   strFilter = cmdDialog.Filter
   
   strSplitFilter = Split(strFilter, "|")
   
   If (cmdDialog.FilterIndex * 2) - 1 > UBound(strSplitFilter) Then
      MsgBox GetMsg(Invalid_Data), vbExclamation, MSG_TITLE_EXCLAMATION
      GoTo BEFORE_EXIT
   End If
   
   strFilter = strSplitFilter((cmdDialog.FilterIndex * 2) - 1)
   strSplitFilter = Split(strFilter, ".")
   strFilter = SmartIIf(UBound(strSplitFilter) > 0, strSplitFilter(1), "")
   
   If InStrRev(strFileName, "\") > InStrRev(strFileName, "/") Then
      lngDelimeterPos = InStrRev(strFileName, "\")
   Else
      lngDelimeterPos = InStrRev(strFileName, "/")
   End If
   
   strFileName = Mid$(strFileName, lngDelimeterPos + 1)
   strSplitFileName = Split(strFileName, ".")
   strFileNameFilter = SmartIIf(UBound(strSplitFileName) > 0, strSplitFileName(UBound(strSplitFileName)), "")
   
   If strFilter = strFileNameFilter Then
      GetFileName = cmdDialog.FileName
   Else
      strFileName = ""
      For i = 0 To UBound(strSplitFileName)
         If i > 0 Then
            strFileName = strFileName & "."
         End If
         strFileName = strFileName & strSplitFileName(i)
      Next i
      GetFileName = left$(cmdDialog.FileName, lngDelimeterPos) & strFileName & "." & strFilter
   End If
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetFileName")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Public Function SelectFileDialog(cmdDialog As CommonDialog, textbox As SmartTextBox) As Boolean
   On Error GoTo ErrHandle
   
   SelectFileDialog = False
   
   If Not ValidateFileName(textbox.Text) Then
      GoTo BEFORE_EXIT
   End If
   
   On Error GoTo CANCEL_DIALOG

   cmdDialog.CancelError = True
   cmdDialog.FileName = ExtractFileName(textbox.Text)
   cmdDialog.DialogTitle = "ระบุชื่อ File"
   cmdDialog.InitDir = gAppPathReport
   cmdDialog.Flags = cdlOFNOverwritePrompt
   cmdDialog.Filter = FilterToFile
   cmdDialog.FilterIndex = 1
   cmdDialog.ShowSave
   
   On Error GoTo ErrHandle
   
   If Trim$(cmdDialog.FileName) <> "" Then
      textbox.Text = GetFileName(cmdDialog)
      SelectFileDialog = True
      GoTo BEFORE_EXIT
   End If

CANCEL_DIALOG:
   SelectFileDialog = False
   Exit Function
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectFileDialog")
   Err.Raise gErrhandler.LastErrNo, "SelectFileDialog", gErrhandler.LastErrMsg
End Function

Public Sub PrintOverlayPageNo(mvsp As SVSP, Optional ByVal X As Double = 0, Optional ByVal Y As Double = 0, Optional ByVal TextAlignment As TextAlignSettings = taRightBottom)
   On Error GoTo ErrHandle

   Dim iPage As Integer
   Dim xPos As Double
   Dim yPos As Double
   
   xPos = SmartIIf(mvsp.Orientation = orLandscape, G_PAGING_REPORT_LANDSCAPE_X, G_PAGING_REPORT_PORTRAIT_X)
   yPos = SmartIIf(mvsp.Orientation = orLandscape, G_PAGING_REPORT_LANDSCAPE_Y, G_PAGING_REPORT_PORTRAIT_Y)
   
   xPos = SmartIIf(X > 0, X, xPos)
   yPos = SmartIIf(Y > 0, Y, yPos)
   
   With mvsp
      For iPage = 1 To .PageCount
         .TextAlign = TextAlignment
         .StartOverlay iPage
         .currentY = yPos
         .FontName = G_FONTNAMEPAGEDATE
         .FontSize = G_FONTSIZEPAGEDATE
         .FontBold = G_FONTBOLDPAGEDATE
         .Text = "หน้าที่ " & iPage & "/" & .PageCount & " "
         .EndOverlay
      Next iPage
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintOverlayPageNo")
   Err.Raise gErrhandler.LastErrNo, "PrintOverlayPageNo", gErrhandler.LastErrMsg
End Sub

Public Sub PrintOverlayPageNoForm(mvsp As SVSP, Optional ByVal X As Double = 0, Optional ByVal Y As Double = 0, Optional ByVal TextAlignment As TextAlignSettings = taRightBottom)
   On Error GoTo ErrHandle

   Dim iPage As Integer
   Dim xPos As Double
   Dim yPos As Double
   
   xPos = SmartIIf(mvsp.Orientation = orLandscape, G_PAGING_REPORT_LANDSCAPE_X, G_PAGING_REPORT_PORTRAIT_X)
   yPos = SmartIIf(mvsp.Orientation = orLandscape, G_PAGING_REPORT_LANDSCAPE_Y, G_PAGING_REPORT_PORTRAIT_Y)
   
   xPos = SmartIIf(X > 0, X, xPos)
   yPos = SmartIIf(Y > 0, Y, yPos)
   
   With mvsp
      For iPage = 1 To .PageCount
         .TextAlign = TextAlignment
         .StartOverlay iPage
         .currentY = yPos
         .FontName = G_FONTNAMEPAGEDATE
         .FontSize = G_FONTSIZEPAGEDATE
         .FontBold = G_FONTBOLDPAGEDATE
         .Text = "แผ่นที่ " & iPage & " ของ " & .PageCount & " แผ่น"
         .EndOverlay
      Next iPage
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintOverlayPageNo")
   Err.Raise gErrhandler.LastErrNo, "PrintOverlayPageNo", gErrhandler.LastErrMsg
End Sub

Public Function GetYearMonth(strDate As String) As String
   On Error GoTo ErrHandle
   
   Dim strYear As String
   Dim strMonth As String
   
   strYear = Mid$(strDate, 8, 4)
   strMonth = Mid$(strDate, 4, 2)
   
   GetYearMonth = strYear & strMonth
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetYearMonth")
   Err.Raise gErrhandler.LastErrNo, "GetYearMonth", gErrhandler.LastErrMsg
End Function

Public Function Global_Validate_OrgCode(mskOrg As MaskEdBox, txtDesc_Org As SmartTextBox, ByVal pCation As String, Optional ByVal isRequire As Boolean = True) As Boolean
   On Error GoTo ErrHandle

   Dim sOrgCode As String, sOrgSubCode As String

   Global_Validate_OrgCode = False

   If Not isRequire Then
      If mskOrg.Text = gConstOrgAddressFormat Then
         Global_Validate_OrgCode = True
         GoTo BEFORE_EXIT
      End If
   End If
   
   If mskOrg.Text = gConstOrgAddressFormat Then
      MsgBox GetMsg(Missing_Data, pCation), vbExclamation, MSG_TITLE_EXCLAMATION
      GoTo BEFORE_EXIT
   End If
   
   If InStr(1, mskOrg.Text, "_") <> 0 Then
      Call SplitOrg_Code(mskOrg.Text, sOrgCode, sOrgSubCode)
      mskOrg.Text = sOrgCode & "-" & sOrgSubCode
   End If
   
   If Not Validate_MskOrgAddress(mskOrg, True, pCation) Then
      GoTo BEFORE_EXIT
   Else
      If Not Global_GetOrg_ID(mskOrg, txtDesc_Org, pCation) Then
         GoTo BEFORE_EXIT
      End If
   End If

   Global_Validate_OrgCode = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Global_Validate_Org_Address")
   Err.Raise gErrhandler.LastErrNo, "Global_Validate_Org_Address", gErrhandler.LastErrMsg
End Function

Private Function Global_GetOrg_ID(mskAd As MaskEdBox, txtDescAddress As SmartTextBox, ByVal pCaption As String) As Boolean
   On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim sData As String
   Dim pData(10) As String
   Dim mServiceName As String
   Dim sOrg_Code As String, sOrgSubCode As String
   Global_GetOrg_ID = False

   If txtDescAddress.Text <> "" And mskAd.tag <> "" Then
      Global_GetOrg_ID = True
      GoTo BEFORE_EXIT
   End If
   
   Call SplitOrg_Code(mskAd.Text, sOrg_Code, sOrgSubCode)
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_INT_TYPE", "I") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE", sOrg_Code) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_SUBCODE", sOrgSubCode) Then GoTo BEFORE_EXIT

   mServiceName = "E1_GetOrg"
   If Not CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   sData = gSaSc.SASDGetValue(rcode, "RET_CODE")
   If val(sData) = RET_DATA_NOT_FOUND Then
      txtDescAddress.Text = ""
      Call GetResMsg(0, GetMsg(No_Data_Found, pCaption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
      sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
      Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If

   pData(0) = SASDGetValue(gSaSc, rcode, "ORG_ID")
   pData(1) = SASDGetValue(gSaSc, rcode, "ORG_NAME")
   pData(2) = SASDGetValue(gSaSc, rcode, "ORG_CENTER")
   pData(3) = SASDGetValue(gSaSc, rcode, "ORG_TASK")
   pData(4) = SASDGetValue(gSaSc, rcode, "ORG_LEVEL")
   pData(5) = SASDGetValue(gSaSc, rcode, "PRV_ID")
   'แก้ไขเกี่ยวกับ ADDRESS แต่ไม่ต้องการให้ index เลื่อน
   'pData(6) = SASDGetValue(gSaSc, rcode, "ADDR1")
   'pData(7) = SASDGetValue(gSaSc, rcode, "ADDR2")
   pData(6) = ""
   pData(7) = ""
   pData(8) = SASDGetValue(gSaSc, rcode, "ORG_PORTION")
   pData(9) = SASDGetValue(gSaSc, rcode, "STATUS")
   pData(10) = SASDGetValue(gSaSc, rcode, "ORG_ID_PARENT")

   mskAd.Text = sOrg_Code & "-" & sOrgSubCode
   mskAd.tag = Trim$(pData(0))
   txtDescAddress.Text = pData(1)

   Global_GetOrg_ID = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "Global_GetOrg_ID")
   Err.Raise gErrhandler.LastErrNo, "Global_GetOrg_ID", gErrhandler.LastErrMsg
End Function

Public Function Global_Validate_OrgCode_FromTo(ByRef mskAd_From As MaskEdBox, ByRef mskAd_To As MaskEdBox, ByRef txtDescAd_From As SmartTextBox, ByRef txtDescAd_To As SmartTextBox, Optional ByVal isRequireFrom As Boolean = True, Optional ByRef isFocusFrom As Boolean = True, Optional ByVal Label_From As String = "ศูนย์เครื่องจักรกลจาก", Optional ByVal Label_To As String = "ศูนย์เครื่องจักรกลถึง") As Boolean
   On Error GoTo ErrHandle

   Dim sMsg As String
   
   Global_Validate_OrgCode_FromTo = False
   
   If Not isRequireFrom Then
      If Trim$(mskAd_From.Text) = gConstOrgAddressFormat And Trim$(mskAd_To.Text) = gConstOrgAddressFormat Then
         Global_Validate_OrgCode_FromTo = True
         GoTo BEFORE_EXIT
      End If
   End If
   
   ''############################## หน่วยงาน ########################################
      
   sMsg = Label_From
   If Not Global_Validate_OrgCode(mskAd_From, txtDescAd_From, sMsg, True) Then isFocusFrom = True: GoTo BEFORE_EXIT
      
   sMsg = Label_To
   If mskAd_To.Text = gConstOrgAddressFormat Then
      mskAd_To.Text = mskAd_From.Text   ' set  หน่วยงาน จาก ให้ ถึง
      mskAd_To.tag = mskAd_From.tag    ' set  หน่วยงาน จาก ให้ ถึง
      txtDescAd_To.Text = txtDescAd_From.Text
      GoTo STEP_OUT_ORG
   End If
   
   If Not Global_Validate_OrgCode(mskAd_To, txtDescAd_To, sMsg, True) Then isFocusFrom = False: GoTo BEFORE_EXIT
   
STEP_OUT_ORG:
   
   If val(Replace(Replace(mskAd_From.Text, "-", ""), "_", "")) > val(Replace(Replace(mskAd_To.Text, "-", ""), "_", "")) Then
      Call GetResMsg(0, "ข้อมูลไม่ถูกต้อง " & Label_From & " มากกว่า " & Label_To, , vbExclamation, MSG_TITLE_EXCLAMATION)
      isFocusFrom = True
      GoTo BEFORE_EXIT
   End If
   
   Global_Validate_OrgCode_FromTo = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Global_Validate_OrgCode_FromTo")
   Err.Raise gErrhandler.LastErrNo, "Global_Validate_OrgCode_FromTo", gErrhandler.LastErrMsg
End Function

Private Sub SplitOrg_Code(ByVal pData As String, ByRef sOrgCode As String, ByRef sOrgSubCode As String)
   On Error GoTo ErrHandle

   Dim i As Integer

   sOrgCode = Mid$(pData, 1, 3)
   sOrgSubCode = Mid$(pData, 5, 2)

   sOrgCode = Replace(sOrgCode, "_", "0")
   sOrgSubCode = Replace(sOrgSubCode, "_", "0")

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SplitOrg_Code")
   Err.Raise gErrhandler.LastErrNo, "SplitOrg_Code", gErrhandler.LastErrMsg
End Sub

Public Function GetBudgetYear_DateRange(ByVal pBudgetYear As String, ByRef pStartDate As String, ByRef pEndDate As String) As Boolean
   On Error GoTo ErrHandle
   
   GetBudgetYear_DateRange = False
   
   If GetLenght(pBudgetYear) <> 4 Then
      MsgBox GetMsg(Invalid_Data, "ปีงบประมาณ"), vbExclamation, MSG_TITLE_EXCLAMATION
      GoTo BEFORE_EXIT
   End If
   
   pStartDate = "01/10/" & CInt(pBudgetYear) - 1
   pEndDate = "30/09/" & CInt(pBudgetYear)
   
   GetBudgetYear_DateRange = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetBudgetYear_DateRange")
   Err.Raise gErrhandler.LastErrNo, "GetBudgetYear_DateRange", gErrhandler.LastErrMsg
End Function

Public Function CloneCGridArray(marrFr As CgrdArray, marrTo As CgrdArray) As Boolean
   On Error GoTo ErrHandle

   Dim pData() As String
   Dim i As Long
   Dim j As Long
   ' ใช้เฉพาะ copy array ของ กริดเท่านั้น
   CloneCGridArray = False

   ReDim pData(marrFr.ColumnCount) As String
   Set marrTo = New CgrdArray
   Call marrTo.init(marrFr.ColumnCount)
   marrTo.Clear
   
   For i = 1 To marrFr.ItemCount
      ReDim pData(marrFr.ColumnCount) As String
      For j = 0 To marrFr.ColumnCount - 1
         pData(j) = marrFr(i, j)
      Next j
      marrTo.Add pData
   Next i
   
   CloneCGridArray = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CloneCGridArray")
   Err.Raise gErrhandler.LastErrNo, "CloneCGridArray", gErrhandler.LastErrMsg
End Function

Public Function CloneCGridArray_EX(mArr_Source As CgrdArray, mArr_Dest As CgrdArray, Optional ByRef oCloneCount As Long, Optional ByVal pOption As CloneOptions = OPT_ALL, Optional pColCmp As Long, Optional pValueCmp As String) As Boolean
   On Error GoTo ErrHandle

   Dim pData() As String
   Dim i As Long
   Dim j As Long

   ' ใช้เฉพาะ copy array ของ กริดเท่านั้น และ เฉพาะเงื่อนไขที่กำหนดเท่านั้น
   CloneCGridArray_EX = False

   ReDim pData(mArr_Source.ColumnCount) As String
   Set mArr_Dest = New CgrdArray
   Call mArr_Dest.init(mArr_Source.ColumnCount)
   mArr_Dest.Clear
   
   For i = 1 To mArr_Source.ItemCount
      ReDim pData(mArr_Source.ColumnCount) As String
      Select Case pOption
         Case CloneOptions.OPT_NULL
            If mArr_Source(i, pColCmp) = "" Then
               For j = 0 To mArr_Source.ColumnCount - 1
                  pData(j) = mArr_Source(i, j)
               Next j
               oCloneCount = oCloneCount + 1
               mArr_Dest.Add pData
            End If
         Case CloneOptions.OPT_NOT_NULL
            If mArr_Source(i, pColCmp) <> "" Then
               For j = 0 To mArr_Source.ColumnCount - 1
                  pData(j) = mArr_Source(i, j)
               Next j
               oCloneCount = oCloneCount + 1
               mArr_Dest.Add pData
            End If
         Case CloneOptions.OPT_EQUAL
            If mArr_Source(i, pColCmp) = pValueCmp Then
               For j = 0 To mArr_Source.ColumnCount - 1
                  pData(j) = mArr_Source(i, j)
               Next j
               oCloneCount = oCloneCount + 1
               mArr_Dest.Add pData
            End If
         Case CloneOptions.OPT_NOT_EQUAL
            If mArr_Source(i, pColCmp) <> pValueCmp Then
               For j = 0 To mArr_Source.ColumnCount - 1
                  pData(j) = mArr_Source(i, j)
               Next j
               oCloneCount = oCloneCount + 1
               mArr_Dest.Add pData
            End If
         Case CloneOptions.OPT_ALL
            If mArr_Source(i, pColCmp) <> pValueCmp Then
               For j = 0 To mArr_Source.ColumnCount - 1
                  pData(j) = mArr_Source(i, j)
               Next j
               oCloneCount = oCloneCount + 1
               mArr_Dest.Add pData
            End If
      End Select

   Next i
   
   CloneCGridArray_EX = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CloneCGridArray_EX")
   Err.Raise gErrhandler.LastErrNo, "CloneCGridArray_EX", gErrhandler.LastErrMsg
End Function

Public Function CountString(data As String, findstr As String) As Long
   On Error GoTo ErrHandle
   
   Dim isEndString As Boolean
   Dim i As Long
   Dim tmpstr As String
   Dim count As Long
   Dim findStrLen As Long
   isEndString = False
   i = 1
   findStrLen = Len(findstr)
   count = 0
   While Not isEndString
      tmpstr = Mid$(data, i, findStrLen)
      If tmpstr = findstr Then count = count + 1
      i = i + findStrLen
      If i > Len(data) Then isEndString = True
   Wend
   
BEFORE_EXIT:
   CountString = count
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CountString")
   Err.Raise gErrhandler.LastErrNo, "CountString", gErrhandler.LastErrMsg
End Function

Public Function CountThaiStringLength(ByVal pData As String) As Long
   On Error GoTo ErrHandle

   Dim strUpDown As String
   Dim arrStr() As String
   Dim i As Integer
   
   strUpDown = "ั|ิ|ี|ึ|ื|ุ|ู|่|้|๊|๋|็|์"
   arrStr = Split(strUpDown, "|")
   For i = 0 To UBound(arrStr)
      pData = Replace(pData, arrStr(0), "")
   Next i
   
   CountThaiStringLength = CLng(Len(pData))

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CountThaiStringLength")
   Err.Raise gErrhandler.LastErrNo, "CountThaiStringLength", gErrhandler.LastErrMsg
End Function

Public Function DrawDotUnderLine(mvsp As SVSP, strFormat As String, COL As Long, Optional adj_y As Long = 100)
   On Error GoTo ErrHandle

   Dim pCol() As Long
   Dim y1 As Double
   Dim tmpPen As String
      
   With mvsp
      tmpPen = .penStyle
      y1 = mvsp.currentY
         
      .penStyle = psDot
      .currentY = .currentY - adj_y
      Call DrawLineHorizonSpecial(mvsp, pCol(), strFormat, COL, COL)
         
      .currentY = y1
      .penStyle = tmpPen
      
   End With
      
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DrawDotUnderLine")
   Err.Raise gErrhandler.LastErrNo, "DrawDotUnderLine", gErrhandler.LastErrMsg
End Function

Public Function ChangeBudgetEquipType(Optional sBGEquipType As String = "")
   On Error GoTo ErrHandle

   If sBGEquipType = "" Then sBGEquipType = gCurrBudgetEquipType
   
   #If UAT_MODE = 1 Then
      If sBGEquipType = gBudgetType.NonGov_Code Then
         frmMain.ImgLogo.Picture = LoadResPicture(PICTURE_UAT_F, vbResBitmap)
      ElseIf sBGEquipType = gBudgetType.Gov_Code Then
         frmMain.ImgLogo.Picture = LoadResPicture(PICTURE_UAT_B, vbResBitmap)
      ElseIf sBGEquipType = "M" Then
         frmMain.ImgLogo.Picture = LoadResPicture(PICTURE_UAT_F, vbResBitmap)
      Else
         frmMain.ImgLogo.Picture = LoadResPicture(PICTURE_UAT_F, vbResBitmap)
      End If
   #Else
      If sBGEquipType = gBudgetType.NonGov_Code Then
         frmMain.ImgLogo.Picture = LoadResPicture(PICTURE_F, vbResBitmap)
      ElseIf sBGEquipType = gBudgetType.Gov_Code Then
         frmMain.ImgLogo.Picture = LoadResPicture(PICTURE_B, vbResBitmap)
      ElseIf sBGEquipType = "M" Then
         frmMain.ImgLogo.Picture = LoadResPicture(PICTURE_F, vbResBitmap)
      Else
         frmMain.ImgLogo.Picture = LoadResPicture(PICTURE_F, vbResBitmap)
      End If
      
   #End If
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ChangeBudgetEquipType")
   Err.Raise gErrhandler.LastErrNo, "ChangeBudgetEquipType", gErrhandler.LastErrMsg
End Function

Public Function Unformat_rate(val As String) As String
   On Error GoTo ErrHandle

   Dim s As Long
   s = 0
   
   If val = "" Then
      Unformat_rate = ""
   Else
      Unformat_rate = Format_Number(val, 2, False)
   End If
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Unformat_rate")
   Err.Raise gErrhandler.LastErrNo, "Unformat_rate", gErrhandler.LastErrMsg
End Function

Public Function Format_Rate(val As String, Optional bStep_1 As Boolean = False) As String
   On Error GoTo ErrHandle

   Dim s As Long
   s = -1
   If val = "" Or (Not bStep_1 And val = "0") Then s = 1
   
   Format_Rate = FormatNumberEx(val, , , , CDbl(s))

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Format_Rate")
   Err.Raise gErrhandler.LastErrNo, "Format_Rate", gErrhandler.LastErrMsg
End Function

Public Function ClearNewLine(sData As String) As String
   On Error GoTo ErrHandle

   sData = Replace(sData, vbNewLine, "")
   sData = Replace(sData, vbCr, "")
   sData = Replace(sData, vbLf, "")
   sData = Replace(sData, vbCrLf, "")
   sData = Replace(sData, vbTab, "")
   ClearNewLine = sData

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearNewLine")
   Err.Raise gErrhandler.LastErrNo, "ClearNewLine", gErrhandler.LastErrMsg
End Function

Public Function TruncDouble(ByVal dblVal As Double, Optional ByVal digit As Integer = 2) As Double
   TruncDouble = CDbl(Format_Number(CStr(dblVal), digit, False))
End Function

Public Function CompareDouble(ByVal dblData1 As Double, ByVal dblData2 As Double, Optional ByVal eComparison As Enum_Comparison = EQUAL, Optional ByVal iCompareDigit As Integer = 2) As Boolean
   On Error GoTo ErrHandle

   Dim dbl1 As Double
   Dim dbl2 As Double
   
   dbl1 = TruncDouble(dblData1, iCompareDigit)
   dbl2 = TruncDouble(dblData2, iCompareDigit)

   Select Case eComparison
      Case Enum_Comparison.EQUAL
         CompareDouble = (dbl1 = dbl2)
      Case Enum_Comparison.LESSER
         CompareDouble = (dbl1 < dbl2)
      Case Enum_Comparison.GREATER
         CompareDouble = (dbl1 > dbl2)
      Case Enum_Comparison.LESS_EQUAL
         CompareDouble = (dbl1 <= dbl2)
      Case Enum_Comparison.GREAT_EQUAL
         CompareDouble = (dbl1 >= dbl2)
   End Select

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CompareDouble")
   Err.Raise gErrhandler.LastErrNo, "CompareDouble", gErrhandler.LastErrMsg
End Function

Public Function ToDbl(sData As String) As Double
   On Error GoTo ErrHandle
   
   ToDbl = CDbl(UnFormat_Number(sData))
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ToDbl")
   Err.Raise gErrhandler.LastErrNo, "ToDbl", gErrhandler.LastErrMsg
End Function

Public Function ToThaiNumber(sData As String) As String
   On Error GoTo ErrHandle

   Dim tmpstr As String
   tmpstr = sData
   tmpstr = Replace(tmpstr, "1", "๑")
   tmpstr = Replace(tmpstr, "2", "๒")
   tmpstr = Replace(tmpstr, "3", "๓")
   tmpstr = Replace(tmpstr, "4", "๔")
   tmpstr = Replace(tmpstr, "5", "๕")
   tmpstr = Replace(tmpstr, "6", "๖")
   tmpstr = Replace(tmpstr, "7", "๗")
   tmpstr = Replace(tmpstr, "8", "๘")
   tmpstr = Replace(tmpstr, "9", "๙")
   tmpstr = Replace(tmpstr, "0", "๐")
   ToThaiNumber = tmpstr

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ToThaiNumber")
   Err.Raise gErrhandler.LastErrNo, "ToThaiNumber", gErrhandler.LastErrMsg
End Function

Public Function CheckNewPage(mvsp As SVSP, strFormat As String, strBody As String, Optional incrHei As Double = 0, Optional ByVal pAdjFormat As String = "") As Boolean
   On Error GoTo ErrHandle
   
   Dim isNewPage  As Boolean
   Dim txtHi As Double
   Dim mCol() As Long
   
   isNewPage = False
   With mvsp
      Call CalTable(mvsp, mCol, strFormat, strBody, txtHi, pAdjFormat)
      If txtHi + .currentY + incrHei + .MarginTop > .PageHeightBeforeNewPage Then
         .NewPage
         isNewPage = True
      End If
   End With
   
   CheckNewPage = isNewPage
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckNewPage")
   Err.Raise gErrhandler.LastErrNo, "CheckNewPage", gErrhandler.LastErrMsg
End Function

Public Function GetAddress(pSasc As SASc_5, lngSout As Long, enAddress As Enum_Address) As String
   On Error GoTo ErrHandle
   
   Dim strAddress As String
   Dim strAddrNo As String
   Dim strAddrMoo As String
   Dim strAddrBuilding As String
   Dim strAddrRoad As String
   Dim strAddrTumbon As String
   Dim strAddrAmphur As String
   Dim strAddrPostCode As String
   Dim strProvinceCode As String
   Dim strProvinceName As String
   
   strAddrNo = SASDGetValue(pSasc, lngSout, "ADDR_NO")
   strAddrMoo = SASDGetValue(pSasc, lngSout, "ADDR_MOO")
   strAddrBuilding = SASDGetValue(pSasc, lngSout, "ADDR_BUILDING")
   strAddrRoad = SASDGetValue(pSasc, lngSout, "ADDR_ROAD")
   strAddrTumbon = SASDGetValue(pSasc, lngSout, "ADDR_TUMBON")
   strAddrAmphur = SASDGetValue(pSasc, lngSout, "ADDR_AMPHUR")
   strAddrPostCode = SASDGetValue(pSasc, lngSout, "ADDR_POSTCODE")
   strProvinceCode = SASDGetValue(pSasc, lngSout, "PRV_CODE")
   strProvinceName = SASDGetValue(pSasc, lngSout, "PRV_NAME")
   
   If enAddress = FULL_ADDRESS Then
      strAddress = IIf(strAddrNo <> "", "เลขที่ " & strAddrNo, "") & IIf(strAddrMoo <> "", " หมู่ " & strAddrMoo, "") & IIf(strAddrBuilding <> "", " อาคาร" & strAddrBuilding, "") & IIf(strAddrRoad <> "", " ถนน" & strAddrRoad, "")
      
      If strProvinceCode = CONST_PROVINCE_CODE_BANGKOK Then
         strAddress = strAddress & IIf(strAddrTumbon <> "", " แขวง" & strAddrTumbon, "") & IIf(strAddrAmphur <> "", " เขต" & strAddrAmphur, "") & IIf(strProvinceName <> "", " " & strProvinceName, "")
      Else
         strAddress = strAddress & IIf(strAddrTumbon <> "", " ตำบล" & strAddrTumbon, "") & IIf(strAddrAmphur <> "", " อำเภอ" & strAddrAmphur, "") & IIf(strProvinceName <> "", " จังหวัด " & strProvinceName, "")
      End If
   ElseIf enAddress = ABBR_ADDRESS Then
      strAddress = IIf(strAddrNo <> "", "เลขที่ " & strAddrNo, "") & IIf(strAddrMoo <> "", " ม." & strAddrMoo, "") & IIf(strAddrBuilding <> "", " อาคาร" & strAddrBuilding, "") & IIf(strAddrRoad <> "", " ถ." & strAddrRoad, "")
      
      If strProvinceCode = CONST_PROVINCE_CODE_BANGKOK Then
         strAddress = strAddress & IIf(strAddrTumbon <> "", " แขวง" & strAddrTumbon, "") & IIf(strAddrAmphur <> "", " เขต" & strAddrAmphur, "") & IIf(strProvinceName <> "", " " & strProvinceName, "")
      Else
         strAddress = strAddress & IIf(strAddrTumbon <> "", " ต." & strAddrTumbon, "") & IIf(strAddrAmphur <> "", " อ." & strAddrAmphur, "") & IIf(strProvinceName <> "", " จ." & strProvinceName, "")
      End If
   End If
   
   strAddress = strAddress & IIf(strAddrPostCode <> "", " " & strAddrPostCode, "")
   
   GetAddress = strAddress
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetAddress")
   Err.Raise gErrhandler.LastErrNo, "GetAddress", gErrhandler.LastErrMsg
End Function

Public Function CheckHavePermission(ByVal pScreenID As String, ByVal pServiceCode As String) As Boolean
   On Error GoTo ErrHandle

   Dim i As Long
   Dim j As Long
   Dim Permission() As Type_Permission
   Dim blnRet As Boolean
   
   CheckHavePermission = False
   
   If Not CHECK_PERMISSION Then
      blnRet = True
      GoTo BEFORE_EXIT
   End If
   If Len(pScreenID) = 0 Then
      blnRet = True
      GoTo BEFORE_EXIT
   End If
   If Len(pServiceCode) = 0 Then
      blnRet = True
      GoTo BEFORE_EXIT
   End If

   If Not SEC_GetPermission(pScreenID, Permission) Then
      blnRet = False
      GoTo BEFORE_EXIT
   End If

   For i = 1 To UBound(Permission)
      If Permission(i).ObjectCode = pServiceCode Then
         If Permission(i).status = gPERMISSION_ENABLED Then
            blnRet = True
         End If
         
         Exit For
      End If
   Next i
   
   If i > UBound(Permission) Then
      blnRet = False
   End If
   
BEFORE_EXIT:
   CheckHavePermission = blnRet
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckHavePermission")
   Err.Raise gErrhandler.LastErrNo, "CheckHavePermission", gErrhandler.LastErrMsg
End Function

Public Function CheckScreenPermission(ByVal pScreenID As String, ByVal pServiceCode As String, Optional ByVal pDetailMsg As String = "") As Boolean
   On Error GoTo ErrHandle

   CheckScreenPermission = False
   
   If Not CheckHavePermission(pScreenID, pServiceCode) Then
      Call MsgBox(GetMsg(No_Permission, pDetailMsg), vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   
   CheckScreenPermission = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckScreenPermission")
   Err.Raise gErrhandler.LastErrNo, "CheckScreenPermission", gErrhandler.LastErrMsg
End Function

Public Function WhereIN(ByVal pValue As Variant, ParamArray pValueIn() As Variant) As Boolean
   On Error GoTo ErrHandle

   Dim value As Variant
   For Each value In pValueIn
      If pValue = value Then
         WhereIN = True
      End If
   Next value

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "WhereIN")
   Err.Raise gErrhandler.LastErrNo, "WhereIN", gErrhandler.LastErrMsg
End Function

Public Function IsCtrlEnter(KeyCode As Integer, Shift As Integer) As Boolean
   On Error GoTo ErrHandle

   IsCtrlEnter = ((Shift And 7) = vbCtrlMask) And (KeyCode = vbKeyReturn)

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "IsCtrlEnter")
   Err.Raise gErrhandler.LastErrNo, "IsCtrlEnter", gErrhandler.LastErrMsg
End Function

Public Function PadString(strSource As String, lPadLen As Long, Optional PadChar As String = " ") As String
    PadString = String(lPadLen, left(PadChar, 1))
    Mid(PadString, 1, Len(strSource)) = strSource
End Function



Public Sub CtrlSetFocus(ctrl As control)
On Error GoTo ErrHandle

   If ctrl.Visible And ctrl.enabled Then
      ctrl.SetFocus
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CtrlSetFocus")
   Err.Raise gErrhandler.LastErrNo, "CtrlSetFocus", gErrhandler.LastErrMsg
End Sub

Public Sub CtrlSetFocusFromTo(ctrlFrom As control, ctrlTo As control, enErrType As Enum_ErrorType)
On Error GoTo ErrHandle

   Select Case enErrType
      Case ERR_TYPE_FROM
         Call CtrlSetFocus(ctrlFrom)
      Case ERR_TYPE_TO
         Call CtrlSetFocus(ctrlTo)
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetFocusFromTo")
   Err.Raise gErrhandler.LastErrNo, "SetFocusFromTo", gErrhandler.LastErrMsg
End Sub

Public Function EmsValidate_BudgetYear(ByVal pData As String, Optional pCaption As String = "ปีงบประมาณ", Optional ByVal isRequire As Boolean = False) As Boolean
On Error GoTo ErrHandle

   If pData = "" And Not isRequire Then
      EmsValidate_BudgetYear = True
      GoTo BEFORE_EXIT
   End If
   
   If Not EmsValidate_Lengh(pData, pCaption, 4, 4, isRequire) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not IsNumeric(pData) Then
      MsgBox GetMsg(Invalid_Data, pCaption, " [ต้องเป็นตัวเลขเท่านั้น]"), vbExclamation, MSG_TITLE_EXCLAMATION
      GoTo BEFORE_EXIT
   End If
   
   If val(pData) < 2550 Or val(pData) > 2575 Then
      MsgBox GetMsg(Invalid_Data, pCaption, " [ต้องอยู่ระหว่างปี 2550 - 2575]"), vbExclamation, MSG_TITLE_EXCLAMATION
      GoTo BEFORE_EXIT
   End If
   
   EmsValidate_BudgetYear = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EmsValidate_BudgetYear")
   Err.Raise gErrhandler.LastErrNo, "EmsValidate_BudgetYear", gErrhandler.LastErrMsg
End Function

Public Function EmsValidate_Lengh(ByVal pData As String, ByVal pCaption As String, pMinLengh As Long, pMaxLengh As Long, Optional ByVal isRequire As Boolean = False, Optional ByVal isTrim As Boolean = True) As Boolean
On Error GoTo ErrHandle
   
   EmsValidate_Lengh = False
   
   If isTrim Then
      pData = Trim$(pData)
   End If
   
   If Len(pData) = 0 And Not isRequire Then
      EmsValidate_Lengh = True
      GoTo BEFORE_EXIT
   End If
   
   If pData = "" Then
      MsgBox GetMsg(Missing_Data, pCaption), vbExclamation, MSG_TITLE_EXCLAMATION
      GoTo BEFORE_EXIT
   End If
   
   If pMinLengh = pMaxLengh Then
      If Len(pData) <> pMinLengh Then
         MsgBox GetMsg(Invalid_Data, pCaption, " [ต้องเท่ากับ " & pMinLengh & " ตัวอักษร]"), vbExclamation, MSG_TITLE_EXCLAMATION
         GoTo BEFORE_EXIT
      End If
   Else
      If Len(pData) < pMinLengh Then
         MsgBox GetMsg(Invalid_Data, pCaption, " [ต้องไม่น้อยกว่า " & pMinLengh & " ตัวอักษร]"), vbExclamation, MSG_TITLE_EXCLAMATION
         GoTo BEFORE_EXIT
      End If
      
      If Len(pData) > pMaxLengh Then
         MsgBox GetMsg(Invalid_Data, pCaption, " [ต้องไม่เกิน " & pMaxLengh & " ตัวอักษร]"), vbExclamation, MSG_TITLE_EXCLAMATION
         GoTo BEFORE_EXIT
      End If
   End If
   
   EmsValidate_Lengh = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EmsValidate_Lengh")
   Err.Raise gErrhandler.LastErrNo, "EmsValidate_Lengh", gErrhandler.LastErrMsg
End Function

Public Function EmsValidate_Org(ByRef pData As String, ByVal pCaption As String, Optional ByVal isRequire As Boolean = False, Optional ByVal isShowMsg As Boolean = True) As Boolean
On Error GoTo ErrHandle
   
   EmsValidate_Org = False
   
   If Not isRequire Then
      If pData = gConstOrgFormat Then
         EmsValidate_Org = True
         GoTo BEFORE_EXIT
      End If
   End If
   
   If pData = gConstOrgFormat Then
     If isShowMsg Then MsgBox GetMsg(Missing_Data, pCaption), vbExclamation, MSG_TITLE_EXCLAMATION
     GoTo BEFORE_EXIT
   End If
   
   pData = Replace(pData, "_", "0")
   
   If Len(Replace(Replace(pData, "-", ""), "_", "")) < 5 Then
     If isShowMsg Then MsgBox GetMsg(Invalid_Data, pCaption), vbExclamation, MSG_TITLE_EXCLAMATION
     GoTo BEFORE_EXIT
   End If
   
   EmsValidate_Org = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EmsValidate_Org")
   Err.Raise gErrhandler.LastErrNo, "EmsValidate_Org", gErrhandler.LastErrMsg
End Function

Public Function EmsValidate_Org_Ex(mskOrgCode As MaskEdBox, txtOrgName As SmartTextBox, ByVal pCaption As String, Optional ByVal isRequire As Boolean = True) As Boolean
On Error GoTo ErrHandle
   
   EmsValidate_Org_Ex = False
   
   If Not isRequire Then
      If mskOrgCode.Text = gConstOrgFormat Then
         EmsValidate_Org_Ex = True
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not EmsValidate_Org(mskOrgCode.Text, pCaption, True) Then
      GoTo BEFORE_EXIT
   End If
   
   If Len(mskOrgCode.tag) = 0 Then
      If Not Global_GetOrg_ID(mskOrgCode, txtOrgName, pCaption) Then
         GoTo BEFORE_EXIT
      End If
   End If
   
   EmsValidate_Org_Ex = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EmsValidate_Org_Ex")
   Err.Raise gErrhandler.LastErrNo, "EmsValidate_Org_Ex", gErrhandler.LastErrMsg
End Function

Public Function EmsValidate_Org_FromTo(ByVal pDataFrom As String, _
                                                                                    ByVal pDataTo As String, _
                                                                                    ByVal pCaptionFrom As String, _
                                                                                    ByVal pCaptionTo As String, _
                                                                                    Optional ByVal isRequireFrom As Boolean = False, _
                                                                                    Optional ByVal isRequireTo As Boolean = False, _
                                                                                    Optional ByRef pErrType As Enum_ErrorType) As Boolean
On Error GoTo ErrHandle
   
   EmsValidate_Org_FromTo = False
   
   If Not isRequireTo Then
      If pDataTo = gConstOrgFormat Then
         If Not EmsValidate_Org(pDataFrom, pCaptionFrom, isRequireFrom) Then
            pErrType = Enum_ErrorType.ERR_TYPE_FROM
            GoTo BEFORE_EXIT
         End If
         
         EmsValidate_Org_FromTo = True
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not EmsValidate_Org(pDataFrom, pCaptionFrom, True) Then
      pErrType = Enum_ErrorType.ERR_TYPE_FROM
      GoTo BEFORE_EXIT
   End If
   
   If Not EmsValidate_Org(pDataTo, pCaptionTo, True) Then
      pErrType = Enum_ErrorType.ERR_TYPE_TO
      GoTo BEFORE_EXIT
   End If
   
   If pDataFrom > pDataTo Then
      MsgBox "ข้อมูล" & pCaptionFrom & " มากกว่า " & pCaptionTo & " โปรดระบุใหม่", vbExclamation, MSG_TITLE_EXCLAMATION
      pErrType = Enum_ErrorType.ERR_TYPE_FROM
      GoTo BEFORE_EXIT
   End If
   
   EmsValidate_Org_FromTo = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EmsValidate_Org_FromTo")
   Err.Raise gErrhandler.LastErrNo, "EmsValidate_Org_FromTo", gErrhandler.LastErrMsg
End Function

Public Function EmsValidate_Org_FromTo_Ex(mskOrgCodeFrom As MaskEdBox, _
                                                                                          txtOrgNameFrom As SmartTextBox, _
                                                                                          mskOrgCodeTo As MaskEdBox, _
                                                                                          txtOrgNameTo As SmartTextBox, _
                                                                                          ByVal pCaptionFrom As String, _
                                                                                          ByVal pCaptionTo As String, _
                                                                                          Optional ByVal isRequireFrom As Boolean = False, _
                                                                                          Optional ByVal isRequireTo As Boolean = False, _
                                                                                          Optional ByRef pErrType As Enum_ErrorType) As Boolean
On Error GoTo ErrHandle
   
   EmsValidate_Org_FromTo_Ex = False
   
   If Not EmsValidate_Org_FromTo(mskOrgCodeFrom.Text, mskOrgCodeTo.Text, pCaptionFrom, pCaptionTo, isRequireFrom, isRequireTo, pErrType) Then
      GoTo BEFORE_EXIT
   End If
   
   If mskOrgCodeFrom.Text <> gConstOrgFormat Then
      If Len(mskOrgCodeFrom.tag) = 0 Then
         If Not Global_GetOrg_ID(mskOrgCodeFrom, txtOrgNameFrom, pCaptionFrom) Then
            pErrType = Enum_ErrorType.ERR_TYPE_FROM
            GoTo BEFORE_EXIT
         End If
      End If
   End If
   
   If mskOrgCodeTo.Text <> gConstOrgFormat Then
      If Len(mskOrgCodeTo.tag) = 0 Then
         If Not Global_GetOrg_ID(mskOrgCodeTo, txtOrgNameTo, pCaptionTo) Then
            pErrType = Enum_ErrorType.ERR_TYPE_TO
            GoTo BEFORE_EXIT
         End If
      End If
   Else
      If mskOrgCodeFrom.Text <> gConstOrgFormat Then
         mskOrgCodeTo.Text = mskOrgCodeFrom.Text
         txtOrgNameTo.Text = txtOrgNameFrom.Text
         mskOrgCodeTo.tag = mskOrgCodeFrom.tag
      End If
   End If
   
   EmsValidate_Org_FromTo_Ex = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EmsValidate_Org_FromTo_Ex")
   Err.Raise gErrhandler.LastErrNo, "EmsValidate_Org_FromTo_Ex", gErrhandler.LastErrMsg
End Function
