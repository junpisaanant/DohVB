Attribute VB_Name = "modConstants_acc"
Option Explicit

Public Const FLAG_Y = "Y"
Public Const FLAG_N = "N"

Public Const gConstAccount = "___-_-_____-_"
Public Const gConstAccountFormat = "###-#-#####-#"

Public Const gConstAccount_GSB = "_-___-____-____"
Public Const gConstAccountFormat_GSB = "#-###-####-####"

Public Const gConstAccount_UnFormat = "_______________"
Public Const gConstAccountFormat_UnFormat = "###############"

Public Const gConstBorrowDocNo = "บย.___/____/___"
Public Const gConstBorrowDocNoFormat = "บย.###/####/###"

Public Const gConstRVDocNo = "บส.___/____/___"
Public Const gConstRVDocNoFormat = "บส.###/####/###"

Public Const ALL As String = "A"
Public Const ALL_DESC As String = "ทั้งหมด"

Public Const STATUS_NORMAL As String = "Y"
Public Const STATUS_CANCEL As String = "N"
Public Const STATUS_NORMAL_DESC As String = "ปกติ"
Public Const STATUS_CANCEL_DESC As String = "ยกเลิก"

Public Const PROVINCE_CODE_BANGKOK As String = "P2"

Public Const CATEGORY_NAME_1 = "สินทรัพย์"
Public Const CATEGORY_NAME_2 = "หนี้สิน"
Public Const CATEGORY_NAME_3 = "ทุน"
Public Const CATEGORY_NAME_4 = "รายได้"
Public Const CATEGORY_NAME_5 = "ค่าใช้จ่าย"

Public Const CATEGORY_ID_1 = "1"
Public Const CATEGORY_ID_2 = "2"
Public Const CATEGORY_ID_3 = "3"
Public Const CATEGORY_ID_4 = "4"
Public Const CATEGORY_ID_5 = "5"

Public Const EXAMINE_STATUS_W = "W"
Public Const EXAMINE_STATUS_R = "R"
Public Const EXAMINE_STATUS_S = "S"
Public Const EXAMINE_STATUS_N = "N"
Public Const EXAMINE_STATUS_A = "A"

Public Const EXAMINE_STATUS_W_DESC = "รอการตรวจสอบ"
Public Const EXAMINE_STATUS_R_DESC = "ส่งกลับ"
Public Const EXAMINE_STATUS_S_DESC = "ตรวจสอบแล้ว"
Public Const EXAMINE_STATUS_N_DESC = "ยังไม่ปิดบัญชี"
Public Const EXAMINE_STATUS_A_DESC = "ทั้งหมด"

Public Const CHEQUE_STAGE_CREATE = "C"     'จัดทำเช็ค
Public Const CHEQUE_STAGE_SIGNED = "S"      'ลงนาม
Public Const CHEQUE_STAGE_PAID = "P"             'จ่ายเช็ค
Public Const CHEQUE_STAGE_CASHED = "H"    'ขึ้นเงินแล้ว
Public Const CHEQUE_STAGE_GFMIS_PAID = "G"               'บันทึกจ่ายในระบบ GFMIS
Public Const CHEQUE_STAGE_ALL = "A"               'ทั้งหมด

Public Const CHEQUE_STATUS_Y = "Y"              'ปกติ
Public Const CHEQUE_STATUS_N = "N"             'ยกเลิก
Public Const CHEQUE_STATUS_A = "A"              'ทั้งหมด

Public Const CHEQUE_STATUS_Y_DESC = "ปกติ"
Public Const CHEQUE_STATUS_N_DESC = "ยกเลิก"

Public Const CHEQUE_ORDER_BY_1 = "1"         'เรียงตามเลขที่เช็ค
Public Const CHEQUE_ORDER_BY_2 = "2"         'เรียงตามวันที่เช็ค และเลขที่เช็ค

Public Const CHEQUE_CANCEL_TYPE_1 = "1"   'หาย
Public Const CHEQUE_CANCEL_TYPE_2 = "2"   'หมดอายุ
Public Const CHEQUE_CANCEL_TYPE_3 = "3"   'ไม่มารับภายในกำหนด
Public Const CHEQUE_CANCEL_TYPE_4 = "4"   'อื่นๆ

Public Const REQUEST_TYPE_1 = "1"               'เบิกจ่ายตรงฯ
Public Const REQUEST_TYPE_2 = "2"               'เบิกจ่ายผ่านฯ
Public Const REQUEST_TYPE_ALL = "A"         'ทั้งหมด
Public Const REQUEST_TYPE_1_DESC = "เบิกจ่ายตรงฯ"
Public Const REQUEST_TYPE_2_DESC = "เบิกจ่ายผ่านฯ"

Public Const REQUEST_STATUS_Y = "Y"       'ปกติ
Public Const REQUEST_STATUS_N = "N"       'ยกเลิก
Public Const REQUEST_STATUS_A = "A"       'ทั้งหมด

Public Const REF_NO_OPTION_1 = "1"              'ยังไม่ได้บันทึกเลขที่อ้างอิงใดๆ
Public Const REF_NO_OPTION_2 = "2"              'บันทึกเลขที่อ้างอิง SAP R/3 แล้ว
Public Const REF_NO_OPTION_3 = "3"              'บันทึกเลขที่อ้างอิงการโอนแล้ว
Public Const REF_NO_OPTION_A = "A"             'ทั้งหมด

Public Const REF_REQUEST_FLAG_Y = "Y"   'อ้างอิงฎีกา
Public Const REF_REQUEST_PV = "P"  'อ้างอิงใบสำคัญจ่าย
Public Const REF_REQUEST_FLAG_N = "N"  'ไม่อ้างอิงฎีกา

Public Const REF_CHEQUE_FLAG_0 = "0"      'จัดทำเช็คใบใหม่
Public Const REF_CHEQUE_FLAG_1 = "1"      'อ้างอิงเช็คระบบเบิกจ่ายเงิน
Public Const REF_CHEQUE_FLAG_2 = "2"      'อ้างอิงเช็คจากการรับชำระ
Public Const REF_CHEQUE_FLAG_3 = "3"      'กรณีอ้างอิงฎีกา
Public Const REF_CHEQUE_FLAG_4 = "4"      'กรณีอ้างอิงใบสำคัญจ่าย
Public Const REF_CHEQUE_FLAG_5 = "5"      'กรณีอ้างอิงเช็คเงินคืน

Public Const REF_NO_TYPE_LOADED = "L"
Public Const REF_NO_TYPE_TRANSFERRED = "T"

Public Const SET_VALUE_FLAG_Y = "Y"
Public Const SET_VALUE_FLAG_N = "N"

Public Const PV_TYPE_1 = "1"  'รวม พ.1-28
Public Const PV_TYPE_2 = "2"  'เงินยืมฯ
Public Const PV_TYPE_3 = "3"  'เงินค่าจ้างฯ
Public Const PV_TYPE_4 = "4"  'อื่นๆ

Public Const SELLER_RECEIPT_TYPE_V = "V"  'ใบเสร็จรับเงิน/ใบกำกับภาษี
Public Const SELLER_RECEIPT_TYPE_N = "N"  'ใบเสร็จรับเงิน


'/*ประเภทสมุดบัญชีธนาคาร*/
Public Const BOOK_BANK_TYPE_S = "S"           '   /* ประเภทสมุดบัญชีธนาคาร  ออมทรัพย์ - เงินเดือนลูกจ้าง */
Public Const BOOK_BANK_TYPE_M = "M"            ' /* ประเภทสมุดบัญชีธนาคาร  ออมทรัพย์ - เงินทดรองจ่าย    */
Public Const BOOK_BANK_TYPE_C = "C"      '  /* ประเภทสมุดบัญชีธนาคาร  กระแสรายวัน GFMIS            */"
Public Const BOOK_BANK_TYPE_E = "E"      '  /* ประเภทสมุดบัญชีธนาคาร  เงินฝากกระทรวงการคลัง        */"
Public Const BOOK_BANK_TYPE_T = "T"      '  /* ประเภทสมุดบัญชีธนาคาร  เงินฝากคลังจังหวัด           */"
Public Const BOOK_BANK_TYPE_O = "O"      '  /* ประเภทสมุดบัญชีธนาคาร  เงินฝากธนาคารออมสิน          */"
Public Const BOOK_BANK_TYPE_K = "K"       '  /* ประเภทสมุดบัญชีธนาคาร  กระแสรายวัน KTB Corp. Online            */"

Public Const BOOK_BANK_TYPE_S_NAME = "กระแสรายวัน - เงินเดือนลูกจ้าง"
Public Const BOOK_BANK_TYPE_M_NAME = "ออมทรัพย์ - เงินทดรองจ่าย"
Public Const BOOK_BANK_TYPE_C_NAME = "กระแสรายวัน GFMIS"
Public Const BOOK_BANK_TYPE_E_NAME = "เงินฝากกระทรวงการคลัง"
Public Const BOOK_BANK_TYPE_T_NAME = "เงินฝากคลังจังหวัด"
Public Const BOOK_BANK_TYPE_O_NAME = "เงินฝากธนาคารออมสิน"
Public Const BOOK_BANK_TYPE_K_NAME = "กระแสรายวัน KTB Corp. Online"

Public Const ORG_SEARCH_IN_ALL_ACC = "หน่วยงานภายในกรมทางหลวงทั้งหมด"
Public Const ORG_SEARCH_IN_REGION_ACC = "สำนักและหน่วยงานในสังกัด"
Public Const ORG_SEARCH_IN_PROVINCE_ACC = "แขวงและหน่วยงานในสังกัด"
Public Const ORG_SEARCH_EX_ACC = "หน่วยงานภายนอกกรมทางหลวง"

Public Const ACCR_REMARK = "หมายเหตุประกอบงบการเงินเป็นส่วนหนึ่งของงบการเงินนี้"

Public Const WHERE_ONLY_CENTER_ORG = "Y"
Public Const WHERE_ONLY_NOT_CENTER_ORG = "N"
Public Const WHERE_ALL_ORG = "A"
Public Const WHERE_ORG_POLL = "P"

Public Const TEXTBOX_MARGIN_LV1 = 35
Public Const TEXTBOX_MARGIN_LV2 = 70
Public Const TEXTBOX_MARGIN_LV3 = 105

Public Const GRID_ROW_HEADER_WIDTH = 300

'##### CLASS EXPENSE #####
Public Enum EXPENSE_DAT
   C_ID = 0
   C_CODE
   C_NAME
   C_AVAILABLE_AMT
   
   C_BUDGET_YEAR
   C_EXP_NAME_ABBR
   C_BUDGET_TYPE
   C_STATUS
   C_FROM_MIS_FLAG
   C_USE_FLAG
   
   C_EXP_GROUP_ID
   C_EXP_GROUP_NAME
   
   C_COUNT
End Enum

'##### CLASS EXPENSE #####
Public Enum EXPENSE_GROUP_DAT
   C_EXP_GROUP_ID = 0
   C_EXP_GROUP_NAME
   C_BUDGET_TYPE
   C_BUDGET_TYPE_NAME
   C_ORDER_NO
   C_STATUS
   C_COUNT
End Enum



'##### ส่งข้อมูลไปหน้าลงบัญชี ######
Public Enum PAGEDAT
   C_RECEIVE_DATE = 0
   C_RECEIVE_DOC_NO
   C_BUDGET_YEAR
   C_DESC
   C_TOTAL_AMT
   C_FLAG
   C_REMARK
   C_COUNT
End Enum

Public Enum Enum_DateCompare
   DATECMP_GREATER
   DATECMP_LESSER
   DATECMP_EQUAL
   DATECMP_EQUAL_GREATER
   DATECMP_EQUAL_LESSER
   DATECMP_NOT_EQUAL
End Enum

Public Enum Enum_OffMatData
   C_OFFICE_MAT_ID = 0
   C_OFFICE_MAT_TYPE_NAME
   C_OFFICE_MAT_CODE
   C_OFFICE_MAT_NAME
   C_UNIT_SHORT_NAME
   C_OFFICE_MAT_MAKE_NAME
   C_OFFICE_MAT_SIZE
   C_UPPER_LIMIT
   C_LOWER_LIMIT
   C_REMARK
   C_STATUS
   C_OFFICE_MAT_TYPE_ID
   C_OFFICE_MAT_TYPE_CODE
   C_UNIT_ID
   C_UNIT_CODE
   C_UNIT_NAME
   C_OFFICE_MAT_MAKE_ID
   C_OFFICE_MAT_MAKE_CODE
   C_COUNT
End Enum

Public Enum Enum_OffMatInvData
   C_OFFICE_MAT_ID = 0
   C_OFFICE_MAT_CODE
   C_OFFICE_MAT_NAME
   C_OFFICE_MAT_TYPE_ID
   C_OFFICE_MAT_TYPE_CODE
   C_OFFICE_MAT_TYPE_NAME
   C_UNIT_ID
   C_UNIT_CODE
   C_UNIT_SHORT_NAME
   C_UNIT_NAME
   C_OFFICE_MAT_MAKE_ID
   C_OFFICE_MAT_MAKE_CODE
   C_OFFICE_MAT_MAKE_NAME
   C_OFFICE_MAT_SIZE
   C_LOWER_LIMIT
   C_UPPER_LIMIT
   C_REMARK
   C_STATUS
   C_WARE_HOUSE
   C_LAST_JOURNAL
   C_BAL_FORWARD
   C_AVAILABLE_STOCK
   C_TOTAL_STOCK
   C_IN_OUT_STOCK
   C_NONE_IN_OUT_STOCK
   C_INV_REMARK
   C_INV_STATUS
   C_CREATE_USER
   C_CREATE_DATETIME
   C_UPDATE_USER
   C_UPDATE_DATETIME
   C_COUNT
End Enum

Public Const ACC153_FLAG_APPROVE = "A"
Public Const ACC153_FLAG_CANCEL = "C"

Public Const STEP_FLAG_ALL = ""
Public Const STEP_FLAG_ALL_DESC = "ทั้งหมด"
Public Const STEP_FLAG_M = "M"
Public Const STEP_FLAG_M_DESC = "จัดทำเอกสาร"
Public Const STEP_FLAG_A = "A"
Public Const STEP_FLAG_A_DESC = "ออกเลขแล้ว"

'##### PAGE CODE OF A1 #####
Public Const gCase_CENTER_BUDGET = "ACCS131"
Public Const gCase_BRANCH_BUDGET = "ACCS133"

Public Const CONST_TEXT_DOC_STAGE_D = "ร่าง"
Public Const CONST_TEXT_DOC_STAGE_S = "ส่งส่วนกลาง"
Public Const CONST_TEXT_DOC_STAGE_R = "ส่วนกลางรับแล้ว"
Public Const CONST_TEXT_DOC_STAGE_A = "อนุมัติ"
Public Const CONST_TEXT_DOC_STAGE_C = "ไม่อนุมัติ"

Public Const CONST_TEXT_DOC_STATUS_ADJ_DRAFT As String = "จัดทำเอกสาร"
Public Const CONST_TEXT_DOC_STATUS_ADJUSTED As String = "ปรับยอดแล้ว"

Public Const CONST_DOC_STATUS_ADJ_DRAFT As String = "O"
Public Const CONST_DOC_STATUS_ADJUSTED As String = "C"

Public Const CONST_ADJUST_TYPE_R As String = "R"
Public Const CONST_ADJUST_TYPE_P As String = "P"

Public Const CONST_TEXT_ADJUST_TYPE_R As String = "รับ"
Public Const CONST_TEXT_ADJUST_TYPE_P As String = "จ่าย"

Public Const CONST_STAGE_SENT_TO_CENTER = "S"
Public Const CONST_STAGE_CENTER_RECIEVED = "R"
Public Const CONST_STAGE_DRAFT_DOCUMENT = "D"
Public Const CONST_STAGE_APPROVE_DOCUMENT = "A"
Public Const CONST_STAGE_NOT_APPR_DOC = "C"

Public Const CONST_END_OF_YEAR_TEXT = "สิ้นปี"
Public Const CONST_END_OF_YEAR_FLAG = "Y"
Public Const CONST_MID_OF_YEAR_TEXT = "ระหว่างปี"
Public Const CONST_MID_OF_YEAR_FLAG = "N"
Public Const CONST_CROSS_YEAR_TEXT = "ข้ามปี"
Public Const CONST_CROSS_YEAR_FLAG = "C"

Public Const CONST_BUDGET_TYPE_P = "P"
Public Const CONST_BUDGET_TYPE_O = "O"
Public Const CONST_BUDGET_TYPE_I = "I"
Public Const CONST_BUDGET_TYPE_H = "H"
Public Const CONST_BUDGET_TYPE_E = "E"
Public Const CONST_TEXT_BUDGET_TYPE_P = "งบบุคลากร"
Public Const CONST_TEXT_BUDGET_TYPE_O = "งบดำเนินงาน"
Public Const CONST_TEXT_BUDGET_TYPE_I = "งบลงทุน"
Public Const CONST_TEXT_BUDGET_TYPE_H = "งบลงทุนอื่น"
Public Const CONST_TEXT_BUDGET_TYPE_E = "งบรายจ่ายอื่น"

Public Const CONST_PAY_TYPE_N = "N"       ' ***** จ่ายครั้งเดียว
Public Const CONST_PAY_TYPE_P = "P"       ' ***** จ่ายเป็นงวด

Public Enum enum_Chkbox
UN_CHECK = 0
check
End Enum

Public Enum enum_TEXTBOX_FORMAT
   FORMAT_16DIGIT = 0
   FORMAT_9DIGIT
End Enum

Public Enum enum_ValidateType
   VALIDATE_GET
   VALIDATE_INSERT
   VALIDATE_UPDATE
   VALIDATE_CONFIRM
End Enum

Public Enum enum_NumberHasCommaFormat
   FORMAT_6_DIGIT
   FORMAT_10_DIGIT
   FORMAT_14_DIGIT
End Enum

Public Const gConstFormat_6 = "999999"

Public Const gMaxLengthEQTypeCode = 2
Public Const gMaxLengthUsefulLifeYear = 2
Public Const gMaxLengthBudgetYear = 4
Public Const gMaxLengthSupplierCode = 4
Public Const gMaxLengthMatMakeCode = 5
Public Const gMaxLenghtOrgCodeFormat = 6
Public Const gMaxLengthDocNo = 20
Public Const gMaxLengthAccCode = 20
Public Const gMaxLengthUsername = 32
Public Const gMaxLengthName50 = 50
Public Const gMaxLengthName = 100

Public Const gMaxLengthRemark50 = 50
Public Const gMaxLengthRemark100 = 100
Public Const gMaxLengthRemark250 = 250

Public Const gNotSet = 255

Public Const AUDIT_LOG_P2ACC1 = "P2ACC1"
Public Const AUDIT_LOG_P2ACC2 = "P2ACC2"
Public Const AUDIT_LOG_P2ACC3 = "P2ACC3"
Public Const AUDIT_LOG_P2ACC4 = "P2ACC4"
Public Const AUDIT_LOG_P2ACC5 = "P2ACC5"

Public Const AUDIT_LOG_DELETE = "1"
Public Const AUDIT_LOG_CANCEL = "2"
Public Const AUDIT_LOG_ADD = "3"
Public Const AUDIT_LOG_EDIT = "4"
Public Const AUDIT_LOG_APPROVE = "5"

Public Const AUDIT_LOG_DELETE_DESC = "ลบข้อมูล"
Public Const AUDIT_LOG_CANCEL_DESC = "ยกเลิกรายการ/ยกเลิกอนุมัติ"
Public Const AUDIT_LOG_ADD_DESC = "เพิ่มข้อมูล"
Public Const AUDIT_LOG_EDIT_DESC = "แก้ไขข้อมูล"
Public Const AUDIT_LOG_APPROVE_DESC = "อนุมัติ"

Public Const TASK_VOUCHER As String = "VL"
Public Const TASK_RECEIPT As String = "RC"
Public Const TASK_CHEQUE As String = "CQ"
Public Const TASK_INS_REC As String = "RV"
Public Const TASK_RV_CHEQUE As String = "RQ"
Public Const TASK_BANK_TRANSF As String = "TF"

Public Const TASK_VOUCHER_DESC As String = "บันทึกใบรับใบสำคัญ"
Public Const TASK_RECEIPT_DESC As String = "นำฝากเงินจากใบเสร็จรับเงิน"
Public Const TASK_CHEQUE_DESC As String = "นำฝากเช็คการรับชำระ"
Public Const TASK_INS_REC_DESC As String = "บันทึกใบเสร็จรับเงิน (ที่ระบบรายได้และนำส่งเงิน)"
Public Const TASK_RV_CHEQUE_DESC As String = "บันทึกรับเงินคืน (จากการขอถอนคืน)"
Public Const TASK_RV_BANK_TRANSF_DESC As String = "บันทึกโอนเงิน"

'------------ A3 --------------
Public Const BORROW_STATUS_ARREARS_FLAG As String = "A"
Public Const BORROW_STATUS_ELAPSE_FLAG As String = "E"
Public Const BORROW_STATUS_COMPLETE_FLAG As String = "C"
Public Const BORROW_STATUS_CANCEL_FLAG As String = "N"

Public Const BORROW_STATUS_ARREARS_FLAG_DESC As String = "สัญญาที่ยังส่งคืนไม่ครบ"
Public Const BORROW_STATUS_ELAPSE_FLAG_DESC As String = "สัญญาที่เกินกำหนดส่งคืน"
Public Const BORROW_STATUS_COMPLETE_FLAG_DESC As String = "สัญญาที่คืนเงินครบแล้ว"
Public Const BORROW_STATUS_CANCEL_FLAG_DESC As String = "สัญญาที่ถูกยกเลิก"


'------------ A4 --------------
Public Const CONST_BUILDING_UNIT_NAME As String = "หลัง"

Public Const A4_DOC_TYPE_01 = "01"
Public Const A4_DOC_TYPE_02 = "02"
Public Const A4_DOC_TYPE_03 = "03"

Public Const A4_DOC_TYPE_01_DESC = "ใบส่งพัสดุและการโอนย้ายเครื่องจักร - ยานพาหนะ (พ.1-26)"
Public Const A4_DOC_TYPE_02_DESC = "ใบสั่งซื้อ/สั่งจ้าง (พ.1-28)"
Public Const A4_DOC_TYPE_03_DESC = "สัญญาซื้อขาย"

Public Const A4_DOC_STATUS_O = "O"
Public Const A4_DOC_STATUS_S = "S"
Public Const A4_DOC_STATUS_C = "C"
Public Const A4_DOC_STATUS_N = "N"

Public Const A4_DOC_STATUS_O_DESC = "จัดทำเอกสาร"
Public Const A4_DOC_STATUS_S_DESC = "ส่งข้อมูล (รอการยืนยัน)"
Public Const A4_DOC_STATUS_C_DESC = "ยืนยันปรับปรุงแล้ว"
Public Const A4_DOC_STATUS_N_DESC = "ไม่อนุมัติให้ปรับปรุง"

Public Const A4_SERVICE_OPTION_O = "O"
Public Const A4_SERVICE_OPTION_B = "B"
Public Const A4_SERVICE_OPTION_E = "E"

Public Const A4_ASSET_STATUS_A = "A"
Public Const A4_ASSET_STATUS_I = "I"

Public Const A4_ASSET_STATUS_A_DESC = "ใช้งาน"
Public Const A4_ASSET_STATUS_I_DESC = "จำหน่าย"

'------------ E10 --------------
Public Enum Enum_ExecuteMode
   EX_INSERT
   EX_UPDATE
   EX_DELETE
   EX_APPROVE
   EX_CANCEL_APPROVE
   EX_CONFIRM
   EX_CANCEL_CONFIRM
End Enum

Public Const CAL_TABLE_HEIGHT_EX As Double = 300

Public Const E10_DOC_STATUS_NO As String = "N"
Public Const E10_DOC_STATUS_YES As String = "Y"
Public Const E10_DOC_STATUS_NO_DESC As String = "ยังไม่ได้ดำเนินการ"
Public Const E10_DOC_STATUS_YES_DESC As String = "ดำเนินการแล้ว"

Public Const FLAG_REQUEST_FOR_PAY As String = "1"
Public Const FLAG_REQUEST_FOR_STOCK As String = "2"
Public Const FLAG_REQUEST_FOR_PAY_DESC As String = "ซื้อมาจ่ายไป"
Public Const FLAG_REQUEST_FOR_STOCK_DESC As String = "ซื้อเข้าคลังพัสดุ"

Public Const F102_STATUS_OPEN As String = "O"
Public Const F102_STATUS_APPROVE As String = "A"
Public Const F102_STATUS_PROCUMENT As String = "P"
Public Const F102_STATUS_CLOSE As String = "C"
Public Const F102_STATUS_CANCEL As String = "X"
Public Const F102_STATUS_OPEN_DESC As String = "จัดทำเอกสาร"
Public Const F102_STATUS_APPROVE_DESC As String = "อนุมัติ"
Public Const F102_STATUS_PROCUMENT_DESC As String = "จัดซื้อ"
Public Const F102_STATUS_CLOSE_DESC As String = "รับพัสดุแล้ว"
Public Const F102_STATUS_PURCHASE_CANCEL_DESC As String = "ยกเลิกใบเบิก"

Public Const FLAG_CANCEL_REC_NO As String = "N"
Public Const FLAG_CANCEL_REC_PARTIAL As String = "P"
Public Const FLAG_CANCEL_PURCHASE As String = "B"

Public Const PAY_STATUS_WAIT As String = "W"
Public Const PAY_STATUS_CLOSE As String = "C"
Public Const PAY_STATUS_WAIT_DESC As String = "รอจ่าย"
Public Const PAY_STATUS_CLOSE_DESC As String = "จ่ายครบแล้ว"

Public Const FLAG_REC_NO As String = "N"
Public Const FLAG_REC_PARTIAL As String = "P"
Public Const FLAG_REC_CLOSE As String = "C"
Public Const FLAG_REC_NO_DESC As String = "รอจ่าย"
Public Const FLAG_REC_PARTIAL_DESC As String = "รอจ่าย (จ่ายบางส่วน)"
Public Const FLAG_REC_CLOSE_DESC As String = "จ่ายครบแล้ว"

'VAT----------------
Public Const VAT_TYPE_INCLUDE_VAT As String = "V"
Public Const VAT_TYPE_EXCLUDE_VAT As String = "E"
Public Const VAT_TYPE_NO_VAT As String = "N"

Public Const VAT_TYPE_INCLUDE_VAT_DESC As String = "อยู่ในระบบ VAT ราคารวม VAT"
Public Const VAT_TYPE_EXCLUDE_VAT_DESC As String = "อยู่ในระบบ VAT ราคาไม่รวม VAT"
Public Const VAT_TYPE_NO_VAT_DESC As String = "ไม่อยู่ในระบบ VAT"

Public Const VAT_TYPE_INC_VAT_DESC As String = "ราคารวม VAT"
Public Const VAT_TYPE_EXC_VAT_DESC As String = "ราคาไม่รวม VAT"
'-------------------

Public Const EXPECT_DATE_TYPE_W As String = "W"
Public Const EXPECT_DATE_TYPE_N As String = "N"
Public Const EXPECT_DATE_TYPE_D As String = "D"
Public Const EXPECT_DATE_TYPE_W_DESC As String = "วันทำการ"
Public Const EXPECT_DATE_TYPE_N_DESC As String = "วัน"
Public Const EXPECT_DATE_TYPE_D_DESC As String = "วันที่"

Public Const F101_REQ_TYPE_REC_PAY As String = "R"
Public Const F101_REQ_TYPE_STOCK As String = "S"
Public Const F101_REQ_TYPE_REC_PAY_DESC As String = "ขอจัดซื้อแบบซื้อมาจ่ายไป"
Public Const F101_REQ_TYPE_STOCK_DESC As String = "ขอจัดซื้อเพื่อเข้าคลังพัสดุ"
Public Const F128_REQ_TYPE_REC_PAY_DESC As String = "จัดซื้อ"
Public Const F128_REQ_TYPE_STOCK_DESC As String = "จัดซื้อ"

Public Const PROCURE_METHOD_DEAL As String = "D"
Public Const PROCURE_METHOD_QUATATION As String = "Q"
Public Const PROCURE_METHOD_SPECIAL As String = "S"
Public Const PROCURE_METHOD_TENDER As String = "P"
Public Const PROCURE_METHOD_E_MARKET As String = "M"
Public Const PROCURE_METHOD_E_BIDDING As String = "B"
Public Const PROCURE_METHOD_NEGOTIATION As String = "N"
Public Const PROCURE_METHOD_CHOOSE As String = "C"
Public Const PROCURE_METHOD_SPECIFY As String = "F"

Public Const PROCURE_METHOD_DEAL_DESC As String = "ตกลงราคา"
Public Const PROCURE_METHOD_QUATATION_DESC As String = "สอบราคา"
Public Const PROCURE_METHOD_SPECIAL_DESC As String = "กรณีพิเศษ"
Public Const PROCURE_METHOD_TENDER_DESC As String = "ประกวดราคาด้วยวิธีการทางอิเล็กทรอนิกส์"
Public Const PROCURE_METHOD_E_MARKET_DESC As String = "ประกาศเชิญชวนทั่วไป (E-market)"
Public Const PROCURE_METHOD_E_BIDDING_DESC As String = "ประกาศเชิญชวนทั่วไป (E-bidding)"
Public Const PROCURE_METHOD_NEGOTIATION_DESC As String = "ประกาศเชิญชวนทั่วไป (สอบราคา)"
Public Const PROCURE_METHOD_CHOOSE_DESC As String = "คัดเลือก"
Public Const PROCURE_METHOD_SPECIFY_DESC As String = "เฉพาะเจาะจง"

Public Const COMMITTEE_RES_A As String = "A"
Public Const COMMITTEE_RES_B As String = "B"
Public Const COMMITTEE_RES_C As String = "C"
Public Const COMMITTEE_RES_A_DESC As String = "ประธานกรรมการตรวจรับ"
Public Const COMMITTEE_RES_B_DESC As String = "กรรมการตรวจรับ"
Public Const COMMITTEE_RES_C_DESC As String = "เจ้าหน้าที่ตรวจรับพัสดุ"

Public Const REQ_STATUS_OPEN_DESC As String = "รอดำเนินการ"
Public Const REQ_STATUS_REQUEST_DESC As String = "ขออนุมัติวงเงิน"
Public Const REQ_STATUS_QUATATION_DESC As String = "เปรียบเทียบราคา"
Public Const REQ_STATUS_REQUEST_RESERVE_DESC As String = "ขอกันงบประมาณ"
Public Const REQ_STATUS_RESERVED_DESC As String = "กันงบประมาณแล้ว"
Public Const REQ_STATUS_APPROVE_DESC As String = "อนุมัติจัดซื้อ/จ้าง"
Public Const REQ_STATUS_CLOSE_DESC As String = "ตรวจรับแล้ว"
Public Const REQ_STATUS_REQUEST_SPEND_DESC As String = "ขอหักงบประมาณ"
Public Const REQ_STATUS_SPENT_DESC As String = "หักงบประมาณแล้ว"

Public Const RESERVE_STATUS_YES As String = "Y"
Public Const RESERVE_STATUS_NO As String = "N"
Public Const RESERVE_STATUS_CLOSE As String = "C"
Public Const RESERVE_STATUS_YES_DESC As String = "ส่งกันงบฯ แล้ว"
Public Const RESERVE_STATUS_NO_DESC As String = "ยังไม่ส่งกันงบฯ"
Public Const RESERVE_STATUS_CLOSE_DESC As String = "กันงบฯ แล้ว"

Public Const DEBIT_STATUS_YES As String = "Y"
Public Const DEBIT_STATUS_NO As String = "N"
Public Const DEBIT_STATUS_CLOSE As String = "C"
Public Const DEBIT_STATUS_YES_DESC As String = "ส่งหักงบฯ แล้ว"
Public Const DEBIT_STATUS_NO_DESC As String = "ยังไม่ส่งหักงบฯ"
Public Const DEBIT_STATUS_CLOSE_DESC As String = "หักงบฯ แล้ว"

Public Const CONSIGN_PERIOD_TYPE_W As String = "W"
Public Const CONSIGN_PERIOD_TYPE_N As String = "N"
Public Const CONSIGN_PERIOD_TYPE_D As String = "D"
Public Const CONSIGN_PERIOD_TYPE_W_DESC As String = "วันทำการ"
Public Const CONSIGN_PERIOD_TYPE_N_DESC As String = "วัน"
Public Const CONSIGN_PERIOD_TYPE_D_DESC As String = "วันที่"

Public Const EF_HEADER As String = "เงินทุนหมุนเวียนค่าเครื่องจักรกลของกรมทางหลวง"

Public Const FORM_TYPE_01_NAME As String = "ใบแจ้งการขอโอนขายบิล"
Public Const FORM_TYPE_02_NAME As String = "รายงานแผนการใช้จ่ายเงินนอกงบประมาณ"
Public Const FORM_TYPE_01 As String = "01"
Public Const FORM_TYPE_02 As String = "02"
Public Const FC_TRANSFER_NAME As String = "TRANSFER_NAME"
Public Const FC_TRANSFER_CODE As String = "TRANSFER_CODE"
Public Const FC_TRANSFER_AREA As String = "TRANSFER_AREA"
Public Const FC_OWNER_NAME As String = "OWNER_NAME"
Public Const FC_OWNER_CODE As String = "OWNER_CODE"
Public Const FC_OWNER_AREA As String = "OWNER_AREA"
Public Const FC_FUND_CODE As String = "FUND_CODE"
Public Const FC_RPT_NAME_FUND_CODE As String = "RPT_NAME_FUND_CODE"
Public Const FC_ACCOUNT_NAME As String = "ACCOUNT_NAME"
Public Const FC_ACCOUNT_CODE As String = "ACCOUNT_CODE"
Public Const FC_ACCOUNT_SUBCODE As String = "ACCOUNT_SUBCODE"
Public Const FC_APPROVE_NAME_1 As String = "APPROVE_NAME_1"
Public Const FC_APPROVE_POS_1 As String = "APPROVE_POS_1"
Public Const FC_APPROVE_NAME_2 As String = "APPROVE_NAME_2"
Public Const FC_APPROVE_POS_2 As String = "APPROVE_POS_2"
Public Const FC_RPT_NAME_ACCOUNT_SUBCODE As String = "RPT_NAME_ACCOUNT_SUBCODE"
Public Const FC_REPORT_OWNER_NAME As String = "REPORT_OWNER_NAME"
Public Const FC_REPORT_DATE As String = "REPORT_DATE"
Public Const FC_REPORTER_NAME As String = "REPORTER_NAME"
Public Const FC_REPORTER_POS As String = "REPORTER_POS"
Public Const FC_REPORTER_ORG As String = "REPORTER_ORG"
Public Const FC_REPORTER_DIV As String = "REPORTER_DIV"
Public Const FC_REPORTER_TEL As String = "REPORTER_TEL"
Public Const FC_REPORTER_FAX As String = "REPORTER_FAX"

Public Const E11_PAY_TYPE_FULL As String = "N"
Public Const E11_PAY_TYPE_PERIOD As String = "P"

Public Const EQ_ASSET_TYPE_GENERAL = "N"
Public Const EQ_ASSET_TYPE_INTANGIBLE = "Y"
Public Const EQ_ASSET_TYPE_GENERAL_DESC = "สินทรัพย์ทั่วไป"
Public Const EQ_ASSET_TYPE_INTANGIBLE_DESC = "สินทรัพย์ไม่มีตัวตน"

Public Const ACC_ORG_NAME = "ส่วนการเงินและบัญชีเงินทุนหมุนเวียน"
