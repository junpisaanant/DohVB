Attribute VB_Name = "modConstants"
Option Explicit

'Default position of child screen( is pixel)
'For Show Child Form
Public Const Def_X = 130 '80
Public Const Def_Y = 1400
Public Const Def_Form_Width = 11700 '11850
Public Const Def_Form_Height = 7100
Public Const TOP_STATUS_BAR = 11100
Public Const FONT_SIZE_16_SPACE As Long = 100

Public Const C_HOURPERDAY = 7
Public Const C_MAX_HOURPERDAY = 24
Public Const gConstCaseE5_EMSS501 = "E5_EMSS501"
Public Const gConstCaseE5_EMSS503 = "E5_EMSS503"
Public Const gConstCaseE5_EMSS504 = "E5_EMSS504"

Public Const gConstCaseE8_EMSS803 = "E8_EMSS803"
Public Const gConstCaseE8_EMSS805 = "E8_EMSS805"
Public Const gConstCaseE8_EMSS806 = "E8_EMSS806"
Public Const gConstCaseE8_EMSS808 = "E8_EMSS808"
Public Const gConstCaseE9_EMSS907 = "E9_EMSS907"
Public Const gConstCaseE9_EMSS905 = "E9_EMSS905"

Public Const CONST_F126_PART_DISPOSAL_FORM As String = "EMSS855"

Public Const CONST_DOC_STATUS_OPEN_CODE = "O"
Public Const CONST_DOC_STATUS_OPEN_NAME = "สร้างประกาศ"
Public Const CONST_DOC_STATUS_WITHDRAW_CODE = "W"
Public Const CONST_DOC_STATUS_WITHDRAW_NAME = "ยกเลิกประกาศ"
Public Const CONST_DOC_STATUS_CLOSE_CODE = "C"
Public Const CONST_DOC_STATUS_CLOSE_NAME = "จบการประมูล (ชำระครบแล้ว)"

Global Const SCREEN_WIDTH = 800
Global Const SCREEN_HEIGHT = 600

Public Const VSP_NEW_LINE As String = "`"
Public Const VSP_TABLE_SEP As String = "|" & VSP_NEW_LINE
Public Const VSP_CHECK_NEWPAGE_ADJ = 200

Public CALL_SERVICE_TIMEOUT As Long
Public CALL_SERVICE_TIMEOUT_RPT As Long
Public CALL_SERVICE_TIMEOUT_TRANSECTION  As Long
Public CALL_SERVICE_TIMEOUT_SPECIAL As Long

Public Const CONST_GARUDA_SYMBOL = "K"
Public Const CONST_FONT_OOTHAISYMBOL = "OOThaiSymbol"

Public Const CONST_WORK_STATUS_CLOSE = "ปิด"
Public Const CONST_INITIAL_DATE = "01/01/2547"

Public Const COLOR_BACKGROUND = &HFFFFFF
'&H43BF2B
Public Const COLOR_HEAD_GRID = &H741F      ' color header Column Grid
Public Const COLOR_FORE_HEAD_GRID = vbWhite ' color Font Header Column Grid

Public Const COLOR_DISABLED_TEXT = &HE0E0E0       ' color Disabled for textbox
Public Const COLOR_ENABLED_TEXT = &HFFFFFF    ' color white for textbox


Public Const PICTURE_F = "TITLEBAR_F"
Public Const PICTURE_B = "TITLEBAR_B"
Public Const PICTURE_UAT_F = "TITLEBAR_UAT_F"
Public Const PICTURE_UAT_B = "TITLEBAR_UAT_B"
Public Const PICTURE_UAT = "TITLEBAR_UAT"

'
Public Const COLOR_HEADER_ORG_NAME = &HFFFFFF
Public Const COLOR_HEADER_BUDGET_EQUIP_TYPE = &HC0FFC0
Public Const COLOR_HEADER_SCREEN_NAME = &H80FFFF
Public Const COLOR_HEADER_DATABASE_MODE = &HFFFFFF
Public Const COLOR_TAB_PANEL = &HE8EFE0
Public Const COLOR_DETAIL_DATA = &HBCF9FE

Public Const CONST_TEXT_BLACK = &H0&
Public Const CONST_TEXT_BLUE = &HFF0000
Public Const CONST_TEXT_RED = &HFF&

Public Const FilterToFile = "CSV(*.csv)|*.csv|Text (*.txt)|*.txt"

Public Const C_REPORT_HEADER_FORMAT_LINE1 = "<20|^60|>20;"
Public Const C_REPORT_HEADER_FORMAT_LINE2 = "<30|^40|>30;"
Public Const C_REPORT_HEADER_FORMAT_LINE3 = "<30|^40|>30;"
Public Const C_REPORT_HEADER_FORMAT_CONDITION = "<70|>30;"

Public Const RENT_TYPE_NUM = 5

'########/* DTM Node */#########
Public Const CONST_DTM_NODE = "DOHEMS2"
'Public Const CONST_DTM_NODE = "DOHEMS3"

'########/* Register Code */#########
'code ที่ Service check ในการลงทะเบียน
Public Const CLIENT_REG_CODE = "A"

'########/* REGISTER STATUS */#########
Public Const REGISTER_STATUS_WAIT = "0"
Public Const REGISTER_STATUS_APPROVE = "1"
Public Const REGISTER_STATUS_NONAPPROVE = "2"

'########/* error return code */#########
Global Const RET_OK = 0
Global Const RET_OBJECT_IS_TOO_BIG = 51
Global Const RET_INVALID_NOT_NULL = 1001
Global Const RET_INVALID_FORMAT = 1002
Global Const RET_DUPLICATE_DATA = 1003
Global Const RET_DATA_NOT_FOUND = 1004
Global Const RET_INVALID_PRECONDITION = 1005
Global Const RET_INVALID_DATABASE = 1006
Global Const RET_OVER_MAX_LIMIT_ROW = 1007
Global Const RET_STOCK_NOT_ENOUGH = 2002
Global Const RET_ERROR_CUSTOM = 2003
Global Const RET_CODE_PASSWORD_EXPIRE = 2008
Global Const RET_CODE_WARNING_CHANGE_PASSWORD = 2009
'########################################
Public Const gOK As String = "ใช้"
Public Const gCancel As String = "ยกเลิก"
Public Const gSTATUS_OK As String = "Y"
Public Const gSTATUS_CANCEL As String = "N"

'########### Return Get Res Msg ############

Global Const ERR_CODE_LOAD_FAIL = 101
Global Const ERR_CODE_ADD_FAIL = 102
Global Const ERR_CODE_EDIT_FAIL = 103
Global Const ERR_CODE_DELETE_FAIL = 104
Global Const ERR_CODE_NO_DATA = 105
Global Const ERR_CODE_SAS_CLEAR_FAIL = 106
Global Const ERR_CODE_SAS_ADDVAR_FAIL = 107
Global Const ERR_CODE_SAS_FREE_FAIL = 108
Global Const ERR_CODE_LOGIN_FAIL = 109

'**************  Error From UI  *********
Global Const ERR_CODE_DATA_NOT_NULL = 201

Global Const MSG_TITLE_CRITICAL = "ข้อผิดพลาด"
Global Const MSG_TITLE_INFORMATION = "ข้อความแจ้งให้ทราบ"
Global Const MSG_TITLE_EXCLAMATION = "ข้อควรระวัง"
Global Const MSG_TITLE_QUESTION = "ยืนยัน"
'########################################



'########################################

Public Const gConstMskTime = "__.__"
Public Const gConstMskTimeColon As String = "__:__"
Public Const gConstMskTimeColonFmt As String = "##:##"

Public Const gConstMachineFormat8 = "__-____-__"
Public Const gConstMachineFormat9 = "__-____-__-_"
Public Const gConstMachineMask8 = "##-####-##"
Public Const gConstMachineMask9 = "##-####-##-#"

Public Const gConstMskDate = "__/__/____"
Public Const gConstMskDateFormat = "##/##/####"

Public Const gConstCardIDFormat = "_-____-_____-__-_"
Public Const gConstCardIDMask = "#-####-#####-##-#"

Public Const gConstOrgAddressFormat = "___-__"
Public Const gConstOrgAddressMask = "###-##"

Public Const gConstOrgFormat = "___-__"
Public Const gConstOrg = "###-##"
Public Const gConstOrgAll = "AAA-##"

Public Const gConstServiceCarFormat = "___-__"
Public Const gConstServiceCarMask = "###-##"

Public Const gConstTaxId_10 = "_-____-____-_"
Public Const gConstTaxIdFormat_10 = "#-####-####-#"
Public Const gConstTaxId = "_-____-_____-__-_"
Public Const gConstTaxIdFormat = "#-####-#####-##-#"

Public Const gConstBookBank = "___-_-_____-_"
Public Const gConstBookBankFormat = "###-#-#####-#"

Public Const gConstCaseE5 = "CASE_E5"
Public Const gConstCaseE8 = "CASE_E8"
Public Const gConstCaseE4_432 = "CASE_E4_432"

'########################################

'Global Const REGISTRY_PATH = "Software\Program Thai\DOHEMS2"
'Global Const REGISTRY_PATH_UAT = "Software\Program Thai\DOHEMS2_UAT"
Global Const REG_NODE_PATH = "SOFTWARE\Program Thai\DTMNode\dohems2\Applications"
Global Const REGISTRY_PATH = "Software\Program Thai\DOHEMS3"
Global Const REGISTRY_PATH_UAT = "Software\Program Thai\DOHEMS3_UAT"
'Global Const REG_NODE_PATH = "SOFTWARE\Program Thai\DTMNode\dohems3\Applications"
Public Const REG_DB_SERVER = "Host"
Public Const REG_DB_PORT = "Port"
Public Const REG_DEF_USER = "USER_NAME"
Public Const REG_LAST_LOGIN = "LAST_LOGIN"
Public Const REG_DB_TIMEOUT_TRANSACTION = "Timeout_Transaction"
Public Const REG_DB_TIMEOUT_SEARCH = "Timeout_Search"
Public Const REG_DB_TIMEOUT_REPORT = "Timeout_Report"

Public Const ORG_SEARCH_IN_ALL = "ศูนย์เครื่องจักรกลภายในกรมทางหลวงทั้งหมด"
Public Const ORG_SEARCH_IN_REGION = "สำนักและศูนย์เครื่องจักรกลในสังกัด"
Public Const ORG_SEARCH_IN_PROVINCE = "แขวงและศูนย์เครื่องจักรกลในสังกัด"
Public Const ORG_SEARCH_EX = "ศูนย์เครื่องจักรกลภายนอกกรมทางหลวง"

Public Const SP_DESC1 = "มีมิเตอร์บอกอายุการใช้งานเป็น ชม."
Public Const SP_DESC2 = "ไม่มีมิเตอร์บอกอายุการใช้งาน"
Public Const SP_DESC3 = "มีมิเตอร์บอกอายุการใช้งานเป็น กม."
Public Const SP_DESC_SH1 = "ชม."
Public Const SP_DESC_SH2 = "วัน"
Public Const SP_DESC_SH3 = "กม."
Public Const SP_COUNT = 3

'#define SERVICE_TYPE_CENTER 'A' /* บริการโดยหน่วยประจำที่ */
'#define SERVICE_TYPE_CAR 'B' /* บริการรถบริการ */
'#define SERVICE_TYPE_WARRANTY 'C' /* บริการในประกัน */
'#define SERVICE_TYPE_PRIVATE 'D'

'########################################

Public Const SEVICE_TYPE_CENTER_DESC = "บริการประจำหน่วย"
Public Const SEVICE_TYPE_CAR_DESC = "รถบริการ"
Public Const SEVICE_TYPE_WARRANTY_DESC = "รถในประกัน"
Public Const SEVICE_TYPE_PRIVAT_DESC = "จ้างบริการ"

Public Const SEVICE_TYPE_CENTER_FLAG = "A"
Public Const SEVICE_TYPE_CAR_FLAG = "B"
Public Const SEVICE_TYPE_WARRANTY_FLAG = "C"
Public Const SEVICE_TYPE_PRIVATE_FLAG = "D"

Public Const SEVICE_TYPE_COUNT = 4

'########################################

Public Const FLAG_FOR_JOB_LUBRICATE_DESC = "การบำรุงรักษาบริการหล่อลื่น"
Public Const FLAG_FOR_JOB_LUBRICATE_FLAG = "L"
Public Const FLAG_FOR_JOB_REPAIR_DESC = "การซ่อมบำรุง"
Public Const FLAG_FOR_JOB_REPAIR_FLAG = "R"
Public Const FLAG_FOR_JOB_OTHER_DESC = "การซ่อมปรับปรุงสภาพ"
Public Const FLAG_FOR_JOB_EMERGENCY_FLAG = "E"
Public Const FLAG_FOR_JOB_EMERGENCY_DESC = "การซ่อมฉุกเฉิน"
Public Const FLAG_FOR_JOB_OTHER_FLAG = "O"
Public Const FLAG_FOR_JOB_ALL_DESC = "ทั้งหมด"
Public Const FLAG_FOR_JOB_ALL_FLAG = "A"

'#################ประเภทเครื่องจักร#######################
Public Const g_REND_TYPE = "Y"  'เช่า
Public Const g_SUPPORT_TYPE = "N"  'สนับสนุน

'########################################

Public Enum Enum_Address
   FULL_ADDRESS
   ABBR_ADDRESS
End Enum

Public Const FULL_HOUR = "0"
Public Const HALF_HOUR = "30"

Public Const gConstCaseCAP_MACHINE = "CAP"  'สมรรถนะเครื่องจักร
Public Const gConstCaseTYPE_MACHINE = "TYPE" 'ประเภทเครื่องจักร
Public Const gConstCaseRENT_GROUP = "RENT" 'กลุ่มเช่า
Public Const gConstCasePART_TYPE = "PART_TYPE" 'ประเภทพัสดุ

'Return Code And Msg
Public Const RET_CODE = "RET_CODE"   ' return Code
Public Const RET_MSG_TH = "RET_MSG_TH" ' return msgbox thai
Public Const RET_MSG = "RET_MSG" 'return msg Detail
Public Const row_count = "ROW_COUNT"  ' return row Count
Public Const ROW_COUNT_2 = "ROW_COUNT_2"  ' return row Count
Public Const COL_COUNT = "COL_COUNT"  ' return col Count
Public Const COL_COUNT_2 = "COL_COUNT_2"  ' return col Count
Public Const VAR_RECORD = "RECORD"  ' variable
Public Const VAR_RECORD_1 = "RECORD_1"  ' variable
Public Const VAR_RECORD_2 = "RECORD_2"  ' variable
Public Const VAR_RECORD_3 = "RECORD_3"  ' variable

Public Const FLD_RET_PARTIAL_HEADER As String = "EMS_PAGE_HEADER"
Public Const PARTIAL_SYMBOL As String = "#"

'##################  Budget Day, Month  #########################
Public Const BUDGET_DD_START = "01"
Public Const BUDGET_MM_START = "10"
Public Const BUDGET_DD_END = "30"
Public Const BUDGET_MM_END = "09"
Public Const BUDGET_DD_LAST = "31"
Public Const BUDGET_MM_LAST = "12"
Public Const START_MM_PERIOD = 10

'##################  REPORT  #########################
Public Const gStrReport114_115 = "จะต้องจดทะเบียนเปลี่ยน พ.ร.บ."

Public Const G_MARGINLEFT = 750
Public Const G_MARGINRIGHT = 750
Public Const G_MARGINBOTTOM = 750
Public Const G_MARGINTOP = 720

Public Const G_FONTSIZETOP = 16
Public Const G_FONTSIZEHEADER = 12
Public Const G_FONTSIZEDETAIL = 12
Public Const G_FONTSIZEPAGEDATE = 12
Public Const G_FONTSIZEPAGEDATE_S = 12
Public Const G_FONTSIZEBOTTOM = 12

'Public Const G_FONTNAMETOP = "Cordia New"
'Public Const G_FONTNAMEHEADER = "Cordia New"
'Public Const G_FONTNAMEDETAIL = "Cordia New"
'Public Const G_FONTNAMEPAGEDATE = "Cordia New"
'Public Const G_FONTNAMEBOTTOM = "Cordia New"

Public Const G_FONTNAMETOP = "TH SarabunPSK"
Public Const G_FONTNAMEHEADER = "TH SarabunPSK"
Public Const G_FONTNAMEDETAIL = "TH SarabunPSK"
Public Const G_FONTNAMEPAGEDATE = "TH SarabunPSK"
Public Const G_FONTNAMEBOTTOM = "TH SarabunPSK"

Public Const G_FONTBOLDTOP = True
Public Const G_FONTBOLDHEADER = False
Public Const G_FONTBOLDDETAIL = False
Public Const G_FONTBOLDPAGEDATE = False
Public Const G_FONTBOLDBOTTOM = False

'##################  SEARCH & PRINT  #########################
Public Const G_SRH_MARGINLEFT = 750
Public Const G_SRH_MARGINRIGHT = 750
Public Const G_SRH_MARGINBOTTOM = 750
Public Const G_SRH_MARGINTOP = 720

Public Const G_SRH_FONTSIZETOP = 16
Public Const G_SRH_FONTSIZEHEADER = 12
Public Const G_SRH_FONTSIZEDETAIL = 12
Public Const G_SRH_FONTSIZEPAGEDATE = 12
Public Const G_SRH_FONTSIZEBOTTOM = 12

Public Const G_SRH_FONTNAMETOP = "TH SarabunPSK"
Public Const G_SRH_FONTNAMEHEADER = "TH SarabunPSK"
Public Const G_SRH_FONTNAMEDETAIL = "TH SarabunPSK"
Public Const G_SRH_FONTNAMEPAGEDATE = "TH SarabunPSK"
Public Const G_SRH_FONTNAMEBOTTOM = "TH SarabunPSK"

Public Const G_SRH_FONTBOLDTOP = True
Public Const G_SRH_FONTBOLDHEADER = False
Public Const G_SRH_FONTBOLDDETAIL = False
Public Const G_SRH_FONTBOLDPAGEDATE = False
Public Const G_SRH_FONTBOLDBOTTOM = False

'############## AMPHUR_LEVEL ################
Public Const AMPHUR_LEVEL_Y = "Y" 'รวมระดับหมวด
Public Const AMPHUR_LEVEL_N = "N" 'ไม่รวมระดับหมวด

'############## Permission ################
Public Const gPERMISSION_ENABLED = "1"
Public Const gPERMISSION_DISABLED = "0"
'###########################################

'##################  PRINT U.S. Standard Fanfold, 14 7/8 x 11 in. copyright (c) 2000  #########################
Public Const G_LETTER_MARGINLEFT = 240
Public Const G_LETTER_MARGINRIGHT = 1900

'##################  Set Paper Width , Paper Height 08/06/2004  #########################
Public Const G_PAPER_HEIGHT = 20160   ' 14 in
Public Const G_PAPER_WIDTH = 15840     '11in

'################## Report Paging Location ##################
Public Const G_PAGING_REPORT_PORTRAIT_X = 1900 'ยังไม่ได้ set
Public Const G_PAGING_REPORT_PORTRAIT_Y = 740 'ยังไม่ได้ set
Public Const G_PAGING_REPORT_LANDSCAPE_X = 14900
Public Const G_PAGING_REPORT_LANDSCAPE_Y = 740


'################## For E7 ##################
Public Const FLAG_STOCK_TYPE_E7 = "1"
Public Const FLAG_STOCK_TYPE_LUBRICATE = "2"

'################ Wait Massage #############
Public Const gConstWaitMassage = "กรุณารอสักครู่กำลังตรวจสอบเวอร์ชั่น......"

'################ Smartis Type #############
Public Enum gSmtisConnectType
   EQUIP = 0
   Insure = 1
   Notice = 2
   Template = 3
   Register = 4
   Gps = 5
End Enum

Public Enum EquipTemplType
   EQUIP = 0
   REPL_EQUIP
End Enum

'################ SERVICE CODE #############
Public Const SERVICE_CODE_ADD As String = "ADD"
Public Const SERVICE_CODE_EDIT As String = "EDIT"
Public Const SERVICE_CODE_DELETE As String = "DELETE"
Public Const SERVICE_CODE_SAVE As String = "SAVE"
Public Const SERVICE_CODE_SEARCH As String = "SEARCH"
Public Const SERVICE_CODE_PRINT As String = "PRINT"
Public Const SERVICE_CODE_APPROVE As String = "APPROVE"
Public Const SERVICE_CODE_CANCEL_APPROVE As String = "CANCEL_APPROVE"

'################ Status #############
Public Const ACTIVE_CODE = "Y"
Public Const ACTIVE_NAME = "ใช้งาน"
Public Const CANCEL_CODE = "N"
Public Const CANCEL_NAME = "ยกเลิก"
Public Const ALL_CODE = "A"
Public Const ALL_NAME = "ทั้งหมด"

'################ OFFICER #############
Public Const GOV_OFFICER_CODE = "G"
Public Const GOV_OFFICER_NAME = "ข้าราชการ"
Public Const CON_OFFICER_CODE = "C"
Public Const CON_OFFICER_NAME = "พนักงานราชการ"
Public Const EMP_OFFICER_CODE = "E"
Public Const EMP_OFFICER_NAME = "ลูกจ้างประจำ"
Public Const TEMP_OFFICER_CODE = "T"
Public Const TEMP_OFFICER_NAME = "ลูกจ้างชั่วคราว"


'################ COMMITTEE #############
Public Const COMMITTEE_1 = "ประธานกรรมการ"
Public Const COMMITTEE_2 = "กรรมการคนที่ 1"
Public Const COMMITTEE_3 = "กรรมการคนที่ 2"


'################ CHECK REGIS #############
Public Const MSG_REGIS_NON_REGIS = "ยังไม่ได้ลงทะเบียนเครื่องลูกข่าย"
Public Const MSG_REGIS_NON_ACTIVE = "เครื่องไม่อยู่ในสถานะใช้งานได้ โปรดติดต่อผู้ดูแลระบบ"
Public Const MSG_REGIS_DUB_MAC = "พบ MAC ADDRESS เดียวกันมากกว่า 1 เครื่อง โปรดติดต่อผู้ดูแลระบบ"
Public Const MSG_REGIS_CALL_BACK_ADMIN = "โปรดติดต่อผู้ดูแลระบบ"
'################ DOC STATUS ###################
Public Const CONST_DOC_STATUS_O = "รออนุมัติ"
Public Const CONST_DOC_STATUS_A = "อนุมัติ"
Public Const CONST_DOC_STATUS_P = "จัดซื้อ"
Public Const CONST_DOC_STATUS_C = "รับอะไหล่แล้ว"
Public Const CONST_DOC_STATUS_X = "ยกเลิก"

Public Const CONST_DOC_STATUS_P2 = "จัดจ้าง"
Public Const CONST_DOC_STATUS_C2 = "ปิดงาน"


Public Const CONST_DOC_STATUS_OPEN = "O"
Public Const CONST_DOC_STATUS_APPROVE = "A"
Public Const CONST_DOC_STATUS_PROCUMENT = "P"
Public Const CONST_DOC_STATUS_CLOSE = "C"
Public Const CONST_DOC_STATUS_CANCEL = "X"

'################ EQUIP DISPOSAL FLAG ###################
Public Const DOC_STATUS_NOTICE = "O"
Public Const DOC_STATUS_CANCEL_NOTICE = "W"
Public Const DOC_STATUS_END_AUCTION = "C"

'################ INSUR TYPE #############
Public Const INSUR_LAW_PRICE_CODE = 9
Public Const INSUR_LAW_PRICE_NAME = "ภาคบังคับ"
Public Const INSUR_CLS1_PRICE_CODE = 1
Public Const INSUR_CLS1_PRICE_NAME = "ภาคสมัครใจชั้น 1"
Public Const INSUR_CLS2_PRICE_CODE = 2
Public Const INSUR_CLS2_PRICE_NAME = "ภาคสมัครใจชั้น 2"
Public Const INSUR_CLS3_PRICE_CODE = 3
Public Const INSUR_CLS3_PRICE_NAME = "ภาคสมัครใจชั้น 3"
Public Const INSUR_CLS3_PRICE_PLUS_CODE = 4
Public Const INSUR_CLS3_PRICE_PLUS_NAME = "ภาคสมัครใจชั้น 3 พลัส"

'################ UPD EQUIP STATUS #############
Public Const UPD_EQUIP_STATUS_NON_CODE = "N"
Public Const UPD_EQUIP_STATUS_NON_NAME = "ยังไม่ปรับปรุงทะเบียนเครื่องจักรกล"
Public Const UPD_EQUIP_STATUS_APP_CODE = "Y"
Public Const UPD_EQUIP_STATUS_APP_NAME = "ปรับปรุงทะเบียนเครื่องจักรกล"

'################ RENT TYPE #############
Public Const RENT_TYPE_R = "R" ' เช่า
Public Const RENT_TYPE_M = "M" ' ใช้

'################ RENT STATUS #############
Public Const NON_RENT_STATUS = "N"
Public Const RENT_STATUS = "Y"

'################ RETURN TYPE #####################
Public Const RETURN_TYPE_P = "P"    'อะไหล่
Public Const RETURN_TYPE_D = "D"    'ซากอะไหล่
Public Const RETURN_TYPE_O = "O"    'น้ำมันหล่อลื่น
Public Const RETURN_TYPE_C = "C"    'Component
Public Const RETURN_TYPE_R = "R"    'Component เพื่อซ่อม

Public Const RETURN_TYPE_DESC_P = "คืนอะไหล่"
Public Const RETURN_TYPE_DESC_D = "คืนซากอะไหล่"
Public Const RETURN_TYPE_DESC_O = "คืนน้ำมัน"
Public Const RETURN_TYPE_DESC_C = "ส่ง Component เข้าคลังพัสดุ"

'################ RETURN STATUS #####################
Public Const RETURN_STATUS_O = "O"
Public Const RETURN_STATUS_S = "S"
Public Const RETURN_STATUS_C = "C"

Public Const RETURN_STATUS_O_DESC = "จัดทำเอกสาร"
Public Const RETURN_STATUS_S_DESC = "ส่งคลังพัสดุ"
Public Const RETURN_STATUS_C_DESC = "รับแล้ว"

'################ SERVICE_OPTION #####################
Public Const SERVICE_OPTION_E = "E"    'ภายนอกกรมทางหลวง
Public Const SERVICE_OPTION_D = "D"    'ภายในกรมทางหลวงทั้งหมด
Public Const SERVICE_OPTION_R = "R"    'สำนักและหน่วยงานในสังกัด
Public Const SERVICE_OPTION_P = "P"    'แขวงและหน่วยงานในสังกัด

'################ SEND TYPE #####################
Public Const LAW_CODE = "L"
Public Const LAW_NAME = "ขอส่งกรมธรรม์ภาคบังคับ"
Public Const CLS_CODE = "C"
Public Const CLS_NAME = "ขอส่งกรมธรรม์ภาคสมัครใจ"
Public Const CLL_CODE = "A"
Public Const CLL_NAME = "ขอส่งกรมธรรม์ภาคบังคับและภาคสมัครใจ"

'################ SEND STATUS #####################
Public Const DO_CODE = "D"
Public Const DO_NAME = "อยู่ระหว่างจัดทำข้อมูล"
Public Const SEND_CODE = "S"
Public Const SEND_NAME = "ส่งกรมธรรม์แล้ว"
Public Const SEND_NO = "1"
Public Const RECEIPT_CODE = "R"
Public Const RECEIPT_NAME = "ได้รับกรมธรรม์แล้ว"
Public Const RECEIPT_NO = "2"

'################ REG STATUS #####################
Public Const REG_CODE = "Y"
Public Const REG_NAME = "ต่ออายุภาษี"
Public Const NON_REG_CODE = "N"
Public Const NON_REG_NAME = "ไม่ต่ออายุภาษี"

'############### PREFIX  #######################
Public Const PREFIX_PICTURE = "PIC_"
Public Const PREFIX_INSURE = "INS_"
Public Const PREFIX_NOTIC = "NOTE_"

'################ MONTH #####################
Public Const JANUARY = "มกราคม"
Public Const FEBRUARY = "กุมภาพันธ์"
Public Const MARCH = "มีนาคม"
Public Const APRIL = "เมษายน"
Public Const MAY = "พฤษภาคม"
Public Const JUNE = "มิถุนายน"
Public Const JULY = "กรกฎาคม"
Public Const AUGUST = "สิงหาคม"
Public Const SEPTEMBER = "กันยายน"
Public Const OCTOBER = "ตุลาคม"
Public Const NOVEMBER = "พฤศจิกายน"
Public Const DECEMBER = "ธันวาคม"

'################ FILE #####################
Public Const FILE_CODE = "Y"
Public Const FILE_NAME = "มีไฟล์"
Public Const NON_FILE_CODE = "N"
Public Const NON_FILE_NAME = "ไม่มีไฟล์"

'###################### ADJ EQUIP CON ########################
Public Const ADJ_STATUS_O = "จัดทำข้อมูล"
Public Const ADJ_STATUS_S = "ส่งฝ่ายบัญชี"
Public Const ADJ_STATUS_C = "คำนวณค่าเสื่อมแล้ว"
Public Const ADJ_STATUS_N = "ไม่อนุมัติคำนวณ"
Public Const ADJ_STATUS_U = "ยืนยันแก้ไขสัญญา/หนังสืออนุมัติรับบริจาคแล้ว"

Public Const ADJ_DOC_STATUS_N = "N"
Public Const ADJ_DOC_STATUS_O = "O"
Public Const ADJ_DOC_STATUS_S = "S"
Public Const ADJ_DOC_STATUS_C = "C"
Public Const ADJ_DOC_STATUS_U = "U"

'###################### E2 TRANFER DOH ########################
Public Const TRANS_EQUIP_FLAG_OPEN = "O"
Public Const TRANS_EQUIP_FLAG_SEND = "S"
Public Const TRANS_EQUIP_FLAG_CLOSE = "C"

Public Const TRANS_EQUIP_FLAG_OPEN_DESC = "จัดทำข้อมูล"
Public Const TRANS_EQUIP_FLAG_SEND_DESC = "ส่งมอบเครื่องจักรกล"
Public Const TRANS_EQUIP_FLAG_CLOSE_DESC = "ตรวจรับเครื่องจักรกล"

'O = จัดทำข้อมูล
's = ส่งมอบเครื่องจักรกล
'c = ตรวจรับเครื่องจักรกล


' ########################## E1 POST_ACC_FLAG ################
Public Const POST_ACC_FLAG_N = "N"
Public Const POST_ACC_FLAG_Y = "Y"
Public Const POST_ACC_FLAG_N_DESC = "ยังไม่ลงบัญชี"
Public Const POST_ACC_FLAG_Y_DESC = "ลงบัญชีแล้ว"



'########################### RENTER_TYPE ###########################
Public Const RENTER_TYPE_CODE_A = "A"
Public Const RENTER_TYPE_CODE_B = "B"
Public Const RENTER_TYPE_CODE_C = "C"
Public Const RENTER_TYPE_CODE_D = "D"


Public Const RENTER_TYPE_DESC_A = "กรมทางหลวง"
Public Const RENTER_TYPE_DESC_B = "หน่วยงานราชการอื่น"
Public Const RENTER_TYPE_DESC_C = "เอกชนนิติบุคคล"
Public Const RENTER_TYPE_DESC_D = "บุคคลธรรมดา"

' ########################## E4 COMPUTE_STATUS_FLAG ################
Public Const COMPUTE_STATUS_NAME_OPEN = "สรุปข้อมูล"
Public Const COMPUTE_STATUS_NAME_CONFIRM = "ยืนยันการสรุปข้อมูล"
Public Const COMPUTE_STATUS_NAME_REQ_CANCEL = "ขอยกเลิกการสรุปข้อมูล"
Public Const COMPUTE_STATUS_NAME_CONFIRM_CANCEL = "ยืนยันยกเลิกการสรุปข้อมูล"
Public Const COMPUTE_STATUS_CODE_OPEN = "O"
Public Const COMPUTE_STATUS_CODE_CONFIRM = "C"
Public Const COMPUTE_STATUS_CODE_REQ_CANCEL = "R"
Public Const COMPUTE_STATUS_CODE_CONFIRM_CANCEL = "U"


' ########################## E2 COMPUTE STATUS ########################
Public Const COMPUTE_STATUS_O = "O"
Public Const COMPUTE_STATUS_R = "R"
Public Const COMPUTE_STATUS_C = "C"
Public Const COMPUTE_STATUS_D = "D"
Public Const COMPUTE_STATUS_U = "U"

Public Const COMPUTE_STATUS_O_DESC = "สรุปข้อมูล"
Public Const COMPUTE_STATUS_R_DESC = "ขอยกเลิกการสรุปข้อมูล"
Public Const COMPUTE_STATUS_C_DESC = "ยืนยันการสรุปข้อมูล"
Public Const COMPUTE_STATUS_D_DESC = "ลบร่างสรุปข้อมูล"
Public Const COMPUTE_STATUS_U_DESC = "ยกเลิกการสรุปข้อมูล"


'######################## E1 Engine Reserve #########################
Public Const ENGINE_STATUS_NEW = "Y"
Public Const ENGINE_STATUS_OLD = "N"
Public Const ENGINE_STATUS_NEW_DESC = "เครื่องยนต์ใหม่"
Public Const ENGINE_STATUS_OLD_DESC = "เครื่องยนต์เก่า"

Public Const ENGINE_STATUS_USE_Y = "Y"
Public Const ENGINE_STATUS_USE_N = "N"
Public Const ENGINE_STATUS_USE_Y_DESC = "นำไปใช้งานแล้ว"
Public Const ENGINE_STATUS_USE_N_DESC = "ยังไม่นำไปใช้งาน"

''####################### EQ_STATUS ######################
Public Const EQ_STATUS_C = "C"
Public Const EQ_STATUS_A = "A"
Public Const EQ_STATUS_B = "B"
Public Const EQ_STATUS_J = "J"
Public Const EQ_STATUS_D = "D"
Public Const EQ_STATUS_E = "E"
Public Const EQ_STATUS_I = "I"
Public Const EQ_STATUS_F = "F"
Public Const EQ_STATUS_G = "G"
Public Const EQ_STATUS_H = "H"

Public Const EQ_STATUS_C_DESC = "ว่าง"
Public Const EQ_STATUS_A_DESC = "เช่า"
Public Const EQ_STATUS_B_DESC = "อยู่ระหว่างซ่อม"
Public Const EQ_STATUS_J_DESC = "รอซ่อม"
Public Const EQ_STATUS_D_DESC = "อยู่ระหว่างดำเนินการขออนุมัติจำหน่าย"
Public Const EQ_STATUS_E_DESC = "อนุมัติจำหน่ายแล้ว"
Public Const EQ_STATUS_I_DESC = "จำหน่ายแล้ว"
Public Const EQ_STATUS_F_DESC = "Lock เครื่องจักรกล"
Public Const EQ_STATUS_G_DESC = "สูญหาย"
Public Const EQ_STATUS_H_DESC = "โอนย้ายเข้างานเงินทุน"


''############### METER_STATUS  #######################


Public Const METER_STATUS_USE = "Y"
Public Const METER_STATUS_NOT_USE = "N"
Public Const METER_STATUS_USE_DESC = "ใช้งานได้"
Public Const METER_STATUS_NOT_USE_DESC = "ชำรุด/ไม่พร้อมใช้"


' ############### CONST IMPORT FILE #######################
Public Const FILE_BOOKMARK_HEADER = "document-name"
Public Const FILE_BOOKMARK_DEATIL = "detail-name"
Public Const FILE_BOOKMARK_DATA_HEADER = "document-value"
Public Const FILE_BOOKMARK_DATA = "detail-value"


''############### DISPOSAL_STATUS   #######################
''เฉพาะหน้า EMSS838
'Public DISPOSAL_STATUS_Code(2) As String
'Public DISPOSAL_STATUS_Name(2) As String
'DISPOSAL_STATUS_Code(0) = "A"
'DISPOSAL_STATUS_Name(0) = "อนุมัติจำหน่ายแล้ว"
'DISPOSAL_STATUS_Code(1) = "B"
'DISPOSAL_STATUS_Name(1) = "ระงับจำหน่าย"
'DISPOSAL_STATUS_Code(2) = "C"
'DISPOSAL_STATUS_Name(2) = "จำหน่ายแล้ว"
'
''############### FLAG_YEARLY  #######################
''เฉพาะหน้า EMSS838
'Public FLAG_YEARLY_Code(1) As String
'Public FLAG_YEARLY_Name(1) As String
'FLAG_YEARLY_Code(0) = "1"
'FLAG_YEARLY_Name(0) = "ประจำปี"
'FLAG_YEARLY_Code(1) = "2"
'FLAG_YEARLY_Name(1) = "ระหว่างปี"
'
''############### FLAG_OFFICE_AFT  #######################
''เฉพาะหน้า EMSS838
'Public FLAG_OFFICE_AFT_Code(1) As String
'Public FLAG_OFFICE_AFT_Name(1) As String
'FLAG_OFFICE_AFT_Code(0) = "Y"
'FLAG_OFFICE_AFT_Name(0) = "ควรจำหน่าย"
'FLAG_OFFICE_AFT_Code(1) = "N"
'FLAG_OFFICE_AFT_Name(1) = "ควรระงับ"

Public Const PART_STATUS_Y = "Y"
Public Const PART_STATUS_N = "N"
Public Const PART_STATUS_P = "P"
Public Const PART_STATUS_W = "W"

Public Const PART_STATUS_DESC_Y = "ใช้งาน"
Public Const PART_STATUS_DESC_N = "ยกเลิก"
Public Const PART_STATUS_DESC_P = "ไม่สามารถรับเพิ่ม"
Public Const PART_STATUS_DESC_W = "รออนุมัติ"

Public Const REQ_STATUS_OPEN = "O"        ' รอดำเนินการ
Public Const REQ_STATUS_OVERORG = "V"        ' ขอเบิกข้ามหน่วยงาน
Public Const REQ_STATUS_REQUEST = "R"        ' ขออนุมัติวงเงิน
Public Const REQ_STATUS_QUOTATION = "Q"      ' เปรียบเทียบราคา
Public Const REQ_STATUS_REQUEST_RESERVE = "B" ' ขอกันงบประมาณ
Public Const REQ_STATUS_RESERVED = "E"       ' กันงบประมาณแล้ว
Public Const REQ_STATUS_APPROVE = "A"        ' อนุมัติจัดซื้อ/จ้าง
Public Const REQ_STATUS_CLOSE = "C"          ' ตรวจรับแล้ว
Public Const REQ_STATUS_REQUEST_SPEND = "P"  ' ขอหักงบประมาณ
Public Const REQ_STATUS_SPENT = "F"          ' หักงบประมาณแล้ว

Public Const P126_PAY_STATUS_NOT_PAY = "N" ' ยังไม่ชำระเงิน
Public Const P126_PAY_STATUS_SEND_PAY = "S"  ' ส่งชำระเงิน
Public Const P126_PAY_STATUS_SOME_PAY = "P" ' ชำระบางส่วน
Public Const P126_PAY_STATUS_COMPLETE_PAY = "C" ' ชำระเงินครบ

Public Const P126_EQ_DOC_STATUS_NO As String = "N"
Public Const P126_EQ_DOC_STATUS_YES As String = "Y"
Public Const P126_EQ_DOC_STATUS_CANCEL As String = "X"
Public Const P126_EQ_DOC_STATUS_NO_DESC As String = "ยังไม่ปรับปรุงทะเบียน"
Public Const P126_EQ_DOC_STATUS_YES_DESC As String = "ปรับปรุงทะเบียน"
Public Const P126_EQ_DOC_STATUS_CANCEL_DESC As String = "ยกเลิกผลการขายทอดตลาด"

Public Const P126_PART_DOC_STATUS_OPEN As String = "O"
Public Const P126_PART_DOC_STATUS_CLOSE As String = "C"
Public Const P126_PART_DOC_STATUS_CANCEL As String = "X"
Public Const P126_PART_DOC_STATUS_OPEN_DESC As String = "สร้างเอกสาร, รอผล"
Public Const P126_PART_DOC_STATUS_CLOSE_DESC As String = "มีผลการขายแล้ว"
Public Const P126_PART_DOC_STATUS_CANCEL_DESC As String = "ยกเลิกผลการขายทอดตลาด"

Public Const P126_OFF_EQ_DOC_STATUS_NO As String = "N"
Public Const P126_OFF_EQ_DOC_STATUS_YES As String = "Y"
Public Const P126_OFF_EQ_DOC_STATUS_CANCEL As String = "X"
Public Const P126_OFF_EQ_DOC_STATUS_NO_DESC As String = "ยังไม่ปรับปรุงทะเบียน"
Public Const P126_OFF_EQ_DOC_STATUS_YES_DESC As String = "ปรับปรุงทะเบียน"
Public Const P126_OFF_EQ_DOC_STATUS_CANCEL_DESC As String = "ยกเลิกผลการขายทอดตลาด"

Public Const PART_TYPE_E = "E" 'ครุภัณฑ์เครื่องจักรกล
Public Const PART_TYPE_P = "P" 'ครุภันฑ์สำนักงาน
Public Const PART_TYPE_S = "S" 'จัดจ้าง
Public Const PART_TYPE_E_DESC = "ครุภัณฑ์เครื่องจักรกล"
Public Const PART_TYPE_P_DESC = "ครุภันฑ์สำนักงาน"
Public Const PART_TYPE_S_DESC = "จัดจ้าง"

Public Const FLAG_COMPONENT_YES = "Y"   'เบิกเฉพาะ Component
Public Const FLAG_COMPONENT_NO = "N"    'เบิกได้ทั้งหมด

Public Const FLAG_OVERHAUL_YES = "Y"     'เบิกเพื่อซ่อมปรับปรุงสภาพ
Public Const FLAG_OVERHAUL_NO = "N"      'ไม่ได้เบิกเพื่อซ่อมปรับปรุงสภาพ

''############### PART TYPE  #######################
Public Const PART_TYPE_WHEEL = "01"
Public Const PART_TYPE_FILTER1 = "02"
Public Const PART_TYPE_FILTER2 = "03"
Public Const PART_TYPE_LUBRICATE = "04"
Public Const PART_TYPE_BLADE = "05"
Public Const PART_TYPE_BATTERY = "06"
Public Const PART_TYPE_REPAIR_PART = "07"
Public Const PART_TYPE_MISC = "08"
Public Const PART_TYPE_COMPONENT = "09"
Public Const PART_TYPE_FACTORY_TOOL = "10"
Public Const PART_TYPE_DAMAGE = "11"
Public Const PART_TYPE_COMPONENT_FOR_REPAIR = "12"
Public Const PART_TYPE_FUEL = "13"

''############### E8 PRODUCT TYPE #######################
Public Const PRODUCT_TYPE_OFFICE = "O"
Public Const PRODUCT_TYPE_OFFICE_DESC = "สำนักงาน"
Public Const PRODUCT_TYPE_SURVEY = "S"
Public Const PRODUCT_TYPE_SURVEY_DESC = "สำรวจ"

''############### ERROR_TYPE #######################
Public Enum Enum_ErrorType
   ERR_TYPE_FROM
   ERR_TYPE_TO
End Enum

''############### MODULE_PRICE #######################
Public Const MODULE_PRICE = "1"
Public Const MODULE_PRICE_QUALITY = "2"
Public Const MODULE_PRICE_DESC = "เกณฑ์ราคา"
Public Const MODULE_PRICE_QUALITY_DESC = "เกณฑ์ราคาประกอบเกณฑ์คุณภาพ"
