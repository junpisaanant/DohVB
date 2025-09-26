Attribute VB_Name = "modGlobal"
Option Explicit

Private Const MODULE_NAME = "modGlobal"

Public Const MAIN_SCREEN_CAPTION = "จัดการ Deploy"
'Public Const APP_CODE = "P2DEP"
Public Const CONST_DTM_NODE = "DOHEMS2"
Public Const APP_CODE = "P3DEP"
'Public Const CONST_DTM_NODE = "DOHEMS3"

'Public Const REGISTRY_PATH = "Software\Program Thai\DOHEMS2"
'Public Const APP_REGISTRY_PATH = REGISTRY_PATH & "\P2DEP"
Public Const REGISTRY_PATH = "Software\Program Thai\DOHEMS3"
Public Const APP_REGISTRY_PATH = REGISTRY_PATH & "\" & APP_CODE
Public Const REG_DB_SERVER = "Host"
Public Const REG_DB_PORT = "Port"
Public Const REG_DEF_USER = "USER_NAME"
Public Const REG_DB_TIMEOUT_TRANSACTION = "Timeout_Transaction"
Public Const REG_DB_TIMEOUT_SEARCH = "Timeout_Search"
Public Const REG_DB_TIMEOUT_REPORT = "Timeout_Report"
Public Const DEF_SERVICE_TIMEOUT = 60

'Color
Public Const COLOR_FORM_BACKCOLOR = &HFFF8F1
Public Const COLOR_INPUT_TEXT = &H0&
Public Const COLOR_INPUT_BACKCOLOR_ENABLE = &HFFFFFF
Public Const COLOR_INPUT_BACKCOLOR_DISABLE = &HFEF8EB
Public Const BT_ACTIVE_COLOR = vbBlack
Public Const BT_INACTIVE_COLOR = &H808080

Public Const CONST_MASK_DATE = "__/__/____"
Public Const CONST_MASK_TIME = "__:__"

Public Const CODE_STATUS_E = "Y"
Public Const CODE_STATUS_D = "N"

'PS_USER
Public Const CODE_USR_E = "Y"
Public Const CODE_USR_D = "N"
Public Const DESC_USR_E = "ใช้"
Public Const DESC_USR_D = "ยกเลิก"

'DOH_ORG
Public Const CODE_ORG_STATUS_E = "Y"
Public Const CODE_ORG_STATUS_D = "N"
Public Const CODE_ORG_CENTER_Y = "Y"
Public Const CODE_ORG_CENTER_N = "N"
Public Const MSG_ORG_CENTER_Y = "ส่วนกลาง"
Public Const MSG_ORG_CENTER_N = "ภูมิภาค"
Public Const CODE_LAST_ORG_LEVEL = "A"

'Default Group
Public Const DEFAULT_GROUP_ADMIN = "APPLICATION ADMIN"
Public Const DEFAULT_GROUP_USER = "APPLICATION USER"

'Permission
Public Const SERVICE_ENABLE = "1"
Public Const SERVICE_DISABLE = "0"

'Data size
Public Const SIZE_APP_VERSION = 20
Public Const SIZE_ORG_CODE = 5
Public Const SIZE_APP_CODE = 20
Public Const SIZE_MAC_ADDRESS = 100
Public Const SIZE_REMARK = 250
Public Const SIZE_MSG = 250
Public Const SIZE_USER_NAME = 32

Public Enum eRetValue
   ev_RET_CANCEL = 0
   ev_RET_OK = 1
End Enum

Public Enum eShowInfoType
   ifAddNew = 1
   ifEdit
   ifResetPassword
   ifReadOnly
End Enum

Public Enum FormScreenState
   ssReadOnly = 0
   ssAddnew = 1
   ssEdit = 2
   ssDelete = 3
End Enum

Public Type PS_USER
   USER_ID As String
   ORG_ID As String
   user_name As String
   USER_PASSWORD As String
   FirstName As String
   LastName As String
   Remark As String
   Status As String
   CREATE_USER As String
   CREATE_DATETIME As String
   UPDATE_USER As String
   UPDATE_DATETIME As String
   'Additional data
   ORG_DESC As String
End Type

Public Type USERREC
   UserID As String
   UserName As String
   AppId As String
   AppCode As String
   'Config Data
   HostList As String
   Host As String
   Port As String
End Type

'Public Variable
Public gErrhandler As ErrorHandler
Public g_UserInfo As USERREC
Public g_SASC As CAppServer

'Lookup
Public g_lkStatus As CLookup
Public g_LkOrg As CLookup
Public g_LkApp As CLookup
Public g_LkAdminForApp As CLookup
Public m_bSecAdmin As Boolean
Public g_LkProvince As CLookup
Public g_LkRegion As CLookup

Public g_lTOReport As Long
Public g_lTOSearch As Long
Public g_lTOTrans As Long
Public g_sAppVersion As String

Public gShowWait As Boolean
