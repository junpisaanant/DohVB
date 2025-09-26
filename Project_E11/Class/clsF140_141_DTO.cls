VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsF140_141_DTO"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME As String = "clsF140_141"

Private ret_code As String
Private address As String

Private f1281_id As String
Private f1281_no As String
Private f1281_date As String
Private ref_doc_no As String
Private ref_doc_date As String
Private ref_doc_type As String
Private f109_no As String
Private f109_date As String
Private f128_no As String
Private f128_date As String
Private f101_no As String
Private f101_date As String
Private expire_dd As String
Private expire_mm As String
Private expire_yy As String
Private expire_date As String
Private supplier_name As String
Private supplier_type As String
Private remark As String
Private f140_id As String
Private f140_no As String
Private f140_dd As String
Private f140_mm As String
Private f140_yy As String
Private f140_date As String
Private f140_subject As String
Private f140_inform As String
Private f140_auth_section As String
Private f140_auth_tel As String
Private f140_contract_no As String
Private f140_fine_perday As String
Private f140_pay_at As String
Private f140_procure_type As String
Private f140_create_user As String
Private f140_create_datetime As String
Private f140_update_user As String
Private f140_update_datetime As String
Private f141_id As String
Private f141_no As String
Private f141_dd As String
Private f141_mm As String
Private f141_yy As String
Private f141_date As String
Private f141_subject As String
Private f141_inform As String
Private f141_auth_section As String
Private f141_auth_tel As String
Private f141_auth_name As String
Private f141_consign_dd As String
Private f141_consign_mm As String
Private f141_consign_yy As String
Private f141_consign_date As String
Private f141_fine_perday As String
Private f141_fine_start_dd As String
Private f141_fine_start_mm As String
Private f141_fine_start_yy As String
Private f141_fine_start_date As String
Private f141_fine_end_dd As String
Private f141_fine_end_mm As String
Private f141_fine_end_yy As String
Private f141_fine_end_date As String
Private f141_fine_day As String
Private f141_fine_amt As String
Private f141_tot_fine_amount As String
Private f141_procure_type As String
Private f141_create_user As String
Private f141_create_datetime As String
Private f141_update_user As String
Private f141_update_datetime As String

Public Property Get GET_RET_CODE() As String
   GET_RET_CODE = ret_code
End Property

Public Property Let SET_RET_CODE(ByVal val As String)
   ret_code = val
End Property

Public Property Get GET_ADDRESS() As String
   GET_ADDRESS = address
End Property

Public Property Let SET_ADDRESS(ByVal val As String)
   address = val
End Property

Public Property Get GET_F1281_ID() As String
   GET_F1281_ID = f1281_id
End Property

Public Property Let SET_F1281_ID(ByVal val As String)
   f1281_id = val
End Property

Public Property Get GET_F1281_NO() As String
   GET_F1281_NO = f1281_no
End Property

Public Property Let SET_F1281_NO(ByVal val As String)
   f1281_no = val
End Property

Public Property Get GET_F1281_DATE() As String
   GET_F1281_DATE = f1281_date
End Property

Public Property Let SET_F1281_DATE(ByVal val As String)
   f1281_date = val
End Property

Public Property Get GET_REF_DOC_NO() As String
   GET_REF_DOC_NO = ref_doc_no
End Property

Public Property Let SET_REF_DOC_NO(ByVal val As String)
   ref_doc_no = val
End Property

Public Property Get GET_REF_DOC_DATE() As String
   GET_REF_DOC_DATE = ref_doc_date
End Property

Public Property Let SET_REF_DOC_DATE(ByVal val As String)
   ref_doc_date = val
End Property

Public Property Get GET_REF_DOC_TYPE() As String
   GET_REF_DOC_TYPE = ref_doc_type
End Property

Public Property Let SET_REF_DOC_TYPE(ByVal val As String)
   ref_doc_type = val
End Property

Public Property Get GET_F109_NO() As String
   GET_F109_NO = f109_no
End Property

Public Property Let SET_F109_NO(ByVal val As String)
   f109_no = val
End Property

Public Property Get GET_F109_DATE() As String
   GET_F109_DATE = f109_date
End Property

Public Property Let SET_F109_DATE(ByVal val As String)
   f109_date = val
End Property

Public Property Get GET_F128_NO() As String
   GET_F128_NO = f128_no
End Property

Public Property Let SET_F128_NO(ByVal val As String)
   f128_no = val
End Property

Public Property Get GET_F128_DATE() As String
   GET_F128_DATE = f128_date
End Property

Public Property Let SET_F128_DATE(ByVal val As String)
   f128_date = val
End Property

Public Property Get GET_F101_NO() As String
   GET_F101_NO = f101_no
End Property

Public Property Let SET_F101_NO(ByVal val As String)
   f101_no = val
End Property

Public Property Get GET_F101_DATE() As String
   GET_F101_DATE = f101_date
End Property

Public Property Let SET_F101_DATE(ByVal val As String)
   f101_date = val
End Property

Public Property Get GET_EXPIRE_DAY() As String
   GET_EXPIRE_DAY = expire_dd
End Property

Public Property Let SET_EXPIRE_DAY(ByVal val As String)
   expire_dd = val
End Property

Public Property Get GET_EXPIRE_MONTH() As String
   GET_EXPIRE_MONTH = expire_mm
End Property

Public Property Let SET_EXPIRE_MONTH(ByVal val As String)
   expire_mm = val
End Property

Public Property Get GET_EXPIRE_YEAR() As String
   GET_EXPIRE_YEAR = expire_yy
End Property

Public Property Let SET_EXPIRE_YEAR(ByVal val As String)
   expire_yy = val
End Property

Public Property Get GET_EXPIRE_DATE() As String
   GET_EXPIRE_DATE = expire_date
End Property

Public Property Let SET_EXPIRE_DATE(ByVal val As String)
   expire_date = val
End Property

Public Property Get GET_SUPPLIER_NAME() As String
   GET_SUPPLIER_NAME = supplier_name
End Property

Public Property Let SET_SUPPLIER_NAME(ByVal val As String)
   supplier_name = val
End Property

Public Property Get GET_SUPPLIER_TYPE() As String
   GET_SUPPLIER_TYPE = supplier_type
End Property

Public Property Let SET_SUPPLIER_TYPE(ByVal val As String)
   supplier_type = val
End Property

Public Property Get GET_REMARK() As String
   GET_REMARK = remark
End Property

Public Property Let SET_REMARK(ByVal val As String)
   remark = val
End Property

Public Property Get GET_F140_ID() As String
   GET_F140_ID = f140_id
End Property

Public Property Let SET_F140_ID(ByVal val As String)
   f140_id = val
End Property

Public Property Get GET_F140_NO() As String
   GET_F140_NO = f140_no
End Property

Public Property Let SET_F140_NO(ByVal val As String)
   f140_no = val
End Property

Public Property Get GET_F140_DAY() As String
   GET_F140_DAY = f140_dd
End Property

Public Property Let SET_F140_DAY(ByVal val As String)
   f140_dd = val
End Property

Public Property Get GET_F140_MONTH() As String
   GET_F140_MONTH = f140_mm
End Property

Public Property Let SET_F140_MONTH(ByVal val As String)
   f140_mm = val
End Property

Public Property Get GET_F140_YEAR() As String
   GET_F140_YEAR = f140_yy
End Property

Public Property Let SET_F140_YEAR(ByVal val As String)
   f140_yy = val
End Property

Public Property Get GET_F140_DATE() As String
   GET_F140_DATE = f140_date
End Property

Public Property Let SET_F140_DATE(ByVal val As String)
   f140_date = val
End Property

Public Property Get GET_F140_SUBJECT() As String
   GET_F140_SUBJECT = f140_subject
End Property

Public Property Let SET_F140_SUBJECT(ByVal val As String)
   f140_subject = val
End Property

Public Property Get GET_F140_INFORM() As String
   GET_F140_INFORM = f140_inform
End Property

Public Property Let SET_F140_INFORM(ByVal val As String)
   f140_inform = val
End Property

Public Property Get GET_F140_AUTH_SECTION() As String
   GET_F140_AUTH_SECTION = f140_auth_section
End Property

Public Property Let SET_F140_AUTH_SECTION(ByVal val As String)
   f140_auth_section = val
End Property

Public Property Get GET_F140_AUTH_TEL() As String
   GET_F140_AUTH_TEL = f140_auth_tel
End Property

Public Property Let SET_F140_AUTH_TEL(ByVal val As String)
   f140_auth_tel = val
End Property

Public Property Get GET_F140_CONTRACT_NO() As String
   GET_F140_CONTRACT_NO = f140_contract_no
End Property

Public Property Let SET_F140_CONTRACT_NO(ByVal val As String)
   f140_contract_no = val
End Property

Public Property Get GET_F140_FINE_PERDAY() As String
   GET_F140_FINE_PERDAY = f140_fine_perday
End Property

Public Property Let SET_F140_FINE_PERDAY(ByVal val As String)
   f140_fine_perday = val
End Property

Public Property Get GET_F140_PAY_AT() As String
   GET_F140_PAY_AT = f140_pay_at
End Property

Public Property Let SET_F140_PAY_AT(ByVal val As String)
   f140_pay_at = val
End Property

Public Property Get GET_F140_PROCURE_TYPE() As String
   GET_F140_PROCURE_TYPE = f140_procure_type
End Property

Public Property Let SET_F140_PROCURE_TYPE(ByVal val As String)
   f140_procure_type = val
End Property

Public Property Get GET_F140_CREATE_USER() As String
   GET_F140_CREATE_USER = f140_create_user
End Property

Public Property Let SET_F140_CREATE_USER(ByVal val As String)
   f140_create_user = val
End Property

Public Property Get GET_F140_CREATE_DATETIME() As String
   GET_F140_CREATE_DATETIME = f140_create_datetime
End Property

Public Property Let SET_F140_CREATE_DATETIME(ByVal val As String)
   f140_create_datetime = val
End Property

Public Property Get GET_F140_UPDATE_USER() As String
   GET_F140_UPDATE_USER = f140_update_user
End Property

Public Property Let SET_F140_UPDATE_USER(ByVal val As String)
   f140_update_user = val
End Property

Public Property Get GET_F140_UPDATE_DATETIME() As String
   GET_F140_UPDATE_DATETIME = f140_update_datetime
End Property

Public Property Let SET_F140_UPDATE_DATETIME(ByVal val As String)
   f140_update_datetime = val
End Property

Public Property Get GET_F141_ID() As String
   GET_F141_ID = f141_id
End Property

Public Property Let SET_F141_ID(ByVal val As String)
   f141_id = val
End Property

Public Property Get GET_F141_NO() As String
   GET_F141_NO = f141_no
End Property

Public Property Let SET_F141_NO(ByVal val As String)
   f141_no = val
End Property

Public Property Get GET_F141_DAY() As String
   GET_F141_DAY = f141_dd
End Property

Public Property Let SET_F141_DAY(ByVal val As String)
   f141_dd = val
End Property

Public Property Get GET_F141_MONTH() As String
   GET_F141_MONTH = f141_mm
End Property

Public Property Let SET_F141_MONTH(ByVal val As String)
   f141_mm = val
End Property

Public Property Get GET_F141_YEAR() As String
   GET_F141_YEAR = f141_yy
End Property

Public Property Let SET_F141_YEAR(ByVal val As String)
   f141_yy = val
End Property

Public Property Get GET_F141_DATE() As String
   GET_F141_DATE = f141_date
End Property

Public Property Let SET_F141_DATE(ByVal val As String)
   f141_date = val
End Property

Public Property Get GET_F141_SUBJECT() As String
   GET_F141_SUBJECT = f141_subject
End Property

Public Property Let SET_F141_SUBJECT(ByVal val As String)
   f141_subject = val
End Property

Public Property Get GET_F141_INFORM() As String
   GET_F141_INFORM = f141_inform
End Property

Public Property Let SET_F141_INFORM(ByVal val As String)
   f141_inform = val
End Property

Public Property Get GET_F141_AUTH_SECTION() As String
   GET_F141_AUTH_SECTION = f141_auth_section
End Property

Public Property Let SET_F141_AUTH_SECTION(ByVal val As String)
   f141_auth_section = val
End Property

Public Property Get GET_F141_AUTH_TEL() As String
   GET_F141_AUTH_TEL = f141_auth_tel
End Property

Public Property Let SET_F141_AUTH_TEL(ByVal val As String)
   f141_auth_tel = val
End Property

Public Property Get GET_F141_AUTH_NAME() As String
   GET_F141_AUTH_NAME = f141_auth_name
End Property

Public Property Let SET_F141_AUTH_NAME(ByVal val As String)
   f141_auth_name = val
End Property

Public Property Get GET_F141_CONSIGN_DAY() As String
   GET_F141_CONSIGN_DAY = f141_consign_dd
End Property

Public Property Let SET_F141_CONSIGN_DAY(ByVal val As String)
   f141_consign_dd = val
End Property

Public Property Get GET_F141_CONSIGN_MONTH() As String
   GET_F141_CONSIGN_MONTH = f141_consign_mm
End Property

Public Property Let SET_F141_CONSIGN_MONTH(ByVal val As String)
   f141_consign_mm = val
End Property

Public Property Get GET_F141_CONSIGN_YEAR() As String
   GET_F141_CONSIGN_YEAR = f141_consign_yy
End Property

Public Property Let SET_F141_CONSIGN_YEAR(ByVal val As String)
   f141_consign_yy = val
End Property

Public Property Get GET_F141_CONSIGN_DATE() As String
   GET_F141_CONSIGN_DATE = f141_consign_date
End Property

Public Property Let SET_F141_CONSIGN_DATE(ByVal val As String)
   f141_consign_date = val
End Property

Public Property Get GET_F141_FINE_PERDAY() As String
   GET_F141_FINE_PERDAY = f141_fine_perday
End Property

Public Property Let SET_F141_FINE_PERDAY(ByVal val As String)
   f141_fine_perday = val
End Property

Public Property Get GET_F141_FINE_START_DAY() As String
   GET_F141_FINE_START_DAY = f141_fine_start_dd
End Property

Public Property Let SET_F141_FINE_START_DAY(ByVal val As String)
   f141_fine_start_dd = val
End Property

Public Property Get GET_F141_FINE_START_MONTH() As String
   GET_F141_FINE_START_MONTH = f141_fine_start_mm
End Property

Public Property Let SET_F141_FINE_START_MONTH(ByVal val As String)
   f141_fine_start_mm = val
End Property

Public Property Get GET_F141_FINE_START_YEAR() As String
   GET_F141_FINE_START_YEAR = f141_fine_start_yy
End Property

Public Property Let SET_F141_FINE_START_YEAR(ByVal val As String)
   f141_fine_start_yy = val
End Property

Public Property Get GET_F141_FINE_START_DATE() As String
   GET_F141_FINE_START_DATE = f141_fine_start_date
End Property

Public Property Let SET_F141_FINE_START_DATE(ByVal val As String)
   f141_fine_start_date = val
End Property

Public Property Get GET_F141_FINE_END_DAY() As String
   GET_F141_FINE_END_DAY = f141_fine_end_dd
End Property

Public Property Let SET_F141_FINE_END_DAY(ByVal val As String)
   f141_fine_end_dd = val
End Property

Public Property Get GET_F141_FINE_END_MONTH() As String
   GET_F141_FINE_END_MONTH = f141_fine_end_mm
End Property

Public Property Let SET_F141_FINE_END_MONTH(ByVal val As String)
   f141_fine_end_mm = val
End Property

Public Property Get GET_F141_FINE_END_YEAR() As String
   GET_F141_FINE_END_YEAR = f141_fine_end_yy
End Property

Public Property Let SET_F141_FINE_END_YEAR(ByVal val As String)
   f141_fine_end_yy = val
End Property

Public Property Get GET_F141_FINE_END_DATE() As String
   GET_F141_FINE_END_DATE = f141_fine_end_date
End Property

Public Property Let SET_F141_FINE_END_DATE(ByVal val As String)
   f141_fine_end_date = val
End Property

Public Property Get GET_F141_FINE_DAY() As String
   GET_F141_FINE_DAY = f141_fine_day
End Property

Public Property Let SET_F141_FINE_DAY(ByVal val As String)
   f141_fine_day = val
End Property

Public Property Get GET_F141_FINE_AMOUNT() As String
   GET_F141_FINE_AMOUNT = f141_fine_amt
End Property

Public Property Let SET_F141_FINE_AMOUNT(ByVal val As String)
   f141_fine_amt = val
End Property

Public Property Get GET_F141_TOTAL_FINE_AMOUNT() As String
   GET_F141_TOTAL_FINE_AMOUNT = f141_tot_fine_amount
End Property

Public Property Let SET_F141_TOTAL_FINE_AMOUNT(ByVal val As String)
   f141_tot_fine_amount = val
End Property

Public Property Get GET_F141_PROCURE_TYPE() As String
   GET_F141_PROCURE_TYPE = f141_procure_type
End Property

Public Property Let SET_F141_PROCURE_TYPE(ByVal val As String)
   f141_procure_type = val
End Property

Public Property Get GET_F141_CREATE_USER() As String
   GET_F141_CREATE_USER = f141_create_user
End Property

Public Property Let SET_F141_CREATE_USER(ByVal val As String)
   f141_create_user = val
End Property

Public Property Get GET_F141_CREATE_DATETIME() As String
   GET_F141_CREATE_DATETIME = f141_create_datetime
End Property

Public Property Let SET_F141_CREATE_DATETIME(ByVal val As String)
   f141_create_datetime = val
End Property

Public Property Get GET_F141_UPDATE_USER() As String
   GET_F141_UPDATE_USER = f141_update_user
End Property

Public Property Let SET_F141_UPDATE_USER(ByVal val As String)
   f141_update_user = val
End Property

Public Property Get GET_F141_UPDATE_DATETIME() As String
   GET_F141_UPDATE_DATETIME = f141_update_datetime
End Property

Public Property Let SET_F141_UPDATE_DATETIME(ByVal val As String)
   f141_update_datetime = val
End Property


