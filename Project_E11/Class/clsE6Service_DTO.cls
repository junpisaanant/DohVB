VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsE6Service_DTO"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME As String = "clsE6Service"

Private vat_date As String
Private vat_eff_date As String
Private vat_rate As String
Private vat_remark As String
Private vat_create_user As String
Private vat_create_datetime As String
Private vat_update_user As String
Private vat_update_datetime As String
Private supplier_id As String
Private org_id As String
Private supplier_code As String
Private supplier_name As String
Private address As String
Private prv_id As String
Private post_code As String
Private phone As String
Private fax As String
Private status As String
Private part_flag As String
Private off_mat_flag As String
Private ass_eg_flag As String
Private ass_off_flag As String
Private gfmis_code As String
Private tax_id As String
Private book_no As String
Private book_name As String
Private acc_remark As String
Private acc_update_user As String
Private acc_update_datetime As String
Private sup_remark As String
Private sup_create_user As String
Private sup_create_datetime As String
Private sup_update_user As String
Private sup_update_datetime As String

Public Property Get GET_VAT_DATE() As String
   GET_VAT_DATE = vat_date
End Property

Public Property Let SET_VAT_DATE(ByVal val As String)
   vat_date = val
End Property

Public Property Get GET_VAT_EFF_DATE() As String
   GET_VAT_EFF_DATE = vat_eff_date
End Property

Public Property Let SET_VAT_EFF_DATE(ByVal val As String)
   vat_eff_date = val
End Property

Public Property Get GET_VAT_RATE() As String
   GET_VAT_RATE = vat_rate
End Property

Public Property Let SET_VAT_RATE(ByVal val As String)
   vat_rate = val
End Property

Public Property Get GET_VAT_REMARK() As String
   GET_VAT_REMARK = vat_remark
End Property

Public Property Let SET_VAT_REMARK(ByVal val As String)
   vat_remark = val
End Property

Public Property Get GET_VAT_CREATE_USER() As String
   GET_VAT_CREATE_USER = vat_create_user
End Property

Public Property Let SET_VAT_CREATE_USER(ByVal val As String)
   vat_create_user = val
End Property

Public Property Get GET_VAT_CREATE_DATETIME() As String
   GET_VAT_CREATE_DATETIME = vat_create_datetime
End Property

Public Property Let SET_VAT_CREATE_DATETIME(ByVal val As String)
   vat_create_datetime = val
End Property

Public Property Get GET_VAT_UPDATE_USER() As String
   GET_VAT_UPDATE_USER = vat_update_user
End Property

Public Property Let SET_VAT_UPDATE_USER(ByVal val As String)
   vat_update_user = val
End Property

Public Property Get GET_VAT_UPDATE_DATETIME() As String
   GET_VAT_UPDATE_DATETIME = vat_update_datetime
End Property

Public Property Let SET_VAT_UPDATE_DATETIME(ByVal val As String)
   vat_update_datetime = val
End Property

Public Property Get GET_SUPPLIER_ID() As String
   GET_SUPPLIER_ID = supplier_id
End Property

Public Property Let SET_SUPPLIER_ID(ByVal val As String)
   supplier_id = val
End Property

Public Property Get GET_ORG_ID() As String
   GET_ORG_ID = org_id
End Property

Public Property Let SET_ORG_ID(ByVal val As String)
   org_id = val
End Property

Public Property Get GET_SUPPLIER_CODE() As String
   GET_SUPPLIER_CODE = supplier_code
End Property

Public Property Let SET_SUPPLIER_CODE(ByVal val As String)
   supplier_code = val
End Property

Public Property Get GET_SUPPLIER_NAME() As String
   GET_SUPPLIER_NAME = supplier_name
End Property

Public Property Let SET_SUPPLIER_NAME(ByVal val As String)
   supplier_name = val
End Property

Public Property Get GET_ADDRESS() As String
   GET_ADDRESS = address
End Property

Public Property Let SET_ADDRESS(ByVal val As String)
   address = val
End Property

Public Property Get GET_PRV_ID() As String
   GET_PRV_ID = prv_id
End Property

Public Property Let SET_PRV_ID(ByVal val As String)
   prv_id = val
End Property

Public Property Get GET_POST_CODE() As String
   GET_POST_CODE = post_code
End Property

Public Property Let SET_POST_CODE(ByVal val As String)
   post_code = val
End Property

Public Property Get GET_PHONE() As String
   GET_PHONE = phone
End Property

Public Property Let SET_PHONE(ByVal val As String)
   phone = val
End Property

Public Property Get GET_FAX() As String
   GET_FAX = fax
End Property

Public Property Let SET_FAX(ByVal val As String)
   fax = val
End Property

Public Property Get GET_STATUS() As String
   GET_STATUS = status
End Property

Public Property Let SET_STATUS(ByVal val As String)
   status = val
End Property

Public Property Get GET_PART_FLAG() As String
   GET_PART_FLAG = part_flag
End Property

Public Property Let SET_PART_FLAG(ByVal val As String)
   part_flag = val
End Property

Public Property Get GET_OFF_MAT_FLAG() As String
   GET_OFF_MAT_FLAG = off_mat_flag
End Property

Public Property Let SET_OFF_MAT_FLAG(ByVal val As String)
   off_mat_flag = val
End Property

Public Property Get GET_ASS_EG_FLAG() As String
   GET_ASS_EG_FLAG = ass_eg_flag
End Property

Public Property Let SET_ASS_EG_FLAG(ByVal val As String)
   ass_eg_flag = val
End Property

Public Property Get GET_ASS_OFF_FLAG() As String
   GET_ASS_OFF_FLAG = ass_off_flag
End Property

Public Property Let SET_ASS_OFF_FLAG(ByVal val As String)
   ass_off_flag = val
End Property

Public Property Get GET_GFMIS_CODE() As String
   GET_GFMIS_CODE = gfmis_code
End Property

Public Property Let SET_GFMIS_CODE(ByVal val As String)
   gfmis_code = val
End Property

Public Property Get GET_TAX_ID() As String
   GET_TAX_ID = tax_id
End Property

Public Property Let SET_TAX_ID(ByVal val As String)
   tax_id = val
End Property

Public Property Get GET_BOOK_NO() As String
   GET_BOOK_NO = book_no
End Property

Public Property Let SET_BOOK_NO(ByVal val As String)
   book_no = val
End Property

Public Property Get GET_BOOK_NAME() As String
   GET_BOOK_NAME = book_name
End Property

Public Property Let SET_BOOK_NAME(ByVal val As String)
   book_name = val
End Property

Public Property Get GET_ACC_REMARK() As String
   GET_ACC_REMARK = acc_remark
End Property

Public Property Let SET_ACC_REMARK(ByVal val As String)
   acc_remark = val
End Property

Public Property Get GET_ACC_UPDATE_USER() As String
   GET_ACC_UPDATE_USER = acc_update_user
End Property

Public Property Let SET_ACC_UPDATE_USER(ByVal val As String)
   acc_update_user = val
End Property

Public Property Get GET_ACC_UPDATE_DATETIME() As String
   GET_ACC_UPDATE_DATETIME = acc_update_datetime
End Property

Public Property Let SET_ACC_UPDATE_DATETIME(ByVal val As String)
   acc_update_datetime = val
End Property

Public Property Get GET_SUP_REMARK() As String
   GET_SUP_REMARK = sup_remark
End Property

Public Property Let SET_SUP_REMARK(ByVal val As String)
   sup_remark = val
End Property

Public Property Get GET_SUP_CREATE_USER() As String
   GET_SUP_CREATE_USER = sup_create_user
End Property

Public Property Let SET_SUP_CREATE_USER(ByVal val As String)
   sup_create_user = val
End Property

Public Property Get GET_SUP_CREATE_DATETIME() As String
   GET_SUP_CREATE_DATETIME = sup_create_datetime
End Property

Public Property Let SET_SUP_CREATE_DATETIME(ByVal val As String)
   sup_create_datetime = val
End Property

Public Property Get GET_SUP_UPDATE_USER() As String
   GET_SUP_UPDATE_USER = sup_update_user
End Property

Public Property Let SET_SUP_UPDATE_USER(ByVal val As String)
   sup_update_user = val
End Property

Public Property Get GET_SUP_UPDATE_DATETIME() As String
   GET_SUP_UPDATE_DATETIME = sup_update_datetime
End Property

Public Property Let SET_SUP_UPDATE_DATETIME(ByVal val As String)
   sup_update_datetime = val
End Property


