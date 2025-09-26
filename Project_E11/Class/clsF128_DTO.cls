VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsF128_DTO"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME As String = "clsF128"

Private f128_array_d As CgrdArray

Private f128_date_fr As String ' Use For Call LstF128 Only
Private f128_date_to As String ' Use For Call LstF128 Only

Private last_f128_no As String

Private rec_count As String
Private rec_count_d As String

Private f20_no As String

Private f128_id As String
Private f128_no As String
Private f128_date As String
Private f101_id As String
Private f101_no As String
Private f101_date As String

Private auth_name As String
Private auth_pos As String
Private supplier_id As String
Private supplier_code As String
Private supplier_name As String
Private address As String
Private f122_r_id As String
Private tender_r_id As String
Private consign_loc As String
Private consign_period As String
Private consign_period_type As String
Private consign_date_fr As String
Private consign_date_to As String
Private fine_percent As String
Private fine_perday As String
Private desc1 As String
Private desc2 As String
Private remark1 As String
Private remark2 As String
Private remark3 As String
Private remark4 As String
Private procure_method As String
Private vat_type As String
Private vat_rate As String
Private vat_amount As String
Private tot_amount As String
Private tot_amount_novat As String
Private gfmis_acc_no As String
Private gfmis_acc_name As String
Private gfmis_bank_name As String
Private doc_status As String
Private pay_type As String
Private create_user As String
Private create_datetime As String
Private update_user As String
Private update_datetime As String
Private f128_d_id As String
Private f101_d_id As String
Private f128_order_no As String
Private order_detail As String
Private quantity As String
Private unit_id As String
Private unit_name As String
Private price As String
Private pc_country As String
Private asset_off_eq_id As String
Private asset_off_eq_code As String
Private asset_off_eq_name As String
Private off_eq_type_code As String
Private off_eq_type_name As String
Private off_eq_property As String
Private off_eq_model As String
Private eq_type_code As String
Private eq_type_name As String
Private eq_make_code As String
Private EQ_MAKE_NAME As String
Private eq_model_code As String
Private EQ_MODEL_NAME As String

Private off_eq_id As String
Private service_desc As String
Private service_desc_ins As String
Private ref_desc As String

Private org_name As String
Private org_addr As String

Public Property Get GET_F128_ARRAY_D() As CgrdArray
   Set GET_F128_ARRAY_D = f128_array_d
End Property

Public Property Let SET_F128_ARRAY_D(ByVal val As CgrdArray)
   Set f128_array_d = val
End Property

Public Property Get GET_F20_NO() As String
   GET_F20_NO = f20_no
End Property

Public Property Let SET_F20_NO(ByVal val As String)
   f20_no = val
End Property

Public Property Get GET_LAST_F128_NO() As String
   GET_LAST_F128_NO = last_f128_no
End Property

Public Property Let SET_LAST_F128_NO(ByVal val As String)
   last_f128_no = val
End Property

Public Property Get GET_F128_ID() As String
   GET_F128_ID = f128_id
End Property

Public Property Let SET_F128_ID(ByVal val As String)
   f128_id = val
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

Public Property Get GET_F128_DATE_FR() As String
   GET_F128_DATE_FR = f128_date_fr
End Property

Public Property Let SET_F128_DATE_FR(ByVal val As String)
   f128_date_fr = val
End Property

Public Property Get GET_F128_DATE_TO() As String
   GET_F128_DATE_TO = f128_date_to
End Property

Public Property Let SET_F128_DATE_TO(ByVal val As String)
   f128_date_to = val
End Property

Public Property Get GET_F101_ID() As String
   GET_F101_ID = f101_id
End Property

Public Property Let SET_F101_ID(ByVal val As String)
   f101_id = val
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

Public Property Get GET_REC_COUNT() As String
   GET_REC_COUNT = rec_count
End Property

Public Property Let SET_REC_COUNT(ByVal val As String)
   rec_count = val
End Property

Public Property Get GET_REC_COUNT_D() As String
   GET_REC_COUNT_D = rec_count_d
End Property

Public Property Let SET_REC_COUNT_D(ByVal val As String)
   rec_count_d = val
End Property

Public Property Get GET_AUTH_NAME() As String
   GET_AUTH_NAME = auth_name
End Property

Public Property Let SET_AUTH_NAME(ByVal val As String)
   auth_name = val
End Property

Public Property Get GET_AUTH_POS() As String
   GET_AUTH_POS = auth_pos
End Property

Public Property Let SET_AUTH_POS(ByVal val As String)
   auth_pos = val
End Property

Public Property Get GET_SUPPLIER_ID() As String
   GET_SUPPLIER_ID = supplier_id
End Property

Public Property Let SET_SUPPLIER_ID(ByVal val As String)
   supplier_id = val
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

Public Property Get GET_F122_R_ID() As String
   GET_F122_R_ID = f122_r_id
End Property

Public Property Let SET_F122_R_ID(ByVal val As String)
   f122_r_id = val
End Property

Public Property Get GET_TENDER_R_ID() As String
   GET_TENDER_R_ID = tender_r_id
End Property

Public Property Let SET_TENDER_R_ID(ByVal val As String)
   tender_r_id = val
End Property

Public Property Get GET_CONSIGN_LOC() As String
   GET_CONSIGN_LOC = consign_loc
End Property

Public Property Let SET_CONSIGN_LOC(ByVal val As String)
   consign_loc = val
End Property

Public Property Get GET_CONSIGN_PERIOD() As String
   GET_CONSIGN_PERIOD = consign_period
End Property

Public Property Let SET_CONSIGN_PERIOD(ByVal val As String)
   consign_period = val
End Property

Public Property Get GET_CONSIGN_PERIOD_TYPE() As String
   GET_CONSIGN_PERIOD_TYPE = consign_period_type
End Property

Public Property Let SET_CONSIGN_PERIOD_TYPE(ByVal val As String)
   consign_period_type = val
End Property

Public Property Get GET_CONSIGN_DATE_FR() As String
   GET_CONSIGN_DATE_FR = consign_date_fr
End Property

Public Property Let SET_CONSIGN_DATE_FR(ByVal val As String)
   consign_date_fr = val
End Property

Public Property Get GET_CONSIGN_DATE_TO() As String
   GET_CONSIGN_DATE_TO = consign_date_to
End Property

Public Property Let SET_CONSIGN_DATE_TO(ByVal val As String)
   consign_date_to = val
End Property

Public Property Get GET_FINE_PERCENT() As String
   GET_FINE_PERCENT = fine_percent
End Property

Public Property Let SET_FINE_PERCENT(ByVal val As String)
   fine_percent = val
End Property

Public Property Get GET_FINE_PERDAY() As String
   GET_FINE_PERDAY = fine_perday
End Property

Public Property Let SET_FINE_PERDAY(ByVal val As String)
   fine_perday = val
End Property

Public Property Get GET_DESC1() As String
   GET_DESC1 = desc1
End Property

Public Property Let SET_DESC1(ByVal val As String)
   desc1 = val
End Property

Public Property Get GET_DESC2() As String
   GET_DESC2 = desc2
End Property

Public Property Let SET_DESC2(ByVal val As String)
   desc2 = val
End Property

Public Property Get GET_REMARK1() As String
   GET_REMARK1 = remark1
End Property

Public Property Let SET_REMARK1(ByVal val As String)
   remark1 = val
End Property

Public Property Get GET_REMARK2() As String
   GET_REMARK2 = remark2
End Property

Public Property Let SET_REMARK2(ByVal val As String)
   remark2 = val
End Property

Public Property Get GET_REMARK3() As String
   GET_REMARK3 = remark3
End Property

Public Property Let SET_REMARK3(ByVal val As String)
   remark3 = val
End Property

Public Property Get GET_REMARK4() As String
   GET_REMARK4 = remark4
End Property

Public Property Let SET_REMARK4(ByVal val As String)
   remark4 = val
End Property

Public Property Get GET_PROCURE_METHOD() As String
      GET_PROCURE_METHOD = procure_method
End Property

Public Property Let SET_PROCURE_METHOD(val As String)
      procure_method = val
End Property

Public Property Get GET_VAT_TYPE() As String
   GET_VAT_TYPE = vat_type
End Property

Public Property Let SET_VAT_TYPE(ByVal val As String)
   vat_type = val
End Property

Public Property Get GET_VAT_RATE() As String
   GET_VAT_RATE = vat_rate
End Property

Public Property Let SET_VAT_RATE(ByVal val As String)
   vat_rate = val
End Property

Public Property Get GET_VAT_AMOUNT() As String
   GET_VAT_AMOUNT = vat_amount
End Property

Public Property Let SET_VAT_AMOUNT(ByVal val As String)
   vat_amount = val
End Property

Public Property Get GET_TOT_AMOUNT() As String
   GET_TOT_AMOUNT = tot_amount
End Property

Public Property Let SET_TOT_AMOUNT(ByVal val As String)
   tot_amount = val
End Property

Public Property Get GET_TOT_AMOUNT_NOVAT() As String
   GET_TOT_AMOUNT_NOVAT = tot_amount_novat
End Property

Public Property Let SET_TOT_AMOUNT_NOVAT(ByVal val As String)
   tot_amount_novat = val
End Property

Public Property Get GET_GFMIS_ACC_NO() As String
   GET_GFMIS_ACC_NO = gfmis_acc_no
End Property

Public Property Let SET_GFMIS_ACC_NO(ByVal val As String)
   gfmis_acc_no = val
End Property

Public Property Get GET_GFMIS_ACC_NAME() As String
   GET_GFMIS_ACC_NAME = gfmis_acc_name
End Property

Public Property Let SET_GFMIS_ACC_NAME(ByVal val As String)
   gfmis_acc_name = val
End Property

Public Property Get GET_GFMIS_BANK_NAME() As String
   GET_GFMIS_BANK_NAME = gfmis_bank_name
End Property

Public Property Let SET_GFMIS_BANK_NAME(ByVal val As String)
   gfmis_bank_name = val
End Property

Public Property Get GET_DOC_STATUS() As String
   GET_DOC_STATUS = doc_status
End Property

Public Property Let SET_DOC_STATUS(ByVal val As String)
   doc_status = val
End Property

Public Property Get GET_PAY_TYPE() As String
   GET_PAY_TYPE = pay_type
End Property

Public Property Let SET_PAY_TYPE(ByVal val As String)
   pay_type = val
End Property

Public Property Get GET_CREATE_USER() As String
   GET_CREATE_USER = create_user
End Property

Public Property Let SET_CREATE_USER(ByVal val As String)
   create_user = val
End Property

Public Property Get GET_CREATE_DATETIME() As String
   GET_CREATE_DATETIME = create_datetime
End Property

Public Property Let SET_CREATE_DATETIME(ByVal val As String)
   create_datetime = val
End Property

Public Property Get GET_UPDATE_USER() As String
   GET_UPDATE_USER = update_user
End Property

Public Property Let SET_UPDATE_USER(ByVal val As String)
   update_user = val
End Property

Public Property Get GET_UPDATE_DATETIME() As String
   GET_UPDATE_DATETIME = update_datetime
End Property

Public Property Let SET_UPDATE_DATETIME(ByVal val As String)
   update_datetime = val
End Property

Public Property Get GET_F128_D_ID() As String
   GET_F128_D_ID = f128_d_id
End Property

Public Property Let SET_F128_D_ID(ByVal val As String)
   f128_d_id = val
End Property

Public Property Get GET_F101_D_ID() As String
   GET_F101_D_ID = f101_d_id
End Property

Public Property Let SET_F101_D_ID(ByVal val As String)
   f101_d_id = val
End Property

Public Property Get GET_F128_ORDER_NO() As String
   GET_F128_ORDER_NO = f128_order_no
End Property

Public Property Let SET_F128_ORDER_NO(ByVal val As String)
   f128_order_no = val
End Property

Public Property Get GET_ORDER_DETAIL() As String
   GET_ORDER_DETAIL = order_detail
End Property

Public Property Let SET_ORDER_DETAIL(ByVal val As String)
   order_detail = val
End Property

Public Property Get GET_QUANTITY() As String
   GET_QUANTITY = quantity
End Property

Public Property Let SET_QUANTITY(ByVal val As String)
   quantity = val
End Property

Public Property Get GET_UNIT_ID() As String
   GET_UNIT_ID = unit_id
End Property

Public Property Let SET_UNIT_ID(ByVal val As String)
   unit_id = val
End Property

Public Property Get GET_UNIT_NAME() As String
   GET_UNIT_NAME = unit_name
End Property

Public Property Let SET_UNIT_NAME(ByVal val As String)
   unit_name = val
End Property

Public Property Get GET_PRICE() As String
   GET_PRICE = price
End Property

Public Property Let SET_PRICE(ByVal val As String)
   price = val
End Property

Public Property Get GET_PC_COUNTRY() As String
   GET_PC_COUNTRY = pc_country
End Property

Public Property Let SET_PC_COUNTRY(ByVal val As String)
   pc_country = val
End Property

Public Property Get GET_ASSET_OFF_EQ_ID() As String
   GET_ASSET_OFF_EQ_ID = asset_off_eq_id
End Property

Public Property Let SET_ASSET_OFF_EQ_ID(ByVal val As String)
   asset_off_eq_id = val
End Property

Public Property Get GET_ASSET_OFF_EQ_CODE() As String
   GET_ASSET_OFF_EQ_CODE = asset_off_eq_code
End Property

Public Property Let SET_ASSET_OFF_EQ_CODE(ByVal val As String)
   asset_off_eq_code = val
End Property

Public Property Get GET_ASSET_OFF_EQ_NAME() As String
   GET_ASSET_OFF_EQ_NAME = asset_off_eq_name
End Property

Public Property Let SET_ASSET_OFF_EQ_NAME(ByVal val As String)
   asset_off_eq_name = val
End Property

Public Property Get GET_OFF_EQ_TYPE_CODE() As String
   GET_OFF_EQ_TYPE_CODE = off_eq_type_code
End Property

Public Property Let SET_OFF_EQ_TYPE_CODE(ByVal val As String)
   off_eq_type_code = val
End Property

Public Property Get GET_OFF_EQ_TYPE_NAME() As String
   GET_OFF_EQ_TYPE_NAME = off_eq_type_name
End Property

Public Property Let SET_OFF_EQ_TYPE_NAME(ByVal val As String)
   off_eq_type_name = val
End Property

Public Property Get GET_OFF_EQ_PROPERTY() As String
   GET_OFF_EQ_PROPERTY = off_eq_property
End Property

Public Property Let SET_OFF_EQ_PROPERTY(ByVal val As String)
   off_eq_property = val
End Property

Public Property Get GET_OFF_EQ_MODEL() As String
   GET_OFF_EQ_MODEL = off_eq_model
End Property

Public Property Let SET_OFF_EQ_MODEL(ByVal val As String)
   off_eq_model = val
End Property

Public Property Get GET_EQ_TYPE_CODE() As String
   GET_EQ_TYPE_CODE = eq_type_code
End Property

Public Property Let SET_EQ_TYPE_CODE(ByVal val As String)
   eq_type_code = val
End Property

Public Property Get GET_EQ_TYPE_NAME() As String
   GET_EQ_TYPE_NAME = eq_type_name
End Property

Public Property Let SET_EQ_TYPE_NAME(ByVal val As String)
   eq_type_name = val
End Property

Public Property Get GET_EQ_MAKE_CODE() As String
   GET_EQ_MAKE_CODE = eq_make_code
End Property

Public Property Let SET_EQ_MAKE_CODE(ByVal val As String)
   eq_make_code = val
End Property

Public Property Get GET_EQ_MAKE_NAME() As String
   GET_EQ_MAKE_NAME = EQ_MAKE_NAME
End Property

Public Property Let SET_EQ_MAKE_NAME(ByVal val As String)
   EQ_MAKE_NAME = val
End Property

Public Property Get GET_EQ_MODEL_CODE() As String
   GET_EQ_MODEL_CODE = eq_model_code
End Property

Public Property Let SET_EQ_MODEL_CODE(ByVal val As String)
   eq_model_code = val
End Property

Public Property Get GET_EQ_MODEL_NAME() As String
   GET_EQ_MODEL_NAME = EQ_MODEL_NAME
End Property

Public Property Let SET_EQ_MODEL_NAME(ByVal val As String)
   EQ_MODEL_NAME = val
End Property

Public Property Get GET_OFF_EQ_ID() As String
   GET_OFF_EQ_ID = off_eq_id
End Property

Public Property Let SET_OFF_EQ_ID(ByVal val As String)
   off_eq_id = val
End Property

Public Property Get GET_SERVICE_DESC() As String
   GET_SERVICE_DESC = service_desc
End Property

Public Property Let SET_SERVICE_DESC(ByVal val As String)
   service_desc = val
End Property

Public Property Get GET_SERVICE_DESC_INS() As String
   GET_SERVICE_DESC_INS = service_desc_ins
End Property

Public Property Let SET_SERVICE_DESC_INS(ByVal val As String)
   service_desc_ins = val
End Property

Public Property Get GET_REF_DESC() As String
   GET_REF_DESC = ref_desc
End Property

Public Property Let SET_REF_DESC(ByVal val As String)
   ref_desc = val
End Property

Public Property Get GET_ORG_NAME() As String
   GET_ORG_NAME = org_name
End Property

Public Property Let SET_ORG_NAME(ByVal val As String)
   org_name = val
End Property

Public Property Get GET_ORG_ADDR() As String
   GET_ORG_ADDR = org_addr
End Property

Public Property Let SET_ORG_ADDR(ByVal val As String)
   org_addr = val
End Property

Public Function GetDataDetail(ByRef strResult As String, ByVal rowIndex As Long, ByVal colIndex As Long) As Boolean
On Error GoTo ErrHandle
   
   GetDataDetail = False
   
   strResult = ""
   If f128_array_d Is Nothing Then Exit Function
   If rowIndex >= 0 And _
      colIndex >= 0 And _
      rowIndex <= f128_array_d.ItemCount And _
      colIndex <= f128_array_d.ColumnCount And _
      f128_array_d.ItemCount > 0 Then
      strResult = f128_array_d.data(rowIndex, colIndex)
   End If
   
   GetDataDetail = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetDataDetail")
   Err.Raise gErrhandler.LastErrNo, "GetDataDetail", gErrhandler.LastErrMsg
End Function

Public Function GetRowDataDetail(ByRef pdata() As String, ByVal rowIndex As Long) As Boolean
On Error GoTo ErrHandle

   GetRowDataDetail = False
   
   ReDim pdata(f128_array_d.ColumnCount) As String
   If f128_array_d Is Nothing Then Exit Function
   If rowIndex < 0 Or _
      rowIndex > f128_array_d.ItemCount Or _
      f128_array_d.ItemCount <= 0 Then Exit Function
   
   Dim i As Long
   For i = 0 To f128_array_d.ColumnCount - 1
       If Not GetDataDetail(pdata(i), rowIndex, i) Then GoTo BEFORE_EXIT
   Next i
   
   GetRowDataDetail = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetRowDataDetail")
   Err.Raise gErrhandler.LastErrNo, "GetRowDataDetail", gErrhandler.LastErrMsg
End Function
