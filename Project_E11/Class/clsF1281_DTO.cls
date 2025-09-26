VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsF1281_DTO"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME As String = "clsF1281"

Private f140_141_data As clsF140_141_DTO

Private f1281_array_d As CgrdArray
Private f1281_array_lst As CgrdArray

Private svc_type As String

Private f1281_date_fr As String ' Use For Call LstF1281 Only
Private f1281_date_to As String ' Use For Call LstF1281 Only
Private doc_no As String ' Use For Call LstF1281 Only

Private last_f1281_no As String

Private f1281_id As String
Private f1281_d_id As String
Private f1281_no As String
Private f1281_date As String
Private f128_id As String
Private f128_no As String
Private f128_date As String
Private f128_d_id As String
Private f109_id As String
Private f109_no As String
Private f109_date As String
Private f109_d_id As String
Private f109_period_id As String
Private f101_no As String
Private f101_date As String
Private rec_count As String
Private rec_del_count As String
Private del_ref_id As String
Private supplier_id As String
Private supplier_name As String
Private supplier_type As String
Private consign_loc As String
Private type_desc As String
Private pay_type As String
Private REF_TYPE As String
Private rec_seq_no As String
Private ref_doc_no As String
Private ref_doc_date As String
Private procure_method_desc As String
Private committee1_name As String
Private committee1_pos As String
Private committee1_res As String
Private committee2_name As String
Private committee2_pos As String
Private committee2_res As String
Private committee3_name As String
Private committee3_pos As String
Private committee3_res As String
Private committee4_name As String
Private committee4_pos As String
Private committee4_res As String
Private committee5_name As String
Private committee5_pos As String
Private committee5_res As String
Private plan_code As String
Private plan_name As String
Private fund_code As String
Private money_code As String
Private act_code As String
Private act_name As String
Private insur_percent As String
Private total_insur_amt As String
Private total_fine_amt As String
Private total_pay_amt As String
Private total_vat_amt As String
Private total_quantity_amt As String
Private total_quantity As String
Private expire_date As String
Private consignee_name As String
Private consignee_pos As String
Private consignee_date As String
Private budget_year As String
Private budget_code As String
Private budget_name As String
Private fund_reserve_no As String
Private amount As String
Private gf_no As String
Private gf_date As String
Private po_no As String
Private period_no As String
Private doc_status As String
Private remark As String
Private mof_doc_date As String
Private mof_doc_no As String
Private part_type As String
Private journal_datetime As String
Private fine_flag As String
Private fine_amount As String
Private fine_remark As String
Private fine_status As String
Private debit_status As String
Private create_user As String
Private create_datetime As String
Private update_user As String
Private update_datetime As String
Private order_detail As String
Private ref_quantity As String
Private ref_price As String
Private remain_qty As String
Private quantity As String
Private unit_id As String
Private unit_name As String
Private total_price As String
Private tot_remain As String

Private vat_type As String
Private vat_rate As String

Private edit_flag As String

Public Property Get GET_F140_141() As clsF140_141_DTO
   Set GET_F140_141 = f140_141_data
End Property

Public Property Let SET_F140_141(ByVal val As clsF140_141_DTO)
   Set f140_141_data = val
End Property

Public Property Get GET_F1281_ARRAY_D() As CgrdArray
   Set GET_F1281_ARRAY_D = f1281_array_d
End Property

Public Property Let SET_F1281_ARRAY_D(ByVal val As CgrdArray)
   Set f1281_array_d = val
End Property

Public Property Get GET_F1281_ARRAY_LST() As CgrdArray
   Set GET_F1281_ARRAY_LST = f1281_array_lst
End Property

Public Property Let SET_F1281_ARRAY_LST(ByVal val As CgrdArray)
   Set f1281_array_lst = val
End Property

Public Property Get GET_SVC_TYPE() As String
   GET_SVC_TYPE = svc_type
End Property

Public Property Let SET_SVC_TYPE(ByVal val As String)
   svc_type = val
End Property

Public Property Get GET_LAST_F1281_NO() As String
   GET_LAST_F1281_NO = last_f1281_no
End Property

Public Property Let SET_LAST_F1281_NO(ByVal val As String)
   last_f1281_no = val
End Property

Public Property Get GET_F1281_ID() As String
   GET_F1281_ID = f1281_id
End Property

Public Property Let SET_F1281_ID(ByVal val As String)
   f1281_id = val
End Property

Public Property Get GET_F1281_D_ID() As String
   GET_F1281_D_ID = f1281_d_id
End Property

Public Property Let SET_F1281_D_ID(ByVal val As String)
   f1281_d_id = val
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

Public Property Get GET_F1281_DATE_FR() As String
   GET_F1281_DATE_FR = f1281_date_fr
End Property

Public Property Let SET_F1281_DATE_FR(ByVal val As String)
   f1281_date_fr = val
End Property

Public Property Get GET_F1281_DATE_TO() As String
   GET_F1281_DATE_TO = f1281_date_to
End Property

Public Property Let SET_F1281_DATE_TO(ByVal val As String)
   f1281_date_to = val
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

Public Property Get GET_F128_D_ID() As String
   GET_F128_D_ID = f128_d_id
End Property

Public Property Let SET_F128_D_ID(ByVal val As String)
   f128_d_id = val
End Property

Public Property Get GET_F109_ID() As String
   GET_F109_ID = f109_id
End Property

Public Property Let SET_F109_ID(ByVal val As String)
   f109_id = val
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

Public Property Get GET_F109_D_ID() As String
   GET_F109_D_ID = f109_d_id
End Property

Public Property Let SET_F109_D_ID(ByVal val As String)
   f109_d_id = val
End Property

Public Property Get GET_F109_PERIOD_ID() As String
   GET_F109_PERIOD_ID = f109_period_id
End Property

Public Property Let SET_F109_PERIOD_ID(ByVal val As String)
   f109_period_id = val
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

Public Property Get GET_REC_DEL_COUNT() As String
   GET_REC_DEL_COUNT = rec_del_count
End Property

Public Property Let SET_REC_DEL_COUNT(ByVal val As String)
   rec_del_count = val
End Property

Public Property Get GET_REF_DEL_ID() As String
   GET_REF_DEL_ID = del_ref_id
End Property

Public Property Let SET_REF_DEL_ID(ByVal val As String)
   del_ref_id = val
End Property

Public Property Get GET_SUPPLIER_ID() As String
   GET_SUPPLIER_ID = supplier_id
End Property

Public Property Let SET_SUPPLIER_ID(ByVal val As String)
   supplier_id = val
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

Public Property Get GET_CONSIGN_LOC() As String
   GET_CONSIGN_LOC = consign_loc
End Property

Public Property Let SET_CONSIGN_LOC(ByVal val As String)
   consign_loc = val
End Property

Public Property Get GET_TYPE_DESC() As String
   GET_TYPE_DESC = type_desc
End Property

Public Property Let SET_TYPE_DESC(ByVal val As String)
   type_desc = val
End Property

Public Property Get GET_DOC_NO() As String
   GET_DOC_NO = doc_no
End Property

Public Property Let SET_DOC_NO(ByVal val As String)
   doc_no = val
End Property

Public Property Get GET_REF_TYPE() As String
   GET_REF_TYPE = REF_TYPE
End Property

Public Property Let SET_REF_TYPE(ByVal val As String)
   REF_TYPE = val
End Property

Public Property Get GET_PAY_TYPE() As String
   GET_PAY_TYPE = pay_type
End Property

Public Property Let SET_PAY_TYPE(ByVal val As String)
   pay_type = val
End Property

Public Property Get GET_REC_SEQ_NO() As String
   GET_REC_SEQ_NO = rec_seq_no
End Property

Public Property Let SET_REC_SEQ_NO(ByVal val As String)
   rec_seq_no = val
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

Public Property Get GET_PROCURE_METHOD_DESC() As String
   GET_PROCURE_METHOD_DESC = procure_method_desc
End Property

Public Property Let SET_PROCURE_METHOD_DESC(ByVal val As String)
   procure_method_desc = val
End Property

Public Property Get GET_COMMITTEE1_NAME() As String
   GET_COMMITTEE1_NAME = committee1_name
End Property

Public Property Let SET_COMMITTEE1_NAME(ByVal val As String)
   committee1_name = val
End Property

Public Property Get GET_COMMITTEE1_POS() As String
   GET_COMMITTEE1_POS = committee1_pos
End Property

Public Property Let SET_COMMITTEE1_POS(ByVal val As String)
   committee1_pos = val
End Property

Public Property Get GET_COMMITTEE1_RES() As String
   GET_COMMITTEE1_RES = committee1_res
End Property

Public Property Let SET_COMMITTEE1_RES(ByVal val As String)
   committee1_res = val
End Property

Public Property Get GET_COMMITTEE2_NAME() As String
   GET_COMMITTEE2_NAME = committee2_name
End Property

Public Property Let SET_COMMITTEE2_NAME(ByVal val As String)
   committee2_name = val
End Property

Public Property Get GET_COMMITTEE2_POS() As String
   GET_COMMITTEE2_POS = committee2_pos
End Property

Public Property Let SET_COMMITTEE2_POS(ByVal val As String)
   committee2_pos = val
End Property

Public Property Get GET_COMMITTEE2_RES() As String
   GET_COMMITTEE2_RES = committee2_res
End Property

Public Property Let SET_COMMITTEE2_RES(ByVal val As String)
   committee2_res = val
End Property

Public Property Get GET_COMMITTEE3_NAME() As String
   GET_COMMITTEE3_NAME = committee3_name
End Property

Public Property Let SET_COMMITTEE3_NAME(ByVal val As String)
   committee3_name = val
End Property

Public Property Get GET_COMMITTEE3_POS() As String
   GET_COMMITTEE3_POS = committee3_pos
End Property

Public Property Let SET_COMMITTEE3_POS(ByVal val As String)
   committee3_pos = val
End Property

Public Property Get GET_COMMITTEE3_RES() As String
   GET_COMMITTEE3_RES = committee3_res
End Property

Public Property Let SET_COMMITTEE3_RES(ByVal val As String)
   committee3_res = val
End Property

Public Property Get GET_COMMITTEE4_NAME() As String
   GET_COMMITTEE4_NAME = committee4_name
End Property

Public Property Let SET_COMMITTEE4_NAME(ByVal val As String)
   committee4_name = val
End Property

Public Property Get GET_COMMITTEE4_POS() As String
   GET_COMMITTEE4_POS = committee4_pos
End Property

Public Property Let SET_COMMITTEE4_POS(ByVal val As String)
   committee4_pos = val
End Property

Public Property Get GET_COMMITTEE4_RES() As String
   GET_COMMITTEE4_RES = committee4_res
End Property

Public Property Let SET_COMMITTEE4_RES(ByVal val As String)
   committee4_res = val
End Property

Public Property Get GET_COMMITTEE5_NAME() As String
   GET_COMMITTEE5_NAME = committee5_name
End Property

Public Property Let SET_COMMITTEE5_NAME(ByVal val As String)
   committee5_name = val
End Property

Public Property Get GET_COMMITTEE5_POS() As String
   GET_COMMITTEE5_POS = committee5_pos
End Property

Public Property Let SET_COMMITTEE5_POS(ByVal val As String)
   committee5_pos = val
End Property

Public Property Get GET_COMMITTEE5_RES() As String
   GET_COMMITTEE5_RES = committee5_res
End Property

Public Property Let SET_COMMITTEE5_RES(ByVal val As String)
   committee5_res = val
End Property

Public Property Get GET_PLAN_CODE() As String
   GET_PLAN_CODE = plan_code
End Property

Public Property Let SET_PLAN_CODE(ByVal val As String)
   plan_code = val
End Property

Public Property Get GET_PLAN_NAME() As String
   GET_PLAN_NAME = plan_name
End Property

Public Property Let SET_PLAN_NAME(ByVal val As String)
   plan_name = val
End Property

Public Property Get GET_FUND_CODE() As String
   GET_FUND_CODE = fund_code
End Property

Public Property Let SET_FUND_CODE(ByVal val As String)
   fund_code = val
End Property

Public Property Get GET_MONEY_CODE() As String
   GET_MONEY_CODE = money_code
End Property

Public Property Let SET_MONEY_CODE(ByVal val As String)
   money_code = val
End Property

Public Property Get GET_ACT_CODE() As String
   GET_ACT_CODE = act_code
End Property

Public Property Let SET_ACT_CODE(ByVal val As String)
   act_code = val
End Property

Public Property Get GET_ACT_NAME() As String
   GET_ACT_NAME = act_name
End Property

Public Property Let SET_ACT_NAME(ByVal val As String)
   act_name = val
End Property

Public Property Get GET_INSUR_PERCENT() As String
   GET_INSUR_PERCENT = insur_percent
End Property

Public Property Let SET_INSUR_PERCENT(ByVal val As String)
   insur_percent = val
End Property

Public Property Get GET_TOTAL_INSUR_AMT() As String
   GET_TOTAL_INSUR_AMT = total_insur_amt
End Property

Public Property Let SET_TOTAL_INSUR_AMT(ByVal val As String)
   total_insur_amt = val
End Property

Public Property Get GET_TOTAL_FINE_AMT() As String
   GET_TOTAL_FINE_AMT = total_fine_amt
End Property

Public Property Let SET_TOTAL_FINE_AMT(ByVal val As String)
   total_fine_amt = val
End Property

Public Property Get GET_TOTAL_PAY_AMT() As String
   GET_TOTAL_PAY_AMT = total_pay_amt
End Property

Public Property Let SET_TOTAL_PAY_AMT(ByVal val As String)
   total_pay_amt = val
End Property

Public Property Get GET_TOTAL_VAT_AMT() As String
   GET_TOTAL_VAT_AMT = total_vat_amt
End Property

Public Property Let SET_TOTAL_VAT_AMT(ByVal val As String)
   total_vat_amt = val
End Property

Public Property Get GET_TOTAL_QUANTITY_AMT() As String
   GET_TOTAL_QUANTITY_AMT = total_quantity_amt
End Property

Public Property Let SET_TOTAL_QUANTITY_AMT(ByVal val As String)
   total_quantity_amt = val
End Property

Public Property Get GET_TOTAL_QUANTITY() As String
   GET_TOTAL_QUANTITY = total_quantity
End Property

Public Property Let SET_TOTAL_QUANTITY(ByVal val As String)
   total_quantity = val
End Property

Public Property Get GET_EXPIRE_DATE() As String
   GET_EXPIRE_DATE = expire_date
End Property

Public Property Let SET_EXPIRE_DATE(ByVal val As String)
   expire_date = val
End Property

Public Property Get GET_CONSIGNEE_NAME() As String
   GET_CONSIGNEE_NAME = consignee_name
End Property

Public Property Let SET_CONSIGNEE_NAME(ByVal val As String)
   consignee_name = val
End Property

Public Property Get GET_CONSIGNEE_POS() As String
   GET_CONSIGNEE_POS = consignee_pos
End Property

Public Property Let SET_CONSIGNEE_POS(ByVal val As String)
   consignee_pos = val
End Property

Public Property Get GET_CONSIGNEE_DATE() As String
   GET_CONSIGNEE_DATE = consignee_date
End Property

Public Property Let SET_CONSIGNEE_DATE(ByVal val As String)
   consignee_date = val
End Property

Public Property Get GET_BUDGET_YEAR() As String
   GET_BUDGET_YEAR = budget_year
End Property

Public Property Let SET_BUDGET_YEAR(ByVal val As String)
   budget_year = val
End Property

Public Property Get GET_BUDGET_CODE() As String
   GET_BUDGET_CODE = budget_code
End Property

Public Property Let SET_BUDGET_CODE(ByVal val As String)
   budget_code = val
End Property

Public Property Get GET_BUDGET_NAME() As String
   GET_BUDGET_NAME = budget_name
End Property

Public Property Let SET_BUDGET_NAME(ByVal val As String)
   budget_name = val
End Property

Public Property Get GET_FUND_RESERVE_NO() As String
   GET_FUND_RESERVE_NO = fund_reserve_no
End Property

Public Property Let SET_FUND_RESERVE_NO(ByVal val As String)
   fund_reserve_no = val
End Property

Public Property Get GET_AMOUNT() As String
   GET_AMOUNT = amount
End Property

Public Property Let SET_AMOUNT(ByVal val As String)
   amount = val
End Property

Public Property Get GET_GF_NO() As String
   GET_GF_NO = gf_no
End Property

Public Property Let SET_GF_NO(ByVal val As String)
   gf_no = val
End Property

Public Property Get GET_GF_DATE() As String
   GET_GF_DATE = gf_date
End Property

Public Property Let SET_GF_DATE(ByVal val As String)
   gf_date = val
End Property

Public Property Get GET_PO_NO() As String
   GET_PO_NO = po_no
End Property

Public Property Let SET_PO_NO(ByVal val As String)
   po_no = val
End Property

Public Property Get GET_PERIOD_NO() As String
   GET_PERIOD_NO = period_no
End Property

Public Property Let SET_PERIOD_NO(ByVal val As String)
   period_no = val
End Property

Public Property Get GET_DOC_STATUS() As String
   GET_DOC_STATUS = doc_status
End Property

Public Property Let SET_DOC_STATUS(ByVal val As String)
   doc_status = val
End Property

Public Property Get GET_REMARK() As String
   GET_REMARK = remark
End Property

Public Property Let SET_REMARK(ByVal val As String)
   remark = val
End Property

Public Property Get GET_MOF_DOC_DATE() As String
   GET_MOF_DOC_DATE = mof_doc_date
End Property

Public Property Let SET_MOF_DOC_DATE(ByVal val As String)
   mof_doc_date = val
End Property

Public Property Get GET_MOF_DOC_NO() As String
   GET_MOF_DOC_NO = mof_doc_no
End Property

Public Property Let SET_MOF_DOC_NO(ByVal val As String)
   mof_doc_no = val
End Property

Public Property Get GET_PART_TYPE() As String
   GET_PART_TYPE = part_type
End Property

Public Property Let SET_PART_TYPE(ByVal val As String)
   part_type = val
End Property

Public Property Get GET_JOURNAL_DATETIME() As String
   GET_JOURNAL_DATETIME = journal_datetime
End Property

Public Property Let SET_JOURNAL_DATETIME(ByVal val As String)
   journal_datetime = val
End Property

Public Property Get GET_FINE_FLAG() As String
   GET_FINE_FLAG = fine_flag
End Property

Public Property Let SET_FINE_FLAG(ByVal val As String)
   fine_flag = val
End Property

Public Property Get GET_FINE_AMOUNT() As String
   GET_FINE_AMOUNT = fine_amount
End Property

Public Property Let SET_FINE_AMOUNT(ByVal val As String)
   fine_amount = val
End Property

Public Property Get GET_FINE_REMARK() As String
   GET_FINE_REMARK = fine_remark
End Property

Public Property Let SET_FINE_REMARK(ByVal val As String)
   fine_remark = val
End Property

Public Property Get GET_FINE_STATUS() As String
   GET_FINE_STATUS = fine_status
End Property

Public Property Let SET_FINE_STATUS(ByVal val As String)
   fine_status = val
End Property

Public Property Get GET_DEBIT_STATUS() As String
   GET_DEBIT_STATUS = debit_status
End Property

Public Property Let SET_DEBIT_STATUS(ByVal val As String)
   debit_status = val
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

Public Property Get GET_ORDER_DETAIL() As String
   GET_ORDER_DETAIL = order_detail
End Property

Public Property Let SET_ORDER_DETAIL(ByVal val As String)
   order_detail = val
End Property

Public Property Get GET_REF_QUANTITY() As String
   GET_REF_QUANTITY = ref_quantity
End Property

Public Property Let SET_REF_QUANTITY(ByVal val As String)
   ref_quantity = val
End Property

Public Property Get GET_REF_PRICE() As String
   GET_REF_PRICE = ref_price
End Property

Public Property Let SET_REF_PRICE(ByVal val As String)
   ref_price = val
End Property

Public Property Get GET_REMAIN_QTY() As String
   GET_REMAIN_QTY = remain_qty
End Property

Public Property Let SET_REMAIN_QTY(ByVal val As String)
   remain_qty = val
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

Public Property Get GET_TOTAL_PRICE() As String
   GET_TOTAL_PRICE = total_price
End Property

Public Property Let SET_TOTAL_PRICE(ByVal val As String)
   total_price = val
End Property

Public Property Get GET_TOT_REMAIN() As String
   GET_TOT_REMAIN = tot_remain
End Property

Public Property Let SET_TOT_REMAIN(ByVal val As String)
   tot_remain = val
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

Public Property Get GET_EDIT_FLAG() As String
   GET_EDIT_FLAG = edit_flag
End Property

Public Property Let SET_EDIT_FLAG(ByVal val As String)
   edit_flag = val
End Property

Public Function GetDataDetail(ByRef strResult As String, ByVal rowIndex As Long, ByVal colIndex As Long) As Boolean
On Error GoTo ErrHandle
   
   GetDataDetail = False
   
   strResult = ""
   If f1281_array_d Is Nothing Then Exit Function
   If rowIndex >= 0 And _
      colIndex >= 0 And _
      rowIndex <= f1281_array_d.ItemCount And _
      colIndex <= f1281_array_d.ColumnCount And _
      f1281_array_d.ItemCount > 0 Then
      strResult = f1281_array_d.data(rowIndex, colIndex)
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
   
   ReDim pdata(f1281_array_d.ColumnCount) As String
   If f1281_array_d Is Nothing Then Exit Function
   If rowIndex < 0 Or _
      rowIndex > f1281_array_d.ItemCount Or _
      f1281_array_d.ItemCount <= 0 Then Exit Function
   
   Dim i As Long
   For i = 0 To f1281_array_d.ColumnCount - 1
       If Not GetDataDetail(pdata(i), rowIndex, i) Then GoTo BEFORE_EXIT
   Next i
   
   GetRowDataDetail = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetRowDataDetail")
   Err.Raise gErrhandler.LastErrNo, "GetRowDataDetail", gErrhandler.LastErrMsg
End Function

Private Sub Class_Initialize()
On Error GoTo ErrHandle
   
   Set f140_141_data = New clsF140_141_DTO
   Set f1281_array_d = New CgrdArray
   Set f1281_array_lst = New CgrdArray
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Class_Initialize")
   Err.Raise gErrhandler.LastErrNo, "Class_Initialize", gErrhandler.LastErrMsg
End Sub

Private Sub Class_Terminate()
On Error GoTo ErrHandle
   
   Set f140_141_data = Nothing
   Set f1281_array_d = Nothing
   Set f1281_array_lst = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Class_Terminate")
   Err.Raise gErrhandler.LastErrNo, "Class_Terminate", gErrhandler.LastErrMsg
End Sub
