VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsF109_DTO"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME As String = "clsF109"

Private f109_array_d As CgrdArray
Private f109_array_n As CgrdArray

Private f109_id As String
Private f109_no As String
Private f109_date As String
Private f109_date_fr As String
Private f109_date_to As String
Private f109_period_id As String
Private f101_id As String
Private f101_no As String
Private f101_date As String
Private expect_date As String
Private expect_date_type As String
Private expect_date_fr As String
Private expect_date_to As String
Private rec_count_d As String
Private rec_count_n As String
Private period_flag As String
Private procure_method As String
Private vat_type As String
Private vat_rate As String
Private vat_amt As String
Private total_amt As String
Private total_amt_rec As String
Private total_amt_remain As String
Private total_amt_vat As String
Private total_quantity As String
Private f101_d_id As String
Private f109_d_id As String
Private f109_order_no As String
Private order_detail As String
Private unit_id As String
Private unit_name As String
Private quantity As String
Private price As String
Private tot_price As String
Private eq_type_code As String
Private eq_type_name As String
Private off_eq_id As String
Private off_eq_type_code As String
Private off_eq_type_name As String
Private asset_off_eq_id As String
Private asset_off_eq_code As String
Private asset_off_eq_name As String
Private pc_country As String
Private start_bargain_date As String
Private end_bargain_date As String
Private f122_r_id As String
Private tender_r_id As String
Private supplier_id As String
Private supplier_code As String
Private supplier_name As String
Private address As String
Private consign_loc As String
Private consign_period As String
Private consign_period_type As String
Private finish_consign_date As String
Private doc_status As String
Private create_user As String
Private create_datetime As String
Private update_user As String
Private update_datetime As String
Private exp_budget_year As String
Private highway_no As String
Private highway_name As String
Private highway_amt As String
Private app_money_no As String
Private app_money_date As String
Private app_money_amt As String
Private allocate_doc_no As String
Private allocate_doc_date As String
Private compound_flag As String
Private compound_year_from As String
Private compound_year_to As String
Private appr_compound_no As String
Private appr_compound_date As String
Private appr_compound_amt As String
Private bail_type As String
Private bail_percent As String
Private bail_amt As String
Private cash_desc As String
Private bank_name As String
Private cheque_no As String
Private cheque_date As String
Private cheque_amt As String
Private bail_bank_name As String
Private bail_bb_name As String
Private bail_bb_no As String
Private bail_bb_branch As String
Private bail_bb_date As String
Private bail_other_desc As String
Private fine_percent As String
Private pay_type As String
Private insur_percent As String
Private insur_amt As String
Private cash_type As String
Private pay_period As String
Private advance_percent As String
Private advance_amt As String
Private advance_period As String
Private advance_amt_remain As String
Private other_desc As String
Private cash_bank_name As String
Private branch_name As String
Private cash_bb_name As String
Private cash_bb_no As String
Private approve_name As String
Private approve_pos As String
Private approve_date As String
Private create_name As String
Private create_pos As String
Private buyer_name As String
Private buyer_pos As String
Private attestor_buyer_name As String
Private attestor_buyer_pos As String
Private vender_name As String
Private vender_pos As String
Private attestor_vender_name As String
Private attestor_vender_pos As String
Private period_id As String
Private period_no As String
Private period_amt As String
Private minus_insur_amt As String
Private total_amt_n As String
Private eq_make_code As String
Private EQ_MAKE_NAME As String
Private eq_model_code As String
Private EQ_MODEL_NAME As String
Private off_eq_property As String
Private off_eq_model As String

Private service_desc As String
Private service_desc_ins As String

Private buy_desc As String
Private org_name As String
Private cheque_desc As String
Private bail_bb_desc As String
Private fine_perday As String
Private fine_desc As String

Public Enum F109_ARRAY
   DETAIL_ORDER = 0
   DETAIL_PAY
End Enum

Public Property Get GET_F109_ARRAY_D() As CgrdArray
   Set GET_F109_ARRAY_D = f109_array_d
End Property

Public Property Let SET_F109_ARRAY_D(ByVal val As CgrdArray)
   Set f109_array_d = val
End Property

Public Property Get GET_F109_ARRAY_N() As CgrdArray
   Set GET_F109_ARRAY_N = f109_array_n
End Property

Public Property Let SET_F109_ARRAY_N(ByVal val As CgrdArray)
   Set f109_array_n = val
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

Public Property Get GET_F109_DATE_FR() As String
   GET_F109_DATE_FR = f109_date_fr
End Property

Public Property Let SET_F109_DATE_FR(ByVal val As String)
   f109_date_fr = val
End Property

Public Property Get GET_F109_DATE_TO() As String
   GET_F109_DATE_TO = f109_date_to
End Property

Public Property Let SET_F109_DATE_TO(ByVal val As String)
   f109_date_to = val
End Property

Public Property Get GET_F109_PERIOD_ID() As String
   GET_F109_PERIOD_ID = f109_period_id
End Property

Public Property Let SET_F109_PERIOD_ID(ByVal val As String)
   f109_period_id = val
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

Public Property Get GET_EXPECT_DATE() As String
   GET_EXPECT_DATE = expect_date
End Property

Public Property Let SET_EXPECT_DATE(ByVal val As String)
   expect_date = val
End Property

Public Property Get GET_EXPECT_DATE_TYPE() As String
   GET_EXPECT_DATE_TYPE = expect_date_type
End Property

Public Property Let SET_EXPECT_DATE_TYPE(ByVal val As String)
   expect_date_type = val
End Property

Public Property Get GET_EXPECT_DATE_FR() As String
   GET_EXPECT_DATE_FR = expect_date_fr
End Property

Public Property Let SET_EXPECT_DATE_FR(ByVal val As String)
   expect_date_fr = val
End Property

Public Property Get GET_EXPECT_DATE_TO() As String
   GET_EXPECT_DATE_TO = expect_date_to
End Property

Public Property Let SET_EXPECT_DATE_TO(ByVal val As String)
   expect_date_to = val
End Property

Public Property Get GET_REC_COUNT_D() As String
   GET_REC_COUNT_D = rec_count_d
End Property

Public Property Let SET_REC_COUNT_D(ByVal val As String)
   rec_count_d = val
End Property

Public Property Get GET_REC_COUNT_N() As String
   GET_REC_COUNT_N = rec_count_n
End Property

Public Property Let SET_REC_COUNT_N(ByVal val As String)
   rec_count_n = val
End Property

Public Property Get GET_PERIOD_FLAG() As String
   GET_PERIOD_FLAG = period_flag
End Property

Public Property Let SET_PERIOD_FLAG(ByVal val As String)
   period_flag = val
End Property

Public Property Get GET_PROCURE_METHOD() As String
   GET_PROCURE_METHOD = procure_method
End Property

Public Property Let SET_PROCURE_METHOD(ByVal val As String)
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

Public Property Get GET_VAT_AMT() As String
   GET_VAT_AMT = vat_amt
End Property

Public Property Let SET_VAT_AMT(ByVal val As String)
   vat_amt = val
End Property

Public Property Get GET_TOTAL_AMT() As String
   GET_TOTAL_AMT = total_amt
End Property

Public Property Let SET_TOTAL_AMT(ByVal val As String)
   total_amt = val
End Property

Public Property Get GET_TOTAL_AMT_REC() As String
   GET_TOTAL_AMT_REC = total_amt_rec
End Property

Public Property Let SET_TOTAL_AMT_REC(ByVal val As String)
   total_amt_rec = val
End Property

Public Property Get GET_TOTAL_AMT_REMAIN() As String
   GET_TOTAL_AMT_REMAIN = total_amt_remain
End Property

Public Property Let SET_TOTAL_AMT_REMAIN(ByVal val As String)
   total_amt_remain = val
End Property

Public Property Get GET_TOTAL_AMT_VAT() As String
   GET_TOTAL_AMT_VAT = total_amt_vat
End Property

Public Property Let SET_TOTAL_AMT_VAT(ByVal val As String)
   total_amt_vat = val
End Property

Public Property Get GET_TOTAL_QUANTITY() As String
   GET_TOTAL_QUANTITY = total_quantity
End Property

Public Property Let SET_TOTAL_QUANTITY(ByVal val As String)
   total_quantity = val
End Property

Public Property Get GET_F101_D_ID() As String
   GET_F101_D_ID = f101_d_id
End Property

Public Property Let SET_F101_D_ID(ByVal val As String)
   f101_d_id = val
End Property

Public Property Get GET_F109_D_ID() As String
   GET_F109_D_ID = f109_d_id
End Property

Public Property Let SET_F109_D_ID(ByVal val As String)
   f109_d_id = val
End Property

Public Property Get GET_F109_ORDER_NO() As String
   GET_F109_ORDER_NO = f109_order_no
End Property

Public Property Let SET_F109_ORDER_NO(ByVal val As String)
   f109_order_no = val
End Property

Public Property Get GET_ORDER_DETAIL() As String
   GET_ORDER_DETAIL = order_detail
End Property

Public Property Let SET_ORDER_DETAIL(ByVal val As String)
   order_detail = val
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

Public Property Get GET_QUANTITY() As String
   GET_QUANTITY = quantity
End Property

Public Property Let SET_QUANTITY(ByVal val As String)
   quantity = val
End Property

Public Property Get GET_PRICE() As String
   GET_PRICE = price
End Property

Public Property Let SET_PRICE(ByVal val As String)
   price = val
End Property

Public Property Get GET_TOT_PRICE() As String
   GET_TOT_PRICE = tot_price
End Property

Public Property Let SET_TOT_PRICE(ByVal val As String)
   tot_price = val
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

Public Property Get GET_OFF_EQ_ID() As String
   GET_OFF_EQ_ID = off_eq_id
End Property

Public Property Let SET_OFF_EQ_ID(ByVal val As String)
   off_eq_id = val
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

Public Property Get GET_PC_COUNTRY() As String
   GET_PC_COUNTRY = pc_country
End Property

Public Property Let SET_PC_COUNTRY(ByVal val As String)
   pc_country = val
End Property


Public Property Get GET_START_BARGAIN_DATE() As String
   GET_START_BARGAIN_DATE = start_bargain_date
End Property

Public Property Let SET_START_BARGAIN_DATE(ByVal val As String)
   start_bargain_date = val
End Property

Public Property Get GET_END_BARGAIN_DATE() As String
   GET_END_BARGAIN_DATE = end_bargain_date
End Property

Public Property Let SET_END_BARGAIN_DATE(ByVal val As String)
   end_bargain_date = val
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

Public Property Get GET_FINISH_CONSIGN_DATE() As String
   GET_FINISH_CONSIGN_DATE = finish_consign_date
End Property

Public Property Let SET_FINISH_CONSIGN_DATE(ByVal val As String)
   finish_consign_date = val
End Property

Public Property Get GET_DOC_STATUS() As String
   GET_DOC_STATUS = doc_status
End Property

Public Property Let SET_DOC_STATUS(ByVal val As String)
   doc_status = val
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

Public Property Get GET_EXP_BUDGET_YEAR() As String
   GET_EXP_BUDGET_YEAR = exp_budget_year
End Property

Public Property Let SET_EXP_BUDGET_YEAR(ByVal val As String)
   exp_budget_year = val
End Property

Public Property Get GET_HIGHWAY_NO() As String
   GET_HIGHWAY_NO = highway_no
End Property

Public Property Let SET_HIGHWAY_NO(ByVal val As String)
   highway_no = val
End Property

Public Property Get GET_HIGHWAY_NAME() As String
   GET_HIGHWAY_NAME = highway_name
End Property

Public Property Let SET_HIGHWAY_NAME(ByVal val As String)
   highway_name = val
End Property

Public Property Get GET_HIGHWAY_AMT() As String
   GET_HIGHWAY_AMT = highway_amt
End Property

Public Property Let SET_HIGHWAY_AMT(ByVal val As String)
   highway_amt = val
End Property

Public Property Get GET_APP_MONEY_NO() As String
   GET_APP_MONEY_NO = app_money_no
End Property

Public Property Let SET_APP_MONEY_NO(ByVal val As String)
   app_money_no = val
End Property

Public Property Get GET_APP_MONEY_DATE() As String
   GET_APP_MONEY_DATE = app_money_date
End Property

Public Property Let SET_APP_MONEY_DATE(ByVal val As String)
   app_money_date = val
End Property

Public Property Get GET_APP_MONEY_AMT() As String
   GET_APP_MONEY_AMT = app_money_amt
End Property

Public Property Let SET_APP_MONEY_AMT(ByVal val As String)
   app_money_amt = val
End Property

Public Property Get GET_ALLOCATE_DOC_NO() As String
   GET_ALLOCATE_DOC_NO = allocate_doc_no
End Property

Public Property Let SET_ALLOCATE_DOC_NO(ByVal val As String)
   allocate_doc_no = val
End Property

Public Property Get GET_ALLOCATE_DOC_DATE() As String
   GET_ALLOCATE_DOC_DATE = allocate_doc_date
End Property

Public Property Let SET_ALLOCATE_DOC_DATE(ByVal val As String)
   allocate_doc_date = val
End Property

Public Property Get GET_COMPOUND_FLAG() As String
   GET_COMPOUND_FLAG = compound_flag
End Property

Public Property Let SET_COMPOUND_FLAG(ByVal val As String)
   compound_flag = val
End Property

Public Property Get GET_COMPOUND_YEAR_FROM() As String
   GET_COMPOUND_YEAR_FROM = compound_year_from
End Property

Public Property Let SET_COMPOUND_YEAR_FROM(ByVal val As String)
   compound_year_from = val
End Property

Public Property Get GET_COMPOUND_YEAR_TO() As String
   GET_COMPOUND_YEAR_TO = compound_year_to
End Property

Public Property Let SET_COMPOUND_YEAR_TO(ByVal val As String)
   compound_year_to = val
End Property

Public Property Get GET_APPR_COMPOUND_NO() As String
   GET_APPR_COMPOUND_NO = appr_compound_no
End Property

Public Property Let SET_APPR_COMPOUND_NO(ByVal val As String)
   appr_compound_no = val
End Property

Public Property Get GET_APPR_COMPOUND_DATE() As String
   GET_APPR_COMPOUND_DATE = appr_compound_date
End Property

Public Property Let SET_APPR_COMPOUND_DATE(ByVal val As String)
   appr_compound_date = val
End Property

Public Property Get GET_APPR_COMPOUND_AMT() As String
   GET_APPR_COMPOUND_AMT = appr_compound_amt
End Property

Public Property Let SET_APPR_COMPOUND_AMT(ByVal val As String)
   appr_compound_amt = val
End Property

Public Property Get GET_BAIL_TYPE() As String
   GET_BAIL_TYPE = bail_type
End Property

Public Property Let SET_BAIL_TYPE(ByVal val As String)
   bail_type = val
End Property

Public Property Get GET_BAIL_PERCENT() As String
   GET_BAIL_PERCENT = bail_percent
End Property

Public Property Let SET_BAIL_PERCENT(ByVal val As String)
   bail_percent = val
End Property

Public Property Get GET_BAIL_AMT() As String
   GET_BAIL_AMT = bail_amt
End Property

Public Property Let SET_BAIL_AMT(ByVal val As String)
   bail_amt = val
End Property

Public Property Get GET_CASH_DESC() As String
   GET_CASH_DESC = cash_desc
End Property

Public Property Let SET_CASH_DESC(ByVal val As String)
   cash_desc = val
End Property

Public Property Get GET_BANK_NAME() As String
   GET_BANK_NAME = bank_name
End Property

Public Property Let SET_BANK_NAME(ByVal val As String)
   bank_name = val
End Property

Public Property Get GET_CHEQUE_NO() As String
   GET_CHEQUE_NO = cheque_no
End Property

Public Property Let SET_CHEQUE_NO(ByVal val As String)
   cheque_no = val
End Property

Public Property Get GET_CHEQUE_DATE() As String
   GET_CHEQUE_DATE = cheque_date
End Property

Public Property Let SET_CHEQUE_DATE(ByVal val As String)
   cheque_date = val
End Property

Public Property Get GET_CHEQUE_AMT() As String
   GET_CHEQUE_AMT = cheque_amt
End Property

Public Property Let SET_CHEQUE_AMT(ByVal val As String)
   cheque_amt = val
End Property

Public Property Get GET_BAIL_BANK_NAME() As String
   GET_BAIL_BANK_NAME = bail_bank_name
End Property

Public Property Let SET_BAIL_BANK_NAME(ByVal val As String)
   bail_bank_name = val
End Property

Public Property Get GET_BAIL_BB_NAME() As String
   GET_BAIL_BB_NAME = bail_bb_name
End Property

Public Property Let SET_BAIL_BB_NAME(ByVal val As String)
   bail_bb_name = val
End Property

Public Property Get GET_BAIL_BB_NO() As String
   GET_BAIL_BB_NO = bail_bb_no
End Property

Public Property Let SET_BAIL_BB_NO(ByVal val As String)
   bail_bb_no = val
End Property

Public Property Get GET_BAIL_BB_BRANCH() As String
   GET_BAIL_BB_BRANCH = bail_bb_branch
End Property

Public Property Let SET_BAIL_BB_BRANCH(ByVal val As String)
   bail_bb_branch = val
End Property

Public Property Get GET_BAIL_BB_DATE() As String
   GET_BAIL_BB_DATE = bail_bb_date
End Property

Public Property Let SET_BAIL_BB_DATE(ByVal val As String)
   bail_bb_date = val
End Property

Public Property Get GET_BAIL_OTHER_DESC() As String
   GET_BAIL_OTHER_DESC = bail_other_desc
End Property

Public Property Let SET_BAIL_OTHER_DESC(ByVal val As String)
   bail_other_desc = val
End Property

Public Property Get GET_FINE_PERCENT() As String
   GET_FINE_PERCENT = fine_percent
End Property

Public Property Let SET_FINE_PERCENT(ByVal val As String)
   fine_percent = val
End Property

Public Property Get GET_PAY_TYPE() As String
   GET_PAY_TYPE = pay_type
End Property

Public Property Let SET_PAY_TYPE(ByVal val As String)
   pay_type = val
End Property

Public Property Get GET_INSUR_PERCENT() As String
   GET_INSUR_PERCENT = insur_percent
End Property

Public Property Let SET_INSUR_PERCENT(ByVal val As String)
   insur_percent = val
End Property

Public Property Get GET_INSUR_AMT() As String
   GET_INSUR_AMT = insur_amt
End Property

Public Property Let SET_INSUR_AMT(ByVal val As String)
   insur_amt = val
End Property

Public Property Get GET_CASH_TYPE() As String
   GET_CASH_TYPE = cash_type
End Property

Public Property Let SET_CASH_TYPE(ByVal val As String)
   cash_type = val
End Property

Public Property Get GET_PAY_PERIOD() As String
   GET_PAY_PERIOD = pay_period
End Property

Public Property Let SET_PAY_PERIOD(ByVal val As String)
   pay_period = val
End Property

Public Property Get GET_ADVANCE_PERCENT() As String
   GET_ADVANCE_PERCENT = advance_percent
End Property

Public Property Let SET_ADVANCE_PERCENT(ByVal val As String)
   advance_percent = val
End Property

Public Property Get GET_ADVANCE_AMT() As String
   GET_ADVANCE_AMT = advance_amt
End Property

Public Property Let SET_ADVANCE_AMT(ByVal val As String)
   advance_amt = val
End Property

Public Property Get GET_ADVANCE_PERIOD() As String
   GET_ADVANCE_PERIOD = advance_period
End Property

Public Property Let SET_ADVANCE_PERIOD(ByVal val As String)
   advance_period = val
End Property

Public Property Get GET_ADVANCE_AMT_REMAIN() As String
   GET_ADVANCE_AMT_REMAIN = advance_amt_remain
End Property

Public Property Let SET_ADVANCE_AMT_REMAIN(ByVal val As String)
   advance_amt_remain = val
End Property

Public Property Get GET_OTHER_DESC() As String
   GET_OTHER_DESC = other_desc
End Property

Public Property Let SET_OTHER_DESC(ByVal val As String)
   other_desc = val
End Property

Public Property Get GET_CASH_BANK_NAME() As String
   GET_CASH_BANK_NAME = cash_bank_name
End Property

Public Property Let SET_CASH_BANK_NAME(ByVal val As String)
   cash_bank_name = val
End Property

Public Property Get GET_BRANCH_NAME() As String
   GET_BRANCH_NAME = branch_name
End Property

Public Property Let SET_BRANCH_NAME(ByVal val As String)
   branch_name = val
End Property

Public Property Get GET_CASH_BB_NAME() As String
   GET_CASH_BB_NAME = cash_bb_name
End Property

Public Property Let SET_CASH_BB_NAME(ByVal val As String)
   cash_bb_name = val
End Property

Public Property Get GET_CASH_BB_NO() As String
   GET_CASH_BB_NO = cash_bb_no
End Property

Public Property Let SET_CASH_BB_NO(ByVal val As String)
   cash_bb_no = val
End Property

Public Property Get GET_APPROVE_NAME() As String
   GET_APPROVE_NAME = approve_name
End Property

Public Property Let SET_APPROVE_NAME(ByVal val As String)
   approve_name = val
End Property

Public Property Get GET_APPROVE_POS() As String
   GET_APPROVE_POS = approve_pos
End Property

Public Property Let SET_APPROVE_POS(ByVal val As String)
   approve_pos = val
End Property

Public Property Get GET_APPROVE_DATE() As String
   GET_APPROVE_DATE = approve_date
End Property

Public Property Let SET_APPROVE_DATE(ByVal val As String)
   approve_date = val
End Property

Public Property Get GET_CREATE_NAME() As String
   GET_CREATE_NAME = create_name
End Property

Public Property Let SET_CREATE_NAME(ByVal val As String)
   create_name = val
End Property

Public Property Get GET_CREATE_POS() As String
   GET_CREATE_POS = create_pos
End Property

Public Property Let SET_CREATE_POS(ByVal val As String)
   create_pos = val
End Property

Public Property Get GET_BUYER_NAME() As String
   GET_BUYER_NAME = buyer_name
End Property

Public Property Let SET_BUYER_NAME(ByVal val As String)
   buyer_name = val
End Property

Public Property Get GET_BUYER_POS() As String
   GET_BUYER_POS = buyer_pos
End Property

Public Property Let SET_BUYER_POS(ByVal val As String)
   buyer_pos = val
End Property

Public Property Get GET_ATTESTOR_BUYER_NAME() As String
   GET_ATTESTOR_BUYER_NAME = attestor_buyer_name
End Property

Public Property Let SET_ATTESTOR_BUYER_NAME(ByVal val As String)
   attestor_buyer_name = val
End Property

Public Property Get GET_ATTESTOR_BUYER_POS() As String
   GET_ATTESTOR_BUYER_POS = attestor_buyer_pos
End Property

Public Property Let SET_ATTESTOR_BUYER_POS(ByVal val As String)
   attestor_buyer_pos = val
End Property

Public Property Get GET_VENDER_NAME() As String
   GET_VENDER_NAME = vender_name
End Property

Public Property Let SET_VENDER_NAME(ByVal val As String)
   vender_name = val
End Property

Public Property Get GET_VENDER_POS() As String
   GET_VENDER_POS = vender_pos
End Property

Public Property Let SET_VENDER_POS(ByVal val As String)
   vender_pos = val
End Property

Public Property Get GET_ATTESTOR_VENDER_NAME() As String
   GET_ATTESTOR_VENDER_NAME = attestor_vender_name
End Property

Public Property Let SET_ATTESTOR_VENDER_NAME(ByVal val As String)
   attestor_vender_name = val
End Property

Public Property Get GET_ATTESTOR_VENDER_POS() As String
   GET_ATTESTOR_VENDER_POS = attestor_vender_pos
End Property

Public Property Let SET_ATTESTOR_VENDER_POS(ByVal val As String)
   attestor_vender_pos = val
End Property

Public Property Get GET_PERIOD_ID() As String
   GET_PERIOD_ID = period_id
End Property

Public Property Let SET_PERIOD_ID(ByVal val As String)
   period_id = val
End Property

Public Property Get GET_PERIOD_NO() As String
   GET_PERIOD_NO = period_no
End Property

Public Property Let SET_PERIOD_NO(ByVal val As String)
   period_no = val
End Property

Public Property Get GET_PERIOD_AMT() As String
   GET_PERIOD_AMT = period_amt
End Property

Public Property Let SET_PERIOD_AMT(ByVal val As String)
   period_amt = val
End Property

Public Property Get GET_MINUS_INSUR_AMT() As String
   GET_MINUS_INSUR_AMT = minus_insur_amt
End Property

Public Property Let SET_MINUS_INSUR_AMT(ByVal val As String)
   minus_insur_amt = val
End Property

Public Property Get GET_TOTAL_AMT_N() As String
   GET_TOTAL_AMT_N = total_amt_n
End Property

Public Property Let SET_TOTAL_AMT_N(ByVal val As String)
   total_amt_n = val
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

Public Property Get GET_BUY_DESCRIPTION() As String
   GET_BUY_DESCRIPTION = buy_desc
End Property

Public Property Let SET_BUY_DESCRIPTION(ByVal val As String)
   buy_desc = val
End Property

Public Property Get GET_ORG_NAME() As String
   GET_ORG_NAME = org_name
End Property

Public Property Let SET_ORG_NAME(ByVal val As String)
   org_name = val
End Property

Public Property Get GET_CHEQUE_DESC() As String
   GET_CHEQUE_DESC = cheque_desc
End Property

Public Property Let sET_CHEQUE_DESC(ByVal val As String)
   cheque_desc = val
End Property

Public Property Get GET_BAIL_BB_DESC() As String
   GET_BAIL_BB_DESC = bail_bb_desc
End Property

Public Property Let SET_BAIL_BB_DESC(ByVal val As String)
   bail_bb_desc = val
End Property

Public Property Get GET_FINE_PERDAY() As String
   GET_FINE_PERDAY = fine_perday
End Property

Public Property Let SET_FINE_PERDAY(ByVal val As String)
   fine_perday = val
End Property

Public Property Get GET_FINE_DESC() As String
   GET_FINE_DESC = fine_desc
End Property

Public Property Let SET_FINE_DESC(ByVal val As String)
   fine_desc = val
End Property

Public Function GetDataDetail(ByVal arrayType As F109_ARRAY, ByRef strResult As String, ByVal rowIndex As Long, ByVal colIndex As Long) As Boolean
On Error GoTo ErrHandle
   
   GetDataDetail = False
   
   strResult = ""

   Select Case arrayType
      Case F109_ARRAY.DETAIL_ORDER
         If f109_array_d Is Nothing Then GoTo BEFORE_EXIT
         If rowIndex < 0 Or _
            colIndex < 0 Or _
            rowIndex > f109_array_d.ItemCount Or _
            colIndex > f109_array_d.ColumnCount Or _
            f109_array_d.ItemCount <= 0 Then GoTo BEFORE_EXIT
            
         strResult = f109_array_d.data(rowIndex, colIndex)
      
      Case F109_ARRAY.DETAIL_PAY
         If f109_array_n Is Nothing Then GoTo BEFORE_EXIT
         If rowIndex < 0 Or _
            colIndex < 0 Or _
            rowIndex > f109_array_n.ItemCount Or _
            colIndex > f109_array_n.ColumnCount Or _
            f109_array_n.ItemCount <= 0 Then GoTo BEFORE_EXIT
      
         strResult = f109_array_n.data(rowIndex, colIndex)
   End Select
   
   GetDataDetail = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetDataDetail")
   Err.Raise gErrhandler.LastErrNo, "GetDataDetail", gErrhandler.LastErrMsg
End Function

Public Function GetRowDataDetail(ByVal arrayType As F109_ARRAY, ByRef pdata() As String, ByVal rowIndex As Long) As Boolean
On Error GoTo ErrHandle

   GetRowDataDetail = False
   
   Dim i As Integer
   
   Select Case arrayType
      Case F109_ARRAY.DETAIL_ORDER
         If f109_array_d Is Nothing Then GoTo BEFORE_EXIT
         If rowIndex < 0 Or _
            rowIndex > f109_array_d.ItemCount Or _
            f109_array_d.ItemCount <= 0 Then GoTo BEFORE_EXIT

         ReDim pdata(f109_array_d.ColumnCount) As String
         For i = 0 To f109_array_d.ColumnCount - 1
             If Not GetDataDetail(F109_ARRAY.DETAIL_ORDER, pdata(i), rowIndex, i) Then GoTo BEFORE_EXIT
         Next
      
      Case F109_ARRAY.DETAIL_PAY
         If f109_array_n Is Nothing Then GoTo BEFORE_EXIT
         If rowIndex < 0 Or _
            rowIndex > f109_array_n.ItemCount Or _
            f109_array_n.ItemCount <= 0 Then GoTo BEFORE_EXIT
         
         ReDim pdata(f109_array_n.ColumnCount) As String
         For i = 0 To f109_array_n.ColumnCount - 1
             If Not GetDataDetail(F109_ARRAY.DETAIL_PAY, pdata(i), rowIndex, i) Then GoTo BEFORE_EXIT
         Next
   End Select

   GetRowDataDetail = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetRowDataDetail")
   Err.Raise gErrhandler.LastErrNo, "GetRowDataDetail", gErrhandler.LastErrMsg
End Function

Private Sub Class_Initialize()
On Error GoTo ErrHandle
    
   Set f109_array_d = New CgrdArray
   Set f109_array_n = New CgrdArray
       
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Class_Initialize")
   Err.Raise gErrhandler.LastErrNo, "Class_Initialize", gErrhandler.LastErrMsg
End Sub

Private Sub Class_Terminate()
On Error GoTo ErrHandle
    
   Set f109_array_d = Nothing
   Set f109_array_n = Nothing
    
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Class_Terminate")
   Err.Raise gErrhandler.LastErrNo, "Class_Terminate", gErrhandler.LastErrMsg
End Sub
