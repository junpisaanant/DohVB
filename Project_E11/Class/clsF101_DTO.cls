VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsF101_DTO"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME As String = "clsF101"

Private e6vat As clsE6Service_DTO

Private f20_date_fr As String  ' Use For Call SrhF101 Only
Private f20_date_to As String  ' Use For Call SrhF101 Only
Private f101_date_fr As String  ' Use For Call LstF101, SrhF101 Only
Private f101_date_to As String  ' Use For Call LstF101, SrhF101 Only

Private expect_date_fr As String  'Use For Part_Type = S and expect_date_type = d
Private expect_date_to As String  'Use For Part_Type = S and expect_date_type = d
Private service_type As String 'Use For Part_Type = S
Private ref_doc_no As String 'Use For Part_Type = S
Private ref_doc_date As String 'Use For Part_Type = S

Private last_f101_no As String ' BackUp f101_no When GetF101

Private f101_id As String
Private f101_no As String
Private f101_date As String
Private inform As String
Private subject As String
Private reason As String
Private procure_method As String
Private procure_method_desc As String
Private part_type As String
Private part_type_desc As String
Private procure_reason As String
Private expect_price As String
Private expect_date As String
Private expect_date_type As String
Private vat_type As String
Private vat_rate As String
Private vat_amt As String
Private tot_amt_novat As String
Private doc_status As String
Private req_status As String
Private req_bg_step As String
Private reserve_status As String
Private tot_list As String
Private tot_amount As String
Private create_user As String
Private create_datetime As String
Private update_user As String
Private update_datetime As String
Private budget_equip_ttype As String
Private tender1_name As String
Private tender1_pos As String
Private tender2_name As String
Private tender2_pos As String
Private tender3_name As String
Private tender3_pos As String
Private tender4_name As String
Private tender4_pos As String
Private tender5_name As String
Private tender5_pos As String
Private tender6_name As String
Private tender6_pos As String
Private tender7_name As String
Private tender7_pos As String
Private tender1_res As String
Private tender2_res As String
Private tender3_res As String
Private tender4_res As String
Private tender5_res As String
Private tender6_res As String
Private tender7_res As String
Private examine1_name As String
Private examine1_pos As String
Private examine1_res As String
Private examine2_name As String
Private examine2_pos As String
Private examine2_res As String
Private examine3_name As String
Private examine3_pos As String
Private examine3_res As String
Private examine4_name As String
Private examine4_pos As String
Private examine4_res As String
Private examine5_name As String
Private examine5_pos As String
Private examine5_res As String
Private assess1_name As String
Private assess1_pos As String
Private assess2_name As String
Private assess2_pos As String
Private assess3_name As String
Private assess3_pos As String
Private receive_case1_name As String
Private receive_case1_pos As String
Private receive_case2_name As String
Private receive_case2_pos As String
Private committee1_name As String
Private committee1_pos As String
Private committee2_name As String
Private committee2_pos As String
Private committee3_name As String
Private committee3_pos As String
Private remark1 As String
Private remark2 As String
Private remark3 As String
Private remark4 As String
Private remark5 As String
Private propose_name As String
Private propose_pos As String
Private propose_date As String
Private control_budget_name As String
Private control_budget_pos As String
Private control_budget_date As String
Private audit_name As String
Private audit_pos As String
Private audit_date As String
Private approve_name As String
Private approve_pos As String
Private approve_date As String

Private row_count As Integer
Private e_rec_count As Integer
Private p_rec_count As Integer
Private s_rec_count As Integer
Private f_rec_count As Integer

Private e_f101_d_id As String
Private e_f101_order_no As String
Private e_order_detail As String
Private e_eq_type_code As String
Private e_eq_type_name As String
Private e_unit_id As String
Private e_unit_code As String
Private e_unit_name As String
Private e_quantity As String
Private e_last_price_date As String
Private e_last_price As String
Private e_last_price_novat As String
Private e_quotation_price As String
Private e_tot_quotation_price As String
Private p_f101_p_id As String
Private p_f101_order_no As String
Private p_order_detail As String
Private p_asset_off_eq_id As String
Private p_asset_off_eq_code As String
Private p_asset_off_eq_name As String
Private p_off_eq_type_code As String
Private P_OFF_EQ_TYPE_NAME As String
Private p_unit_id As String
Private p_unit_code As String
Private p_unit_name As String
Private p_quantity As String
Private p_last_price_date As String
Private p_last_price As String
Private p_last_price_novat As String
Private p_quotation_price As String
Private p_tot_quotation_price As String

Private s_f101_s_id As String
Private s_f101_order_no As String
Private s_f409_id As String
Private s_f409_no As String
Private s_f409_d_id As String
Private s_off_eq_id As String
Private s_off_eq_no As String
Private s_service_desc As String
Private s_unit As String
Private s_quantity As String
Private s_last_price_date As String
Private s_last_price As String
Private s_last_price_novat As String
Private s_quotation_price As String
Private s_tot_quotation_price As String
Private s_remark As String


Private f409_id As String
Private f409_d_id As String
Private f409_no As String
Private f20_id As String
Private f20_no As String
Private f20_part_type As String

Private cArrayDetail As CgrdArray
Private cArrayDetail_F20 As CgrdArray
Private cArrayDetail_Acc As CgrdArray

Public Property Get GET_E6VAT() As clsE6Service_DTO
      Set GET_E6VAT = e6vat
End Property

Public Property Let SET_E6VAT(val As clsE6Service_DTO)
      Set e6vat = val
End Property

Public Property Get GET_F20_DATE_FR() As String
      GET_F20_DATE_FR = f20_date_fr
End Property

Public Property Let SET_F20_DATE_FR(val As String)
      f20_date_fr = val
End Property

Public Property Get GET_F20_DATE_TO() As String
      GET_F20_DATE_TO = f20_date_to
End Property

Public Property Let SET_F20_DATE_TO(val As String)
      f20_date_to = val
End Property

Public Property Get GET_F101_DATE_FR() As String
      GET_F101_DATE_FR = f101_date_fr
End Property

Public Property Let SET_F101_DATE_FR(val As String)
      f101_date_fr = val
End Property

Public Property Get GET_F101_DATE_TO() As String
      GET_F101_DATE_TO = f101_date_to
End Property

Public Property Let SET_F101_DATE_TO(val As String)
      f101_date_to = val
End Property

Public Property Get GET_EXPECT_DATE_FR() As String
      GET_EXPECT_DATE_FR = expect_date_fr
End Property

Public Property Let SET_EXPECT_DATE_FR(val As String)
      expect_date_fr = val
End Property

Public Property Get GET_EXPECT_DATE_TO() As String
      GET_EXPECT_DATE_TO = expect_date_to
End Property

Public Property Let SET_EXPECT_DATE_TO(val As String)
      expect_date_to = val
End Property

Public Property Get GET_SERVICE_TYPE() As String
      GET_SERVICE_TYPE = service_type
End Property

Public Property Let SET_SERVICE_TYPE(val As String)
      service_type = val
End Property

Public Property Get GET_REF_DOC_NO() As String
      GET_REF_DOC_NO = ref_doc_no
End Property

Public Property Let SET_REF_DOC_NO(val As String)
      ref_doc_no = val
End Property

Public Property Get GET_REF_DOC_DATE() As String
      GET_REF_DOC_DATE = ref_doc_date
End Property

Public Property Let SET_REF_DOC_DATE(val As String)
      ref_doc_date = val
End Property

Public Property Get GET_F20_PART_TYPE() As String
      GET_F20_PART_TYPE = f20_part_type
End Property

Public Property Let SET_F20_PART_TYPE(val As String)
      f20_part_type = val
End Property

Public Property Get GET_ROW_COUNT() As Integer
      GET_ROW_COUNT = row_count
End Property

Public Property Let SET_ROW_COUNT(val As String)
      row_count = val
End Property

Public Property Get GET_E_REC_COUNT() As String
      GET_E_REC_COUNT = e_rec_count
End Property

Public Property Let SET_E_REC_COUNT(val As String)
      e_rec_count = val
End Property

Public Property Get GET_P_REC_COUNT() As String
      GET_P_REC_COUNT = p_rec_count
End Property

Public Property Let SET_P_REC_COUNT(val As String)
      p_rec_count = val
End Property

Public Property Get GET_S_REC_COUNT() As String
      GET_S_REC_COUNT = s_rec_count
End Property

Public Property Let SET_S_REC_COUNT(val As String)
      s_rec_count = val
End Property

Public Property Get GET_F_REC_COUNT() As String
      GET_F_REC_COUNT = f_rec_count
End Property

Public Property Let SET_F_REC_COUNT(val As String)
      f_rec_count = val
End Property

Public Property Get GET_LAST_F101_NO() As String
      GET_LAST_F101_NO = last_f101_no
End Property

Public Property Let SET_LAST_F101_NO(val As String)
      last_f101_no = val
End Property

Public Property Get GET_F101_ID() As String
      GET_F101_ID = f101_id
End Property

Public Property Let SET_F101_ID(val As String)
      f101_id = val
End Property

Public Property Get GET_F101_NO() As String
      GET_F101_NO = f101_no
End Property

Public Property Let SET_F101_NO(val As String)
      f101_no = val
End Property

Public Property Get GET_F101_DATE() As String
      GET_F101_DATE = f101_date
End Property

Public Property Let SET_F101_DATE(val As String)
      f101_date = val
End Property

Public Property Get GET_INFORM() As String
      GET_INFORM = inform
End Property

Public Property Let SET_INFORM(val As String)
      inform = val
End Property

Public Property Get GET_SUBJECT() As String
      GET_SUBJECT = subject
End Property

Public Property Let SET_SUBJECT(val As String)
      subject = val
End Property

Public Property Get GET_REASON() As String
      GET_REASON = reason
End Property

Public Property Let SET_REASON(val As String)
      reason = val
End Property

Public Property Get GET_PROCURE_METHOD() As String
      GET_PROCURE_METHOD = procure_method
End Property

Public Property Let SET_PROCURE_METHOD(val As String)
      procure_method = val
End Property

Public Property Get GET_PROCURE_METHOD_DESC() As String
      GET_PROCURE_METHOD_DESC = procure_method_desc
End Property

Public Property Let SET_PROCURE_METHOD_DESC(val As String)
      procure_method_desc = val
End Property

Public Property Get GET_PART_TYPE() As String
      GET_PART_TYPE = part_type
End Property

Public Property Let SET_PART_TYPE(val As String)
      part_type = val
End Property

Public Property Get GET_PART_TYPE_DESC() As String
      GET_PART_TYPE_DESC = part_type_desc
End Property

Public Property Let SET_PART_TYPE_DESC(val As String)
      part_type_desc = val
End Property

Public Property Get GET_PROCURE_REASON() As String
      GET_PROCURE_REASON = procure_reason
End Property

Public Property Let SET_PROCURE_REASON(val As String)
      procure_reason = val
End Property

Public Property Get GET_EXPECT_PRICE() As String
      GET_EXPECT_PRICE = expect_price
End Property

Public Property Let SET_EXPECT_PRICE(val As String)
      expect_price = val
End Property

Public Property Get GET_EXPECT_DATE() As String
      GET_EXPECT_DATE = expect_date
End Property

Public Property Let SET_EXPECT_DATE(val As String)
      expect_date = val
End Property

Public Property Get GET_EXPECT_DATE_TYPE() As String
      GET_EXPECT_DATE_TYPE = expect_date_type
End Property

Public Property Let SET_EXPECT_DATE_TYPE(val As String)
      expect_date_type = val
End Property

Public Property Get GET_VAT_TYPE() As String
      GET_VAT_TYPE = vat_type
End Property

Public Property Let SET_VAT_TYPE(val As String)
      vat_type = val
End Property

Public Property Get GET_VAT_RATE() As String
      GET_VAT_RATE = vat_rate
End Property

Public Property Let SET_VAT_RATE(val As String)
      vat_rate = val
End Property

Public Property Get GET_VAT_AMT() As String
      GET_VAT_AMT = vat_amt
End Property

Public Property Let SET_VAT_AMT(val As String)
      vat_amt = val
End Property

Public Property Get GET_TOT_AMT_NOVAT() As String
      GET_TOT_AMT_NOVAT = tot_amt_novat
End Property

Public Property Let SET_TOT_AMT_NOVAT(val As String)
      tot_amt_novat = val
End Property

Public Property Get GET_DOC_STATUS() As String
      GET_DOC_STATUS = doc_status
End Property

Public Property Let SET_DOC_STATUS(val As String)
      doc_status = val
End Property

Public Property Get GET_REQ_STATUS() As String
      GET_REQ_STATUS = req_status
End Property

Public Property Let SET_REQ_STATUS(val As String)
      req_status = val
End Property

Public Property Get GET_REQ_BG_STEP() As String
      GET_REQ_BG_STEP = req_bg_step
End Property

Public Property Let SET_REQ_BG_STEP(val As String)
      req_bg_step = val
End Property

Public Property Get GET_RESERVE_STATUS() As String
      GET_RESERVE_STATUS = reserve_status
End Property

Public Property Let SET_RESERVE_STATUS(val As String)
      reserve_status = val
End Property

Public Property Get GET_TOT_LIST() As String
      GET_TOT_LIST = tot_list
End Property

Public Property Let SET_TOT_LIST(val As String)
      tot_list = val
End Property

Public Property Get GET_TOT_AMOUNT() As String
      GET_TOT_AMOUNT = tot_amount
End Property

Public Property Let SET_TOT_AMOUNT(val As String)
      tot_amount = val
End Property

Public Property Get GET_CREATE_USER() As String
      GET_CREATE_USER = create_user
End Property

Public Property Let SET_CREATE_USER(val As String)
      create_user = val
End Property

Public Property Get GET_CREATE_DATETIME() As String
      GET_CREATE_DATETIME = create_datetime
End Property

Public Property Let SET_CREATE_DATETIME(val As String)
      create_datetime = val
End Property

Public Property Get GET_UPDATE_USER() As String
      GET_UPDATE_USER = update_user
End Property

Public Property Let SET_UPDATE_USER(val As String)
      update_user = val
End Property

Public Property Get GET_UPDATE_DATETIME() As String
      GET_UPDATE_DATETIME = update_datetime
End Property

Public Property Let SET_UPDATE_DATETIME(val As String)
      update_datetime = val
End Property

Public Property Get GET_BUDGET_EQUIP_TTYPE() As String
      GET_BUDGET_EQUIP_TTYPE = budget_equip_ttype
End Property

Public Property Let SET_BUDGET_EQUIP_TTYPE(val As String)
      budget_equip_ttype = val
End Property

Public Property Get GET_TENDER1_NAME() As String
      GET_TENDER1_NAME = tender1_name
End Property

Public Property Let SET_TENDER1_NAME(val As String)
      tender1_name = val
End Property

Public Property Get GET_TENDER1_POS() As String
      GET_TENDER1_POS = tender1_pos
End Property

Public Property Let SET_TENDER1_POS(val As String)
      tender1_pos = val
End Property

Public Property Get GET_TENDER2_NAME() As String
      GET_TENDER2_NAME = tender2_name
End Property

Public Property Let SET_TENDER2_NAME(val As String)
      tender2_name = val
End Property

Public Property Get GET_TENDER2_POS() As String
      GET_TENDER2_POS = tender2_pos
End Property

Public Property Let SET_TENDER2_POS(val As String)
      tender2_pos = val
End Property

Public Property Get GET_TENDER3_NAME() As String
      GET_TENDER3_NAME = tender3_name
End Property

Public Property Let SET_TENDER3_NAME(val As String)
      tender3_name = val
End Property

Public Property Get GET_TENDER3_POS() As String
      GET_TENDER3_POS = tender3_pos
End Property

Public Property Let SET_TENDER3_POS(val As String)
      tender3_pos = val
End Property

Public Property Get GET_TENDER4_NAME() As String
      GET_TENDER4_NAME = tender4_name
End Property

Public Property Let SET_TENDER4_NAME(val As String)
      tender4_name = val
End Property

Public Property Get GET_TENDER4_POS() As String
      GET_TENDER4_POS = tender4_pos
End Property

Public Property Let SET_TENDER4_POS(val As String)
      tender4_pos = val
End Property

Public Property Get GET_TENDER5_NAME() As String
      GET_TENDER5_NAME = tender5_name
End Property

Public Property Let SET_TENDER5_NAME(val As String)
      tender5_name = val
End Property

Public Property Get GET_TENDER5_POS() As String
      GET_TENDER5_POS = tender5_pos
End Property

Public Property Let SET_TENDER5_POS(val As String)
      tender5_pos = val
End Property

Public Property Get GET_TENDER6_NAME() As String
      GET_TENDER6_NAME = tender6_name
End Property

Public Property Let SET_TENDER6_NAME(val As String)
      tender6_name = val
End Property

Public Property Get GET_TENDER6_POS() As String
      GET_TENDER6_POS = tender6_pos
End Property

Public Property Let SET_TENDER6_POS(val As String)
      tender6_pos = val
End Property

Public Property Get GET_TENDER7_NAME() As String
      GET_TENDER7_NAME = tender7_name
End Property

Public Property Let SET_TENDER7_NAME(val As String)
      tender7_name = val
End Property

Public Property Get GET_TENDER7_POS() As String
      GET_TENDER7_POS = tender7_pos
End Property

Public Property Let SET_TENDER7_POS(val As String)
      tender7_pos = val
End Property

Public Property Get GET_TENDER1_RES() As String
      GET_TENDER1_RES = tender1_res
End Property

Public Property Let SET_TENDER1_RES(val As String)
      tender1_res = val
End Property

Public Property Get GET_TENDER2_RES() As String
      GET_TENDER2_RES = tender2_res
End Property

Public Property Let SET_TENDER2_RES(val As String)
      tender2_res = val
End Property

Public Property Get GET_TENDER3_RES() As String
      GET_TENDER3_RES = tender3_res
End Property

Public Property Let SET_TENDER3_RES(val As String)
      tender3_res = val
End Property

Public Property Get GET_TENDER4_RES() As String
      GET_TENDER4_RES = tender4_res
End Property

Public Property Let SET_TENDER4_RES(val As String)
      tender4_res = val
End Property

Public Property Get GET_TENDER5_RES() As String
      GET_TENDER5_RES = tender5_res
End Property

Public Property Let SET_TENDER5_RES(val As String)
      tender5_res = val
End Property

Public Property Get GET_TENDER6_RES() As String
      GET_TENDER6_RES = tender6_res
End Property

Public Property Let SET_TENDER6_RES(val As String)
      tender6_res = val
End Property

Public Property Get GET_TENDER7_RES() As String
      GET_TENDER7_RES = tender7_res
End Property

Public Property Let SET_TENDER7_RES(val As String)
      tender7_res = val
End Property

Public Property Get GET_EXAMINE1_NAME() As String
      GET_EXAMINE1_NAME = examine1_name
End Property

Public Property Let SET_EXAMINE1_NAME(val As String)
      examine1_name = val
End Property

Public Property Get GET_EXAMINE1_POS() As String
      GET_EXAMINE1_POS = examine1_pos
End Property

Public Property Let SET_EXAMINE1_POS(val As String)
      examine1_pos = val
End Property

Public Property Get GET_EXAMINE1_RES() As String
      GET_EXAMINE1_RES = examine1_res
End Property

Public Property Let SET_EXAMINE1_RES(val As String)
      examine1_res = val
End Property

Public Property Get GET_EXAMINE2_NAME() As String
      GET_EXAMINE2_NAME = examine2_name
End Property

Public Property Let SET_EXAMINE2_NAME(val As String)
      examine2_name = val
End Property

Public Property Get GET_EXAMINE2_POS() As String
      GET_EXAMINE2_POS = examine2_pos
End Property

Public Property Let SET_EXAMINE2_POS(val As String)
      examine2_pos = val
End Property

Public Property Get GET_EXAMINE2_RES() As String
      GET_EXAMINE2_RES = examine2_res
End Property

Public Property Let SET_EXAMINE2_RES(val As String)
      examine2_res = val
End Property

Public Property Get GET_EXAMINE3_NAME() As String
      GET_EXAMINE3_NAME = examine3_name
End Property

Public Property Let SET_EXAMINE3_NAME(val As String)
      examine3_name = val
End Property

Public Property Get GET_EXAMINE3_POS() As String
      GET_EXAMINE3_POS = examine3_pos
End Property

Public Property Let SET_EXAMINE3_POS(val As String)
      examine3_pos = val
End Property

Public Property Get GET_EXAMINE3_RES() As String
      GET_EXAMINE3_RES = examine3_res
End Property

Public Property Let SET_EXAMINE3_RES(val As String)
      examine3_res = val
End Property

Public Property Get GET_EXAMINE4_NAME() As String
      GET_EXAMINE4_NAME = examine4_name
End Property

Public Property Let SET_EXAMINE4_NAME(val As String)
      examine4_name = val
End Property

Public Property Get GET_EXAMINE4_POS() As String
      GET_EXAMINE4_POS = examine4_pos
End Property

Public Property Let SET_EXAMINE4_POS(val As String)
      examine4_pos = val
End Property

Public Property Get GET_EXAMINE4_RES() As String
      GET_EXAMINE4_RES = examine4_res
End Property

Public Property Let SET_EXAMINE4_RES(val As String)
      examine4_res = val
End Property

Public Property Get GET_EXAMINE5_NAME() As String
      GET_EXAMINE5_NAME = examine5_name
End Property

Public Property Let SET_EXAMINE5_NAME(val As String)
      examine5_name = val
End Property

Public Property Get GET_EXAMINE5_POS() As String
      GET_EXAMINE5_POS = examine5_pos
End Property

Public Property Let SET_EXAMINE5_POS(val As String)
      examine5_pos = val
End Property

Public Property Get GET_EXAMINE5_RES() As String
      GET_EXAMINE5_RES = examine5_res
End Property

Public Property Let SET_EXAMINE5_RES(val As String)
      examine5_res = val
End Property

Public Property Get GET_ASSESS1_NAME() As String
      GET_ASSESS1_NAME = assess1_name
End Property

Public Property Let SET_ASSESS1_NAME(val As String)
      assess1_name = val
End Property

Public Property Get GET_ASSESS1_POS() As String
      GET_ASSESS1_POS = assess1_pos
End Property

Public Property Let SET_ASSESS1_POS(val As String)
      assess1_pos = val
End Property

Public Property Get GET_ASSESS2_NAME() As String
      GET_ASSESS2_NAME = assess2_name
End Property

Public Property Let SET_ASSESS2_NAME(val As String)
      assess2_name = val
End Property

Public Property Get GET_ASSESS2_POS() As String
      GET_ASSESS2_POS = assess2_pos
End Property

Public Property Let SET_ASSESS2_POS(val As String)
      assess2_pos = val
End Property

Public Property Get GET_ASSESS3_NAME() As String
      GET_ASSESS3_NAME = assess3_name
End Property

Public Property Let SET_ASSESS3_NAME(val As String)
      assess3_name = val
End Property

Public Property Get GET_ASSESS3_POS() As String
      GET_ASSESS3_POS = assess3_pos
End Property

Public Property Let SET_ASSESS3_POS(val As String)
      assess3_pos = val
End Property

Public Property Get GET_RECEIVE_CASE1_NAME() As String
      GET_RECEIVE_CASE1_NAME = receive_case1_name
End Property

Public Property Let SET_RECEIVE_CASE1_NAME(val As String)
      receive_case1_name = val
End Property

Public Property Get GET_RECEIVE_CASE1_POS() As String
      GET_RECEIVE_CASE1_POS = receive_case1_pos
End Property

Public Property Let SET_RECEIVE_CASE1_POS(val As String)
      receive_case1_pos = val
End Property

Public Property Get GET_RECEIVE_CASE2_NAME() As String
      GET_RECEIVE_CASE2_NAME = receive_case2_name
End Property

Public Property Let SET_RECEIVE_CASE2_NAME(val As String)
      receive_case2_name = val
End Property

Public Property Get GET_RECEIVE_CASE2_POS() As String
      GET_RECEIVE_CASE2_POS = receive_case2_pos
End Property

Public Property Let SET_RECEIVE_CASE2_POS(val As String)
      receive_case2_pos = val
End Property

Public Property Get GET_COMMITTEE1_NAME() As String
      GET_COMMITTEE1_NAME = committee1_name
End Property

Public Property Let SET_COMMITTEE1_NAME(val As String)
      committee1_name = val
End Property

Public Property Get GET_COMMITTEE1_POS() As String
      GET_COMMITTEE1_POS = committee1_pos
End Property

Public Property Let SET_COMMITTEE1_POS(val As String)
      committee1_pos = val
End Property

Public Property Get GET_COMMITTEE2_NAME() As String
      GET_COMMITTEE2_NAME = committee2_name
End Property

Public Property Let SET_COMMITTEE2_NAME(val As String)
      committee2_name = val
End Property

Public Property Get GET_COMMITTEE2_POS() As String
      GET_COMMITTEE2_POS = committee2_pos
End Property

Public Property Let SET_COMMITTEE2_POS(val As String)
      committee2_pos = val
End Property

Public Property Get GET_COMMITTEE3_NAME() As String
      GET_COMMITTEE3_NAME = committee3_name
End Property

Public Property Let SET_COMMITTEE3_NAME(val As String)
      committee3_name = val
End Property

Public Property Get GET_COMMITTEE3_POS() As String
      GET_COMMITTEE3_POS = committee3_pos
End Property

Public Property Let SET_COMMITTEE3_POS(val As String)
      committee3_pos = val
End Property

Public Property Get GET_REMARK1() As String
      GET_REMARK1 = remark1
End Property

Public Property Let SET_REMARK1(val As String)
      remark1 = val
End Property

Public Property Get GET_REMARK2() As String
      GET_REMARK2 = remark2
End Property

Public Property Let SET_REMARK2(val As String)
      remark2 = val
End Property

Public Property Get GET_REMARK3() As String
      GET_REMARK3 = remark3
End Property

Public Property Let SET_REMARK3(val As String)
      remark3 = val
End Property

Public Property Get GET_REMARK4() As String
      GET_REMARK4 = remark4
End Property

Public Property Let SET_REMARK4(val As String)
      remark4 = val
End Property

Public Property Get GET_REMARK5() As String
      GET_REMARK5 = remark5
End Property

Public Property Let SET_REMARK5(val As String)
      remark5 = val
End Property

Public Property Get GET_PROPOSE_NAME() As String
      GET_PROPOSE_NAME = propose_name
End Property

Public Property Let SET_PROPOSE_NAME(val As String)
      propose_name = val
End Property

Public Property Get GET_PROPOSE_POS() As String
      GET_PROPOSE_POS = propose_pos
End Property

Public Property Let SET_PROPOSE_POS(val As String)
      propose_pos = val
End Property

Public Property Get GET_PROPOSE_DATE() As String
      GET_PROPOSE_DATE = propose_date
End Property

Public Property Let SET_PROPOSE_DATE(val As String)
      propose_date = val
End Property

Public Property Get GET_CONTROL_BUDGET_NAME() As String
      GET_CONTROL_BUDGET_NAME = control_budget_name
End Property

Public Property Let SET_CONTROL_BUDGET_NAME(val As String)
      control_budget_name = val
End Property

Public Property Get GET_CONTROL_BUDGET_POS() As String
      GET_CONTROL_BUDGET_POS = control_budget_pos
End Property

Public Property Let SET_CONTROL_BUDGET_POS(val As String)
      control_budget_pos = val
End Property

Public Property Get GET_CONTROL_BUDGET_DATE() As String
      GET_CONTROL_BUDGET_DATE = control_budget_date
End Property

Public Property Let SET_CONTROL_BUDGET_DATE(val As String)
      control_budget_date = val
End Property

Public Property Get GET_AUDIT_NAME() As String
      GET_AUDIT_NAME = audit_name
End Property

Public Property Let SET_AUDIT_NAME(val As String)
      audit_name = val
End Property

Public Property Get GET_AUDIT_POS() As String
      GET_AUDIT_POS = audit_pos
End Property

Public Property Let SET_AUDIT_POS(val As String)
      audit_pos = val
End Property

Public Property Get GET_AUDIT_DATE() As String
      GET_AUDIT_DATE = audit_date
End Property

Public Property Let SET_AUDIT_DATE(val As String)
      audit_date = val
End Property

Public Property Get GET_APPROVE_NAME() As String
      GET_APPROVE_NAME = approve_name
End Property

Public Property Let SET_APPROVE_NAME(val As String)
      approve_name = val
End Property

Public Property Get GET_APPROVE_POS() As String
      GET_APPROVE_POS = approve_pos
End Property

Public Property Let SET_APPROVE_POS(val As String)
      approve_pos = val
End Property

Public Property Get GET_APPROVE_DATE() As String
      GET_APPROVE_DATE = approve_date
End Property

Public Property Let SET_APPROVE_DATE(val As String)
      approve_date = val
End Property

Public Property Get GET_E_F101_D_ID() As String
      GET_E_F101_D_ID = e_f101_d_id
End Property

Public Property Let SET_E_F101_D_ID(val As String)
      e_f101_d_id = val
End Property

Public Property Get GET_E_F101_ORDER_NO() As String
      GET_E_F101_ORDER_NO = e_f101_order_no
End Property

Public Property Let SET_E_F101_ORDER_NO(val As String)
      e_f101_order_no = val
End Property

Public Property Get GET_E_ORDER_DETAIL() As String
      GET_E_ORDER_DETAIL = e_order_detail
End Property

Public Property Let SET_E_ORDER_DETAIL(val As String)
      e_order_detail = val
End Property

Public Property Get GET_E_EQ_TYPE_CODE() As String
      GET_E_EQ_TYPE_CODE = e_eq_type_code
End Property

Public Property Let SET_E_EQ_TYPE_CODE(val As String)
      e_eq_type_code = val
End Property

Public Property Get GET_E_EQ_TYPE_NAME() As String
      GET_E_EQ_TYPE_NAME = e_eq_type_name
End Property

Public Property Let SET_E_EQ_TYPE_NAME(val As String)
      e_eq_type_name = val
End Property

Public Property Get GET_E_UNIT_ID() As String
      GET_E_UNIT_ID = e_unit_id
End Property

Public Property Let SET_E_UNIT_ID(val As String)
      e_unit_id = val
End Property

Public Property Get GET_E_UNIT_CODE() As String
      GET_E_UNIT_CODE = e_unit_code
End Property

Public Property Let SET_E_UNIT_CODE(val As String)
      e_unit_code = val
End Property

Public Property Get GET_E_UNIT_NAME() As String
      GET_E_UNIT_NAME = e_unit_name
End Property

Public Property Let SET_E_UNIT_NAME(val As String)
      e_unit_name = val
End Property

Public Property Get GET_E_QUANTITY() As String
      GET_E_QUANTITY = e_quantity
End Property

Public Property Let SET_E_QUANTITY(val As String)
      e_quantity = val
End Property

Public Property Get GET_E_LAST_PRICE_DATE() As String
      GET_E_LAST_PRICE_DATE = e_last_price_date
End Property

Public Property Let SET_E_LAST_PRICE_DATE(val As String)
      e_last_price_date = val
End Property

Public Property Get GET_E_LAST_PRICE() As String
      GET_E_LAST_PRICE = e_last_price
End Property

Public Property Let SET_E_LAST_PRICE(val As String)
      e_last_price = val
End Property

Public Property Get GET_E_LAST_PRICE_NOVAT() As String
      GET_E_LAST_PRICE_NOVAT = e_last_price_novat
End Property

Public Property Let SET_E_LAST_PRICE_NOVAT(val As String)
      e_last_price_novat = val
End Property

Public Property Get GET_E_QUOTATION_PRICE() As String
      GET_E_QUOTATION_PRICE = e_quotation_price
End Property

Public Property Let SET_E_QUOTATION_PRICE(val As String)
      e_quotation_price = val
End Property

Public Property Get GET_E_TOT_QUOTATION_PRICE() As String
      GET_E_TOT_QUOTATION_PRICE = e_tot_quotation_price
End Property

Public Property Let SET_E_TOT_QUOTATION_PRICE(val As String)
      e_tot_quotation_price = val
End Property

Public Property Get GET_P_F101_P_ID() As String
      GET_P_F101_P_ID = p_f101_p_id
End Property

Public Property Let SET_P_F101_P_ID(val As String)
      p_f101_p_id = val
End Property

Public Property Get GET_P_F101_ORDER_NO() As String
      GET_P_F101_ORDER_NO = p_f101_order_no
End Property

Public Property Let SET_P_F101_ORDER_NO(val As String)
      p_f101_order_no = val
End Property

Public Property Get GET_P_ORDER_DETAIL() As String
      GET_P_ORDER_DETAIL = p_order_detail
End Property

Public Property Let SET_P_ORDER_DETAIL(val As String)
      p_order_detail = val
End Property

Public Property Get GET_P_ASSET_OFF_EQ_ID() As String
      GET_P_ASSET_OFF_EQ_ID = p_asset_off_eq_id
End Property

Public Property Let SET_P_ASSET_OFF_EQ_ID(val As String)
      p_asset_off_eq_id = val
End Property

Public Property Get GET_P_ASSET_OFF_EQ_CODE() As String
      GET_P_ASSET_OFF_EQ_CODE = p_asset_off_eq_code
End Property

Public Property Let SET_P_ASSET_OFF_EQ_CODE(val As String)
      p_asset_off_eq_code = val
End Property

Public Property Get GET_P_ASSET_OFF_EQ_NAME() As String
      GET_P_ASSET_OFF_EQ_NAME = p_asset_off_eq_name
End Property

Public Property Let SET_P_ASSET_OFF_EQ_NAME(val As String)
      p_asset_off_eq_name = val
End Property

Public Property Get GET_P_OFF_EQ_TYPE_CODE() As String
      GET_P_OFF_EQ_TYPE_CODE = p_off_eq_type_code
End Property

Public Property Let SET_P_OFF_EQ_TYPE_CODE(val As String)
      p_off_eq_type_code = val
End Property

Public Property Get GET_P_OFF_EQ_TYPE_NAME() As String
      GET_P_OFF_EQ_TYPE_NAME = P_OFF_EQ_TYPE_NAME
End Property

Public Property Let SET_P_OFF_EQ_TYPE_NAME(val As String)
      P_OFF_EQ_TYPE_NAME = val
End Property

Public Property Get GET_P_UNIT_ID() As String
      GET_P_UNIT_ID = p_unit_id
End Property

Public Property Let SET_P_UNIT_ID(val As String)
      p_unit_id = val
End Property

Public Property Get GET_P_UNIT_CODE() As String
      GET_P_UNIT_CODE = p_unit_code
End Property

Public Property Let SET_P_UNIT_CODE(val As String)
      p_unit_code = val
End Property

Public Property Get GET_P_UNIT_NAME() As String
      GET_P_UNIT_NAME = p_unit_name
End Property

Public Property Let SET_P_UNIT_NAME(val As String)
      p_unit_name = val
End Property

Public Property Get GET_P_QUANTITY() As String
      GET_P_QUANTITY = p_quantity
End Property

Public Property Let SET_P_QUANTITY(val As String)
      p_quantity = val
End Property

Public Property Get GET_P_LAST_PRICE_DATE() As String
      GET_P_LAST_PRICE_DATE = p_last_price_date
End Property

Public Property Let SET_P_LAST_PRICE_DATE(val As String)
      p_last_price_date = val
End Property

Public Property Get GET_P_LAST_PRICE() As String
      GET_P_LAST_PRICE = p_last_price
End Property

Public Property Let SET_P_LAST_PRICE(val As String)
      p_last_price = val
End Property

Public Property Get GET_P_LAST_PRICE_NOVAT() As String
      GET_P_LAST_PRICE_NOVAT = p_last_price_novat
End Property

Public Property Let SET_P_LAST_PRICE_NOVAT(val As String)
      p_last_price_novat = val
End Property

Public Property Get GET_P_QUOTATION_PRICE() As String
      GET_P_QUOTATION_PRICE = p_quotation_price
End Property

Public Property Let SET_P_QUOTATION_PRICE(val As String)
      p_quotation_price = val
End Property

Public Property Get GET_P_TOT_QUOTATION_PRICE() As String
      GET_P_TOT_QUOTATION_PRICE = p_tot_quotation_price
End Property

Public Property Let SET_P_TOT_QUOTATION_PRICE(val As String)
      p_tot_quotation_price = val
End Property

Public Property Get GET_S_F101_S_ID() As String
      GET_S_F101_S_ID = s_f101_s_id
End Property

Public Property Let SET_S_F101_S_ID(val As String)
      s_f101_s_id = val
End Property

Public Property Get GET_S_F101_ORDER_NO() As String
      GET_S_F101_ORDER_NO = s_f101_order_no
End Property

Public Property Let SET_S_F101_ORDER_NO(val As String)
      s_f101_order_no = val
End Property

Public Property Get GET_S_F409_ID() As String
      GET_S_F409_ID = s_f409_id
End Property

Public Property Let SET_S_F409_ID(val As String)
      s_f409_id = val
End Property

Public Property Get GET_F409_ID() As String
      GET_F409_ID = f409_id
End Property

Public Property Let SET_F409_ID(val As String)
      f409_id = val
End Property

Public Property Get GET_F409_D_ID() As String
      GET_F409_D_ID = f409_d_id
End Property

Public Property Let SET_F409_D_ID(val As String)
      f409_d_id = val
End Property

Public Property Get GET_F409_NO() As String
      GET_F409_NO = f409_no
End Property

Public Property Let SET_F409_NO(val As String)
      f409_no = val
End Property

Public Property Get GET_S_F409_NO() As String
      GET_S_F409_NO = s_f409_no
End Property

Public Property Let SET_S_F409_NO(val As String)
      s_f409_no = val
End Property

Public Property Get GET_S_F409_D_ID() As String
      GET_S_F409_D_ID = s_f409_d_id
End Property

Public Property Let SET_S_F409_D_ID(val As String)
      s_f409_d_id = val
End Property

Public Property Get GET_S_OFF_EQ_ID() As String
      GET_S_OFF_EQ_ID = s_off_eq_id
End Property

Public Property Let SET_S_OFF_EQ_ID(val As String)
      s_off_eq_id = val
End Property

Public Property Get GET_S_OFF_EQ_NO() As String
      GET_S_OFF_EQ_NO = s_off_eq_no
End Property

Public Property Let SET_S_OFF_EQ_NO(val As String)
      s_off_eq_no = val
End Property

Public Property Get GET_S_SERVICE_DESC() As String
      GET_S_SERVICE_DESC = s_service_desc
End Property

Public Property Let SET_S_SERVICE_DESC(val As String)
      s_service_desc = val
End Property

Public Property Get GET_S_UNIT() As String
      GET_S_UNIT = s_unit
End Property

Public Property Let SET_S_UNIT(val As String)
      s_unit = val
End Property

Public Property Get GET_S_QUANTITY() As String
      GET_S_QUANTITY = s_quantity
End Property

Public Property Let SET_S_QUANTITY(val As String)
      s_quantity = val
End Property

Public Property Get GET_S_LAST_PRICE_DATE() As String
      GET_S_LAST_PRICE_DATE = s_last_price_date
End Property

Public Property Let SET_S_LAST_PRICE_DATE(val As String)
      s_last_price_date = val
End Property

Public Property Get GET_S_LAST_PRICE() As String
      GET_S_LAST_PRICE = s_last_price
End Property

Public Property Let SET_S_LAST_PRICE(val As String)
      s_last_price = val
End Property

Public Property Get GET_S_QUOTATION_PRICE() As String
      GET_S_QUOTATION_PRICE = s_quotation_price
End Property

Public Property Let SET_S_QUOTATION_PRICE(val As String)
      s_quotation_price = val
End Property

Public Property Get GET_S_TOT_QUOTATION_PRICE() As String
      GET_S_TOT_QUOTATION_PRICE = s_tot_quotation_price
End Property

Public Property Let SET_S_TOT_QUOTATION_PRICE(val As String)
      s_tot_quotation_price = val
End Property

Public Property Get GET_S_REMARK() As String
      GET_S_REMARK = s_remark
End Property

Public Property Let SET_S_REMARK(val As String)
      s_remark = val
End Property

Public Property Get GET_F20_ID() As String
      GET_F20_ID = f20_id
End Property

Public Property Let SET_F20_ID(val As String)
      f20_id = val
End Property

Public Property Get GET_F20_NO() As String
      GET_F20_NO = f20_no
End Property

Public Property Let SET_F20_NO(val As String)
      f20_no = val
End Property

Public Property Get GET_CARRAY() As CgrdArray
   Set GET_CARRAY = cArrayDetail
End Property

Public Property Let SET_CARRAY(val As CgrdArray)
   Set cArrayDetail = val
End Property

Public Property Get GET_CARRAY_F20() As CgrdArray
   Set GET_CARRAY_F20 = cArrayDetail_F20
End Property

Public Property Let SET_CARRAY_F20(val As CgrdArray)
   Set cArrayDetail_F20 = val
End Property

Public Property Get GET_CARRAY_ACC() As CgrdArray
   Set GET_CARRAY_ACC = cArrayDetail_Acc
End Property

Public Property Let SET_CARRAY_ACC(val As CgrdArray)
   Set cArrayDetail_Acc = val
End Property

Public Function GetVatTypeDesc(ByVal vatType As String) As String
On Error GoTo ErrHandle
   
   Select Case vatType
      Case gVatType.IncVat
         GetVatTypeDesc = gVatType.IncVatName
         
      Case gVatType.ExcVat
         GetVatTypeDesc = gVatType.ExcVatName
         
      Case gVatType.NoVat
         GetVatTypeDesc = gVatType.NoVatName
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetVatTypeDesc")
   Err.Raise gErrhandler.LastErrNo, "GetVatTypeDesc", gErrhandler.LastErrMsg
End Function

Public Function GetExamineResDesc(ByVal resType As String) As String
On Error GoTo ErrHandle
   
   Select Case resType
      Case gExamine.Head
         GetExamineResDesc = gExamine.HeadName
         
      Case gExamine.Committee
         GetExamineResDesc = gExamine.CommitteeName
         
      Case gExamine.Operater
         GetExamineResDesc = gExamine.OperaterName
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetExamineResDesc")
   Err.Raise gErrhandler.LastErrNo, "GetExamineResDesc", gErrhandler.LastErrMsg
End Function

Public Function GetCommitteeResDesc(ByVal committeeRes As String) As String
On Error GoTo ErrHandle
   
   Select Case committeeRes
      Case COMMITTEE_RES_A
         GetCommitteeResDesc = COMMITTEE_RES_A_DESC
         
      Case COMMITTEE_RES_B
         GetCommitteeResDesc = COMMITTEE_RES_B_DESC
         
      Case COMMITTEE_RES_C
         GetCommitteeResDesc = COMMITTEE_RES_C_DESC
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetCommitteeResDesc")
   Err.Raise gErrhandler.LastErrNo, "GetCommitteeResDesc", gErrhandler.LastErrMsg
End Function

Public Function GetProcureMethodDesc(ByVal procureMethod As String) As String
On Error GoTo ErrHandle
   
   Select Case procureMethod
      Case gProcureMethod.Deal
         GetProcureMethodDesc = gProcureMethod.DealName
         
      Case gProcureMethod.Quotation
         GetProcureMethodDesc = gProcureMethod.QuotationName
         
      Case gProcureMethod.Special
         GetProcureMethodDesc = gProcureMethod.SpecialName
         
      Case gProcureMethod.Tender
         GetProcureMethodDesc = gProcureMethod.TenderName
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetProcureMethodDesc")
   Err.Raise gErrhandler.LastErrNo, "GetProcureMethodDesc", gErrhandler.LastErrMsg
End Function

Public Function GetExpectDateTypeDesc(ByVal expectDate As String) As String
On Error GoTo ErrHandle
   
   Select Case expectDate
      Case gExpectDate.Working
         GetExpectDateTypeDesc = gExpectDate.WorkingName
         
      Case gExpectDate.NonWorking
         GetExpectDateTypeDesc = gExpectDate.NonWorkingName
      Case gExpectDate.Date
         GetExpectDateTypeDesc = gExpectDate.DateName
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetExpectDateTypeDesc")
   Err.Raise gErrhandler.LastErrNo, "GetExpectDateTypeDesc", gErrhandler.LastErrMsg
End Function

Public Function GetTenderResDesc(ByVal tenderType As String) As String
On Error GoTo ErrHandle
   
   Select Case tenderType
      Case gTender.Head
         GetTenderResDesc = gTender.HeadName

      Case gTender.Committee
         GetTenderResDesc = gTender.CommitteeName
         
      Case gTender.CommitteeOuter
         GetTenderResDesc = gTender.CommitteeOuterName
         
      Case gTender.CommitteeAndSecretary
         GetTenderResDesc = gTender.CommitteeAndSecretaryName
         
      Case gTender.Secretary
         GetTenderResDesc = gTender.SecretaryName
         
      Case gTender.SecretaryHelper
         GetTenderResDesc = gTender.SecretaryHelperName
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetTenderResDesc")
   Err.Raise gErrhandler.LastErrNo, "GetTenderResDesc", gErrhandler.LastErrMsg
End Function

Public Function GetDataDetailAcc(ByRef strResult As String, ByVal rowIndex As Long, ByVal colIndex As Long) As Boolean
On Error GoTo ErrHandle
   
   GetDataDetailAcc = False
   
   strResult = ""
   If cArrayDetail_Acc Is Nothing Then Exit Function
   If rowIndex >= 0 And _
      colIndex >= 0 And _
      rowIndex <= cArrayDetail_Acc.ItemCount And _
      colIndex <= cArrayDetail_Acc.ColumnCount And _
      cArrayDetail_Acc.ItemCount > 0 Then
      strResult = cArrayDetail_Acc.data(rowIndex, colIndex)
   End If
   
   GetDataDetailAcc = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetDataDetailAcc")
   Err.Raise gErrhandler.LastErrNo, "GetDataDetailAcc", gErrhandler.LastErrMsg
End Function

Public Function GetDataDetailF20(ByRef strResult As String, ByVal rowIndex As Long, ByVal colIndex As Long) As Boolean
On Error GoTo ErrHandle
   
   GetDataDetailF20 = False
   
   strResult = ""
   If cArrayDetail_F20 Is Nothing Then Exit Function
   If rowIndex >= 0 And _
      colIndex >= 0 And _
      rowIndex <= cArrayDetail_F20.ItemCount And _
      colIndex <= cArrayDetail_F20.ColumnCount And _
      cArrayDetail_F20.ItemCount > 0 Then
      strResult = cArrayDetail_F20.data(rowIndex, colIndex)
   End If
   
   GetDataDetailF20 = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetDataDetailF20")
   Err.Raise gErrhandler.LastErrNo, "GetDataDetailF20", gErrhandler.LastErrMsg
End Function

Public Function GetDataDetail(ByRef strResult As String, ByVal rowIndex As Long, ByVal colIndex As Long) As Boolean
On Error GoTo ErrHandle
   
   GetDataDetail = False
   
   strResult = ""
   If cArrayDetail Is Nothing Then Exit Function
   If rowIndex >= 0 And _
      colIndex >= 0 And _
      rowIndex <= cArrayDetail.ItemCount And _
      colIndex <= cArrayDetail.ColumnCount And _
      cArrayDetail.ItemCount > 0 Then
      strResult = cArrayDetail.data(rowIndex, colIndex)
   End If
   
   GetDataDetail = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetDataDetail")
   Err.Raise gErrhandler.LastErrNo, "GetDataDetail", gErrhandler.LastErrMsg
End Function

Public Function GetRowDataDetailAcc(ByRef pdata() As String, ByVal rowIndex As Long) As Boolean
On Error GoTo ErrHandle

   GetRowDataDetailAcc = False
   
   ReDim pdata(cArrayDetail_Acc.ColumnCount) As String
   If cArrayDetail_Acc Is Nothing Then Exit Function
   If rowIndex < 0 Or _
      rowIndex > cArrayDetail_Acc.ItemCount Or _
      cArrayDetail_Acc.ItemCount <= 0 Then Exit Function
   
   Dim i As Long
   For i = 0 To cArrayDetail_Acc.ColumnCount - 1
       If Not GetDataDetailAcc(pdata(i), rowIndex, i) Then GoTo BEFORE_EXIT
   Next i
   
   GetRowDataDetailAcc = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetRowDataDetailAcc")
   Err.Raise gErrhandler.LastErrNo, "GetRowDataDetailAcc", gErrhandler.LastErrMsg
End Function

Public Function GetRowDataDetail(ByRef pdata() As String, ByVal rowIndex As Long) As Boolean
On Error GoTo ErrHandle

   GetRowDataDetail = False
   
   ReDim pdata(cArrayDetail.ColumnCount) As String
   If cArrayDetail Is Nothing Then Exit Function
   If rowIndex < 0 Or _
      rowIndex > cArrayDetail.ItemCount Or _
      cArrayDetail.ItemCount <= 0 Then Exit Function
   
   Dim i As Long
   For i = 0 To cArrayDetail.ColumnCount - 1
       If Not GetDataDetail(pdata(i), rowIndex, i) Then GoTo BEFORE_EXIT
   Next i
   
   GetRowDataDetail = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetRowDataDetail")
   Err.Raise gErrhandler.LastErrNo, "GetRowDataDetail", gErrhandler.LastErrMsg
End Function

Public Function GetRowDataDetailF20(ByRef pdata() As String, ByVal rowIndex As Long) As Boolean
On Error GoTo ErrHandle

   GetRowDataDetailF20 = False
   
   ReDim pdata(cArrayDetail_F20.ColumnCount) As String
   If cArrayDetail_F20 Is Nothing Then Exit Function
   If rowIndex < 0 Or _
      rowIndex > cArrayDetail_F20.ItemCount Or _
      cArrayDetail_F20.ItemCount <= 0 Then Exit Function
   
   Dim i As Long
   For i = 0 To cArrayDetail_F20.ColumnCount - 1
      If Not GetDataDetailF20(pdata(i), rowIndex, i) Then GoTo BEFORE_EXIT
   Next i
   
   GetRowDataDetailF20 = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetRowDataDetailF20")
   Err.Raise gErrhandler.LastErrNo, "GetRowDataDetailF20", gErrhandler.LastErrMsg
End Function

Private Sub Class_Initialize()
On Error GoTo ErrHandle

   Set e6vat = New clsE6Service_DTO
   Set cArrayDetail = New CgrdArray
   Set cArrayDetail_F20 = New CgrdArray
   Set cArrayDetail_Acc = New CgrdArray

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Class_Initialize")
   Err.Raise gErrhandler.LastErrNo, "Class_Initialize", gErrhandler.LastErrMsg
End Sub

Private Sub Class_Terminate()
On Error GoTo ErrHandle
   
   Set e6vat = Nothing
   Set cArrayDetail = Nothing
   Set cArrayDetail_F20 = Nothing
   Set cArrayDetail_Acc = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Class_Terminate")
   Err.Raise gErrhandler.LastErrNo, "Class_Terminate", gErrhandler.LastErrMsg
End Sub
