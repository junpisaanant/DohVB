VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsF122_DTO"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME As String = "clsF122"

Private e6_vat As clsE6Service_DTO
Private e6_supplier As clsE6Service_DTO

Private f122_array_m As CgrdArray
Private f122_array_d As CgrdArray

Private f122_date_fr As String ' Use For Call LstF122 Only
Private f122_date_to As String ' Use For Call LstF122 Only

Private f101_id As String
Private f101_no As String
Private f101_date As String
Private f122_id As String
Private f122_no As String
Private f122_date As String
Private bid_date As String
Private bid_time As String
Private remark As String
Private doc_status As String
Private doc_status_desc As String
Private flag_qualify As String
Private create_user As String
Private create_datetime As String
Private update_user As String
Private update_datetime As String
Private rec_count As String
Private f101_d_id As String
Private f122_order_no As String
Private quantity As String
Private unit_id As String
Private unit_name As String
Private asset_off_eq_id As String
Private asset_off_eq_code As String
Private asset_off_eq_name As String
Private off_eq_type_code As String
Private off_eq_type_name As String
Private order_detail As String
Private offer_price As String
Private tot_offer_price As String
Private nego_price As String
Private tot_nego_price As String
Private nego_price_1 As String
Private tot_nego_price_1 As String
Private nego_price_2 As String
Private tot_nego_price_2 As String
Private r_rec_count As String
Private f122_r_id As String
Private supplier_order_no As String
Private supplier_id As String
Private supplier_code As String
Private supplier_name As String
Private flag_select As String
Private vat_type As String
Private vat_rate As String
Private vat_amt As String
Private flag_arrear As String
Private tot_amt_offer As String
Private tot_amt_nego As String
Private tot_amt_offer_novat As String
Private tot_amt_nego_novat As String

Private Enum CARRAY
   TYPE_MAIN = 0
   TYPE_DETAIL
End Enum

Public Property Get GET_E6_VAT() As clsE6Service_DTO
   Set GET_E6_VAT = e6_vat
End Property

Public Property Let SET_E6_VAT(ByVal val As clsE6Service_DTO)
   Set e6_vat = val
End Property

Public Property Get GET_E6_SUPPLIER() As clsE6Service_DTO
   Set GET_E6_SUPPLIER = e6_supplier
End Property

Public Property Let SET_E6_SUPPLIER(ByVal val As clsE6Service_DTO)
   Set e6_supplier = val
End Property

Public Property Get GET_F122_ARRAY_M() As CgrdArray
   Set GET_F122_ARRAY_M = f122_array_m
End Property

Public Property Let SET_F122_ARRAY_M(ByVal val As CgrdArray)
   Set f122_array_m = val
End Property

Public Property Get GET_F122_ARRAY_D() As CgrdArray
   Set GET_F122_ARRAY_D = f122_array_d
End Property

Public Property Let SET_F122_ARRAY_D(ByVal val As CgrdArray)
   Set f122_array_d = val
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

Public Property Get GET_F122_ID() As String
   GET_F122_ID = f122_id
End Property

Public Property Let SET_F122_ID(ByVal val As String)
   f122_id = val
End Property

Public Property Get GET_F122_NO() As String
   GET_F122_NO = f122_no
End Property

Public Property Let SET_F122_NO(ByVal val As String)
   f122_no = val
End Property

Public Property Get GET_F122_DATE() As String
   GET_F122_DATE = f122_date
End Property

Public Property Let SET_F122_DATE(ByVal val As String)
   f122_date = val
End Property

Public Property Get GET_F122_DATE_TO() As String
   GET_F122_DATE_TO = f122_date_to
End Property

Public Property Let SET_F122_DATE_TO(ByVal val As String)
   f122_date_to = val
End Property

Public Property Get GET_F122_DATE_FR() As String
   GET_F122_DATE_FR = f122_date_fr
End Property

Public Property Let SET_F122_DATE_FR(ByVal val As String)
   f122_date_fr = val
End Property

Public Property Get GET_BID_DATE() As String
   GET_BID_DATE = bid_date
End Property

Public Property Let SET_BID_DATE(ByVal val As String)
   bid_date = val
End Property

Public Property Get GET_BID_TIME() As String
   GET_BID_TIME = bid_time
End Property

Public Property Let SET_BID_TIME(ByVal val As String)
   bid_time = val
End Property

Public Property Get GET_REMARK() As String
   GET_REMARK = remark
End Property

Public Property Let SET_REMARK(ByVal val As String)
   remark = val
End Property

Public Property Get GET_DOC_STATUS() As String
   GET_DOC_STATUS = doc_status
End Property

Public Property Let SET_DOC_STATUS(ByVal val As String)
   doc_status = val
End Property

Public Property Get GET_DOC_STATUS_DESC() As String
   GET_DOC_STATUS_DESC = doc_status_desc
End Property

Public Property Let SET_DOC_STATUS_DESC(ByVal val As String)
   doc_status_desc = val
End Property

Public Property Get GET_FLAG_QUALIFY() As String
   GET_FLAG_QUALIFY = flag_qualify
End Property

Public Property Let SET_FLAG_QUALIFY(ByVal val As String)
   flag_qualify = val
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

Public Property Get GET_REC_COUNT() As String
   GET_REC_COUNT = rec_count
End Property

Public Property Let SET_REC_COUNT(ByVal val As String)
   rec_count = val
End Property

Public Property Get GET_F101_D_ID() As String
   GET_F101_D_ID = f101_d_id
End Property

Public Property Let SET_F101_D_ID(ByVal val As String)
   f101_d_id = val
End Property

Public Property Get GET_F122_ORDER_NO() As String
   GET_F122_ORDER_NO = f122_order_no
End Property

Public Property Let SET_F122_ORDER_NO(ByVal val As String)
   f122_order_no = val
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

Public Property Get GET_ORDER_DETAIL() As String
   GET_ORDER_DETAIL = order_detail
End Property

Public Property Let SET_ORDER_DETAIL(ByVal val As String)
   order_detail = val
End Property

Public Property Get GET_OFFER_PRICE() As String
   GET_OFFER_PRICE = offer_price
End Property

Public Property Let SET_OFFER_PRICE(ByVal val As String)
   offer_price = val
End Property

Public Property Get GET_TOT_OFFER_PRICE() As String
   GET_TOT_OFFER_PRICE = tot_offer_price
End Property

Public Property Let SET_TOT_OFFER_PRICE(ByVal val As String)
   tot_offer_price = val
End Property

Public Property Get GET_NEGO_PRICE() As String
   GET_NEGO_PRICE = nego_price
End Property

Public Property Let SET_NEGO_PRICE(ByVal val As String)
   nego_price = val
End Property

Public Property Get GET_TOT_NEGO_PRICE() As String
   GET_TOT_NEGO_PRICE = tot_nego_price
End Property

Public Property Let SET_TOT_NEGO_PRICE(ByVal val As String)
   tot_nego_price = val
End Property

Public Property Get GET_NEGO_PRICE_1() As String
   GET_NEGO_PRICE_1 = nego_price_1
End Property

Public Property Let SET_NEGO_PRICE_1(ByVal val As String)
   nego_price_1 = val
End Property

Public Property Get GET_TOT_NEGO_PRICE_1() As String
   GET_TOT_NEGO_PRICE_1 = tot_nego_price_1
End Property

Public Property Let SET_TOT_NEGO_PRICE_1(ByVal val As String)
   tot_nego_price_1 = val
End Property

Public Property Get GET_NEGO_PRICE_2() As String
   GET_NEGO_PRICE_2 = nego_price_2
End Property

Public Property Let SET_NEGO_PRICE_2(ByVal val As String)
   nego_price_2 = val
End Property

Public Property Get GET_TOT_NEGO_PRICE_2() As String
   GET_TOT_NEGO_PRICE_2 = tot_nego_price_2
End Property

Public Property Let SET_TOT_NEGO_PRICE_2(ByVal val As String)
   tot_nego_price_2 = val
End Property

Public Property Get GET_R_REC_COUNT() As String
   GET_R_REC_COUNT = r_rec_count
End Property

Public Property Let SET_R_REC_COUNT(ByVal val As String)
   r_rec_count = val
End Property

Public Property Get GET_F122_R_ID() As String
   GET_F122_R_ID = f122_r_id
End Property

Public Property Let SET_F122_R_ID(ByVal val As String)
   f122_r_id = val
End Property

Public Property Get GET_SUPPLIER_ORDER_NO() As String
   GET_SUPPLIER_ORDER_NO = supplier_order_no
End Property

Public Property Let SET_SUPPLIER_ORDER_NO(ByVal val As String)
   supplier_order_no = val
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

Public Property Get GET_FLAG_SELECT() As String
   GET_FLAG_SELECT = flag_select
End Property

Public Property Let SET_FLAG_SELECT(ByVal val As String)
   flag_select = val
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

Public Property Get GET_FLAG_ARREAR() As String
   GET_FLAG_ARREAR = flag_arrear
End Property

Public Property Let SET_FLAG_ARREAR(ByVal val As String)
   flag_arrear = val
End Property

Public Property Get GET_TOT_AMT_OFFER() As String
   GET_TOT_AMT_OFFER = tot_amt_offer
End Property

Public Property Let SET_TOT_AMT_OFFER(ByVal val As String)
   tot_amt_offer = val
End Property

Public Property Get GET_TOT_AMT_NEGO() As String
   GET_TOT_AMT_NEGO = tot_amt_nego
End Property

Public Property Let SET_TOT_AMT_NEGO(ByVal val As String)
   tot_amt_nego = val
End Property

Public Property Get GET_TOT_AMT_OFFER_NOVAT() As String
   GET_TOT_AMT_OFFER_NOVAT = tot_amt_offer_novat
End Property

Public Property Let SET_TOT_AMT_OFFER_NOVAT(ByVal val As String)
   tot_amt_offer_novat = val
End Property

Public Property Get GET_TOT_AMT_NEGO_NOVAT() As String
   GET_TOT_AMT_NEGO_NOVAT = tot_amt_nego_novat
End Property

Public Property Let SET_TOT_AMT_NEGO_NOVAT(ByVal val As String)
   tot_amt_nego_novat = val
End Property

Private Sub Class_Initialize()
On Error GoTo ErrHandle
   
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Class_Initialize")
   Err.Raise gErrhandler.LastErrNo, "Class_Initialize", gErrhandler.LastErrMsg
End Sub

Public Function GetDataDetail(ByVal cType As Integer, ByRef strResult As String, ByVal rowIndex As Long, ByVal colIndex As Long) As Boolean
On Error GoTo ErrHandle
   
   GetDataDetail = False
   
   Select Case cType
      Case CARRAY.TYPE_MAIN
         strResult = ""
         If f122_array_m Is Nothing Then Exit Function
         If rowIndex >= 0 And _
            colIndex >= 0 And _
            rowIndex <= f122_array_m.ItemCount And _
            colIndex <= f122_array_m.ColumnCount And _
            f122_array_m.ItemCount > 0 Then
            strResult = f122_array_m.data(rowIndex, colIndex)
         End If
         
      Case CARRAY.TYPE_DETAIL
         strResult = ""
         If f122_array_d Is Nothing Then Exit Function
         If rowIndex >= 0 And _
            colIndex >= 0 And _
            rowIndex <= f122_array_d.ItemCount And _
            colIndex <= f122_array_d.ColumnCount And _
            f122_array_d.ItemCount > 0 Then
            strResult = f122_array_d.data(rowIndex, colIndex)
         End If
   End Select
   
   GetDataDetail = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetDataDetail")
   Err.Raise gErrhandler.LastErrNo, "GetDataDetail", gErrhandler.LastErrMsg
End Function

Public Function GetRowDataDetail(ByVal cType As Integer, ByRef pData() As String, ByVal rowIndex As Long) As Boolean
On Error GoTo ErrHandle

   GetRowDataDetail = False
   
   Dim i As Long
   
   Select Case cType
      Case CARRAY.TYPE_MAIN
         ReDim pData(f122_array_m.ColumnCount) As String
         If f122_array_m Is Nothing Then Exit Function
         If rowIndex < 0 Or _
            rowIndex > f122_array_m.ItemCount Or _
            f122_array_m.ItemCount <= 0 Then Exit Function
         
         For i = 0 To f122_array_m.ColumnCount - 1
             If Not GetDataDetail(cType, pData(i), rowIndex, i) Then GoTo BEFORE_EXIT
         Next i
         
      Case CARRAY.TYPE_DETAIL
         ReDim pData(f122_array_d.ColumnCount) As String
         If f122_array_d Is Nothing Then Exit Function
         If rowIndex < 0 Or _
            rowIndex > f122_array_d.ItemCount Or _
            f122_array_d.ItemCount <= 0 Then Exit Function
         
         For i = 0 To f122_array_d.ColumnCount - 1
             If Not GetDataDetail(cType, pData(i), rowIndex, i) Then GoTo BEFORE_EXIT
         Next i
   End Select
   
   GetRowDataDetail = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetRowDataDetail")
   Err.Raise gErrhandler.LastErrNo, "GetRowDataDetail", gErrhandler.LastErrMsg
End Function

