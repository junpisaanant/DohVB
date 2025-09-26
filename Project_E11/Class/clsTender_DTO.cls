VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsTender_DTO"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME As String = "clsTender"

Private E6_Vat As clsE6Service_DTO
Private e6_supplier As clsE6Service_DTO

Private tender_array_m As CgrdArray
Private tender_array_d As CgrdArray

Private tender_date_fr As String ' Use For Call LstTender Only
Private tender_date_to As String ' Use For Call LstTender Only

Private tender_id As String
Private tender_no As String
Private tender_name As String
Private tender_date As String
Private tender_time As String
Private tender_place As String
Private tender_r_id As String
Private f101_id As String
Private f101_d_id As String
Private f101_no As String
Private f101_date As String
Private remark As String
Private doc_status As String
Private doc_status_desc As String
Private flag_qualify As String
Private create_user As String
Private create_datetime As String
Private update_user As String
Private update_datetime As String
Private supplier_order_no As String
Private supplier_id As String
Private supplier_code As String
Private supplier_name As String
Private flag_arrear As String
Private flag_select As String
Private vat_type As String
Private vat_rate As String
Private vat_amt As String
Private offer_amt As String
Private offer_amt_novat As String
Private quantity As String

Private eq_type_code As String
Private eq_type_name As String
Private asset_off_eq_id As String
Private asset_off_eq_code As String
Private asset_off_eq_name As String
Private off_eq_type_code As String
Private off_eq_type_name As String

Private rec_count As String
Private rec_r_count As String

Private Enum CARRAY
   TYPE_MAIN = 0
   TYPE_DETAIL
End Enum

Public Property Get GET_E6_VAT() As clsE6Service_DTO
   Set GET_E6_VAT = E6_Vat
End Property

Public Property Let SET_E6_VAT(ByVal val As clsE6Service_DTO)
   Set E6_Vat = val
End Property

Public Property Get GET_E6_SUPPLIER() As clsE6Service_DTO
   Set GET_E6_SUPPLIER = e6_supplier
End Property

Public Property Let SET_E6_SUPPLIER(ByVal val As clsE6Service_DTO)
   Set e6_supplier = val
End Property

Public Property Get GET_ARRAY_M() As CgrdArray
   Set GET_ARRAY_M = tender_array_m
End Property

Public Property Let SET_ARRAY_M(ByVal val As CgrdArray)
   Set tender_array_m = val
End Property

Public Property Get GET_ARRAY_D() As CgrdArray
   Set GET_ARRAY_D = tender_array_d
End Property

Public Property Let SET_ARRAY_D(ByVal val As CgrdArray)
   Set tender_array_d = val
End Property

Public Property Get GET_TENDER_DATE_FR() As String
   GET_TENDER_DATE_FR = tender_date_fr
End Property

Public Property Let SET_TENDER_DATE_FR(ByVal val As String)
   tender_date_fr = val
End Property

Public Property Get GET_TENDER_DATE_TO() As String
   GET_TENDER_DATE_TO = tender_date_to
End Property

Public Property Let SET_TENDER_DATE_TO(ByVal val As String)
   tender_date_to = val
End Property

Public Property Get GET_TENDER_ID() As String
   GET_TENDER_ID = tender_id
End Property

Public Property Let SET_TENDER_ID(ByVal val As String)
   tender_id = val
End Property

Public Property Get GET_TENDER_NO() As String
   GET_TENDER_NO = tender_no
End Property

Public Property Let SET_TENDER_NO(ByVal val As String)
   tender_no = val
End Property

Public Property Get GET_TENDER_NAME() As String
   GET_TENDER_NAME = tender_name
End Property

Public Property Let SET_TENDER_NAME(ByVal val As String)
   tender_name = val
End Property

Public Property Get GET_TENDER_DATE() As String
   GET_TENDER_DATE = tender_date
End Property

Public Property Let SET_TENDER_DATE(ByVal val As String)
   tender_date = val
End Property

Public Property Get GET_TENDER_TIME() As String
   GET_TENDER_TIME = tender_time
End Property

Public Property Let SET_TENDER_TIME(ByVal val As String)
   tender_time = val
End Property

Public Property Get GET_TENDER_PLACE() As String
   GET_TENDER_PLACE = tender_place
End Property

Public Property Let SET_TENDER_PLACE(ByVal val As String)
   tender_place = val
End Property

Public Property Get GET_TENDER_R_ID() As String
   GET_TENDER_R_ID = tender_r_id
End Property

Public Property Let SET_TENDER_R_ID(ByVal val As String)
   tender_r_id = val
End Property

Public Property Get GET_F101_ID() As String
   GET_F101_ID = f101_id
End Property

Public Property Let SET_F101_ID(ByVal val As String)
   f101_id = val
End Property

Public Property Get GET_F101_D_ID() As String
   GET_F101_D_ID = f101_d_id
End Property

Public Property Let SET_F101_D_ID(ByVal val As String)
   f101_d_id = val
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

Public Property Get GET_FLAG_ARREAR() As String
   GET_FLAG_ARREAR = flag_arrear
End Property

Public Property Let SET_FLAG_ARREAR(ByVal val As String)
   flag_arrear = val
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

Public Property Get GET_OFFER_AMT() As String
   GET_OFFER_AMT = offer_amt
End Property

Public Property Let SET_OFFER_AMT(ByVal val As String)
   offer_amt = val
End Property

Public Property Get GET_OFFER_AMT_NOVAT() As String
   GET_OFFER_AMT_NOVAT = offer_amt_novat
End Property

Public Property Let SET_OFFER_AMT_NOVAT(ByVal val As String)
   offer_amt_novat = val
End Property

Public Property Get GET_QUANTITY() As String
   GET_QUANTITY = quantity
End Property

Public Property Let SET_QUANTITY(ByVal val As String)
   quantity = val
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

Public Property Get GET_REC_COUNT() As String
   GET_REC_COUNT = rec_count
End Property

Public Property Let SET_REC_COUNT(ByVal val As String)
   rec_count = val
End Property

Public Property Get GET_REC_R_COUNT() As String
   GET_REC_R_COUNT = rec_r_count
End Property

Public Property Let SET_REC_R_COUNT(ByVal val As String)
   rec_r_count = val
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
         If tender_array_m Is Nothing Then Exit Function
         If rowIndex >= 0 And _
            colIndex >= 0 And _
            rowIndex <= tender_array_m.ItemCount And _
            colIndex <= tender_array_m.ColumnCount And _
            tender_array_m.ItemCount > 0 Then
            strResult = tender_array_m.data(rowIndex, colIndex)
         End If
         
      Case CARRAY.TYPE_DETAIL
         strResult = ""
         If tender_array_d Is Nothing Then Exit Function
         If rowIndex >= 0 And _
            colIndex >= 0 And _
            rowIndex <= tender_array_d.ItemCount And _
            colIndex <= tender_array_d.ColumnCount And _
            tender_array_d.ItemCount > 0 Then
            strResult = tender_array_d.data(rowIndex, colIndex)
         End If
   End Select
   
   GetDataDetail = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetDataDetail")
   Err.Raise gErrhandler.LastErrNo, "GetDataDetail", gErrhandler.LastErrMsg
End Function

Public Function GetRowDataDetail(ByVal cType As Integer, ByRef pdata() As String, ByVal rowIndex As Long) As Boolean
On Error GoTo ErrHandle

   GetRowDataDetail = False
   
   Dim i As Long
   
   Select Case cType
      Case CARRAY.TYPE_MAIN
         ReDim pdata(tender_array_m.ColumnCount) As String
         If tender_array_m Is Nothing Then Exit Function
         If rowIndex < 0 Or _
            rowIndex > tender_array_m.ItemCount Or _
            tender_array_m.ItemCount <= 0 Then Exit Function
         
         For i = 0 To tender_array_m.ColumnCount - 1
             If Not GetDataDetail(cType, pdata(i), rowIndex, i) Then GoTo BEFORE_EXIT
         Next i
         
      Case CARRAY.TYPE_DETAIL
         ReDim pdata(tender_array_d.ColumnCount) As String
         If tender_array_d Is Nothing Then Exit Function
         If rowIndex < 0 Or _
            rowIndex > tender_array_d.ItemCount Or _
            tender_array_d.ItemCount <= 0 Then Exit Function
         
         For i = 0 To tender_array_d.ColumnCount - 1
             If Not GetDataDetail(cType, pdata(i), rowIndex, i) Then GoTo BEFORE_EXIT
         Next i
   End Select
   
   GetRowDataDetail = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetRowDataDetail")
   Err.Raise gErrhandler.LastErrNo, "GetRowDataDetail", gErrhandler.LastErrMsg
End Function
