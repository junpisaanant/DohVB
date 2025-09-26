VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsF409_DTO"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME As String = "clsF409"

Private f409_array_d As CgrdArray
Private f409_array_d2() As CgrdArray
Private f409_array_s As CgrdArray
Private f409_array_lst As CgrdArray

Private f409_id As String
'Private org_id As String
'Private org_code As String
'Private org_sub_code As String
'Private org_name As String
'Private budget_type As String
Private f409_no As String
Private f409_date As String
Private Department As String
Private section As String
Private inform As String
Private expect_date As String
Private expect_date_type As String

Private off_eq_no As String
Private date_f409_fr As String
Private date_f409_to As String

Private consign_loc As String
Private repair_cost_desc As String
Private consign_by As String
Private consign_date As String
Private invoice_no As String
Private invoice_date As String
Private request_name As String
Private request_position As String
Private request_date As String
Private reason_name As String
Private reason_position As String
Private reason_date As String
Private flag_approve As String
Private approve_name As String
Private approve_position As String
Private approve_date As String
Private remark As String
Private doc_status As String

Private create_user As String
Private create_datetime As String
Private update_user As String
Private update_datetime As String

Private supplier_id As String
Private supplier_code As String
Private supplier_name As String
Private address As String
Private phone As String
Private fax As String


Public Property Get GET_F409_ARRAY_D() As CgrdArray
   Set GET_F409_ARRAY_D = f409_array_d
End Property
Public Property Let SET_F409_ARRAY_D(ByVal val As CgrdArray)
   Dim lcount As Long: lcount = val.ItemCount
   Set f409_array_d = val
   ReDim Preserve f409_array_d2(0 To lcount)
   Set f409_array_d2(lcount - 1) = New CgrdArray
   f409_array_d2(lcount - 1).init (GCOL_F409_D2.C_COUNT)
End Property


Public Property Get GET_F409_ARRAY_D2() As CgrdArray()
   GET_F409_ARRAY_D2 = f409_array_d2
End Property
Public Property Let SET_F409_ARRAY_D2(ByRef val() As CgrdArray)
   Dim i As Long
   Dim iclear As Long
   iclear = UBound(f409_array_d2)
   For i = 0 To iclear - 1
      Set f409_array_d2(i) = Nothing
   Next
   i = UBound(val)
   ReDim f409_array_d2(i) As CgrdArray
   For i = 0 To UBound(val) - 1
      Set f409_array_d2(i) = Nothing
      Set f409_array_d2(i) = val(i)
   Next
End Property


Public Property Get GET_F409_ARRAY_S() As CgrdArray
   Set GET_F409_ARRAY_S = f409_array_s
End Property
Public Property Let SET_F409_ARRAY_S(ByVal val As CgrdArray)
   Set f409_array_s = Nothing
   Set f409_array_s = val
End Property


Public Property Get GET_F409_ARRAY_LST() As CgrdArray
   Set GET_F409_ARRAY_LST = f409_array_lst
End Property
Public Property Let SET_F409_ARRAY_LST(ByVal val As CgrdArray)
   Set f409_array_lst = Nothing
   Set f409_array_lst = val
End Property

Public Property Get GET_F409_ID() As String
   GET_F409_ID = f409_id
End Property
Public Property Let SET_F409_ID(ByVal val As String)
   f409_id = val
End Property

Public Property Get GET_OFF_EQ_NO() As String
   GET_OFF_EQ_NO = off_eq_no
End Property
Public Property Let SET_OFF_EQ_NO(ByVal val As String)
   off_eq_no = val
End Property


Public Property Get GET_DATE_F409_FR() As String
   GET_DATE_F409_FR = date_f409_fr
End Property
Public Property Let SET_DATE_F409_FR(ByVal val As String)
   date_f409_fr = val
End Property


Public Property Get GET_DATE_F409_TO() As String
   GET_DATE_F409_TO = date_f409_to
End Property
Public Property Let SET_DATE_F409_TO(ByVal val As String)
   date_f409_to = val
End Property


Public Property Get GET_F409_NO() As String
   GET_F409_NO = f409_no
End Property
Public Property Let SET_F409_NO(ByVal val As String)
   f409_no = val
End Property


Public Property Get GET_F409_DATE() As String
   GET_F409_DATE = f409_date
End Property
Public Property Let SET_F409_DATE(ByVal val As String)
   f409_date = val
End Property


Public Property Get GET_DEPARTMENT() As String
   GET_DEPARTMENT = Department
End Property
Public Property Let SET_DEPARTMENT(ByVal val As String)
   Department = val
End Property


Public Property Get GET_SECTION() As String
   GET_SECTION = section
End Property
Public Property Let SET_SECTION(ByVal val As String)
   section = val
End Property


Public Property Get GET_INFORM() As String
   GET_INFORM = inform
End Property
Public Property Let SET_INFORM(ByVal val As String)
   inform = val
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


Public Property Get GET_CONSIGN_LOC() As String
   GET_CONSIGN_LOC = consign_loc
End Property
Public Property Let SET_CONSIGN_LOC(ByVal val As String)
   consign_loc = val
End Property


Public Property Get GET_REPAIR_COST_DESC() As String
   GET_REPAIR_COST_DESC = repair_cost_desc
End Property
Public Property Let SET_REPAIR_COST_DESC(ByVal val As String)
   repair_cost_desc = val
End Property


Public Property Get GET_CONSIGN_BY() As String
   GET_CONSIGN_BY = consign_by
End Property
Public Property Let SET_CONSIGN_BY(ByVal val As String)
   consign_by = val
End Property


Public Property Get GET_CONSIGN_DATE() As String
   GET_CONSIGN_DATE = consign_date
End Property
Public Property Let SET_CONSIGN_DATE(ByVal val As String)
   consign_date = val
End Property


Public Property Get GET_INVOICE_NO() As String
   GET_INVOICE_NO = invoice_no
End Property
Public Property Let SET_INVOICE_NO(ByVal val As String)
   invoice_no = val
End Property


Public Property Get GET_INVOICE_DATE() As String
   GET_INVOICE_DATE = invoice_date
End Property
Public Property Let SET_INVOICE_DATE(ByVal val As String)
   invoice_date = val
End Property


Public Property Get GET_REQUEST_NAME() As String
   GET_REQUEST_NAME = request_name
End Property
Public Property Let SET_REQUEST_NAME(ByVal val As String)
   request_name = val
End Property


Public Property Get GET_REQUEST_POSITION() As String
   GET_REQUEST_POSITION = request_position
End Property
Public Property Let SET_REQUEST_POSITION(ByVal val As String)
   request_position = val
End Property


Public Property Get GET_REQUEST_DATE() As String
   GET_REQUEST_DATE = request_date
End Property
Public Property Let SET_REQUEST_DATE(ByVal val As String)
   request_date = val
End Property


Public Property Get GET_REASON_NAME() As String
   GET_REASON_NAME = reason_name
End Property
Public Property Let SET_REASON_NAME(ByVal val As String)
   reason_name = val
End Property


Public Property Get GET_REASON_POSITION() As String
   GET_REASON_POSITION = reason_position
End Property
Public Property Let SET_REASON_POSITION(ByVal val As String)
   reason_position = val
End Property


Public Property Get GET_REASON_DATE() As String
   GET_REASON_DATE = reason_date
End Property
Public Property Let SET_REASON_DATE(ByVal val As String)
   reason_date = val
End Property


Public Property Get GET_FLAG_APPROVE() As String
   GET_FLAG_APPROVE = flag_approve
End Property
Public Property Let SET_FLAG_APPROVE(ByVal val As String)
   flag_approve = val
End Property


Public Property Get GET_APPROVE_NAME() As String
   GET_APPROVE_NAME = approve_name
End Property
Public Property Let SET_APPROVE_NAME(ByVal val As String)
   approve_name = val
End Property


Public Property Get GET_APPROVE_POSITION() As String
   GET_APPROVE_POSITION = approve_position
End Property
Public Property Let SET_APPROVE_POSITION(ByVal val As String)
   approve_position = val
End Property


Public Property Get GET_APPROVE_DATE() As String
   GET_APPROVE_DATE = approve_date
End Property
Public Property Let SET_APPROVE_DATE(ByVal val As String)
   approve_date = val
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


Public Function GetDataDetail(ByRef strResult As String, ByVal rowIndex As Long, ByVal colIndex As Long) As Boolean
On Error GoTo ErrHandle
   
   GetDataDetail = False
   
   strResult = ""
   If f409_array_d Is Nothing Then Exit Function
   If rowIndex >= 0 And _
      colIndex >= 0 And _
      rowIndex <= f409_array_d.ItemCount And _
      colIndex <= f409_array_d.ColumnCount And _
      f409_array_d.ItemCount > 0 Then
      strResult = f409_array_d.data(rowIndex, colIndex)
   End If
   
   GetDataDetail = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetDataDetail")
   Err.Raise gErrhandler.LastErrNo, "GetDataDetail", gErrhandler.LastErrMsg
End Function


Public Function SetDataDetail_ByCol(ByRef str As String, ByVal rowIndex As Long, ByVal colIndex As Long) As Boolean
On Error GoTo ErrHandle
   
   SetDataDetail_ByCol = False
   
   If f409_array_d Is Nothing Then Exit Function
   If rowIndex >= 0 And _
      colIndex >= 0 And _
      rowIndex <= f409_array_d.ItemCount And _
      colIndex <= f409_array_d.ColumnCount And _
      f409_array_d.ItemCount > 0 Then
      f409_array_d.data(rowIndex, colIndex) = str
   End If
   
   SetDataDetail_ByCol = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetDataDetail")
   Err.Raise gErrhandler.LastErrNo, "GetDataDetail", gErrhandler.LastErrMsg
End Function


Public Function RemoveDataDetail_ByRow(ByVal rowIndex As Long) As Boolean
On Error GoTo ErrHandle
   Dim mCAarrayTmp() As CgrdArray
   Dim insertRow As Long
   Dim i As Long
   RemoveDataDetail_ByRow = False
   
   If f409_array_d Is Nothing Then Exit Function
   If rowIndex >= 0 And _
      rowIndex <= f409_array_d.ItemCount And _
      f409_array_d.ItemCount > 0 Then
      f409_array_d.Remove (rowIndex)
   End If
   
   If f409_array_d.ItemCount > 0 Then
      For i = 1 To f409_array_d.ItemCount
         f409_array_d(i, GCOL_F409_D.C_ORDER_NO_D) = i
      Next i
         
      ReDim mCAarrayTmp(UBound(f409_array_d2)) As CgrdArray
      For i = 0 To UBound(f409_array_d2) - 1
         Set mCAarrayTmp(i) = f409_array_d2(i)
         Set f409_array_d2(i) = Nothing
      Next
      
      ReDim f409_array_d2(f409_array_d.ItemCount) As CgrdArray
      
      insertRow = 0
      For i = 0 To UBound(mCAarrayTmp) - 1
         If i <> rowIndex - 1 Then
            Set f409_array_d2(insertRow) = mCAarrayTmp(i)
            insertRow = insertRow + 1
         End If
         Set mCAarrayTmp(i) = Nothing
      Next
      ReDim mCAarrayTmp(0) As CgrdArray
   End If
   
   RemoveDataDetail_ByRow = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetDataDetail")
   Err.Raise gErrhandler.LastErrNo, "GetDataDetail", gErrhandler.LastErrMsg
End Function

Public Function GetDataDetailService(ByRef strResult As String, ByVal rowIndex As Long, ByVal colIndex As Long) As Boolean
On Error GoTo ErrHandle
   
   GetDataDetailService = False
   
   strResult = ""
   If f409_array_s Is Nothing Then Exit Function
   If rowIndex >= 0 And _
      colIndex >= 0 And _
      rowIndex <= f409_array_s.ItemCount And _
      colIndex <= f409_array_s.ColumnCount And _
      f409_array_s.ItemCount > 0 Then
      strResult = f409_array_s.data(rowIndex, colIndex)
   End If
   
   GetDataDetailService = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetDataDetail")
   Err.Raise gErrhandler.LastErrNo, "GetDataDetail", gErrhandler.LastErrMsg
End Function

Public Function GetRowDataDetail(ByRef pdata() As String, ByVal rowIndex As Long) As Boolean
On Error GoTo ErrHandle

   GetRowDataDetail = False
   
   ReDim pdata(f409_array_d.ColumnCount) As String
   If f409_array_d Is Nothing Then Exit Function
   If rowIndex < 0 Or _
      rowIndex > f409_array_d.ItemCount Or _
      f409_array_d.ItemCount <= 0 Then Exit Function
   
   Dim i As Long
   For i = 0 To f409_array_d.ColumnCount - 1
       If Not GetDataDetail(pdata(i), rowIndex, i) Then GoTo BEFORE_EXIT
   Next i
   
   GetRowDataDetail = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetRowDataDetail")
   Err.Raise gErrhandler.LastErrNo, "GetRowDataDetail", gErrhandler.LastErrMsg
End Function

Public Function GetRowDataDetailService(ByRef pdata() As String, ByVal rowIndex As Long) As Boolean
On Error GoTo ErrHandle

   GetRowDataDetailService = False
   
   ReDim pdata(f409_array_s.ColumnCount) As String
   If f409_array_s Is Nothing Then Exit Function
   If rowIndex < 0 Or _
      rowIndex > f409_array_s.ItemCount Or _
      f409_array_s.ItemCount <= 0 Then Exit Function
   
   Dim i As Long
   For i = 0 To f409_array_s.ColumnCount - 1
       If Not GetDataDetail(pdata(i), rowIndex, i) Then GoTo BEFORE_EXIT
   Next i
   
   GetRowDataDetailService = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetRowDataDetail")
   Err.Raise gErrhandler.LastErrNo, "GetRowDataDetail", gErrhandler.LastErrMsg
End Function

Public Function GetDataDetailD2(ByRef mCArrayD2 As CgrdArray, ByVal DetailIndex As Long) As Boolean
On Error GoTo ErrHandle

   GetDataDetailD2 = False
   
   If DetailIndex >= UBound(f409_array_d2) Then GoTo BEFORE_EXIT
   If f409_array_d2(DetailIndex) Is Nothing Then
      Set f409_array_d2(DetailIndex) = New CgrdArray
      f409_array_d2(DetailIndex).init (GCOL_F409_D2.C_COUNT)
   End If
   Set mCArrayD2 = f409_array_d2(DetailIndex)
   
   GetDataDetailD2 = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetRowDataDetail")
   Err.Raise gErrhandler.LastErrNo, "GetRowDataDetail", gErrhandler.LastErrMsg
End Function

Public Function SetDataDetailD2(ByRef mCArrayD2 As CgrdArray, ByVal DetailIndex As Long) As Boolean
On Error GoTo ErrHandle

   SetDataDetailD2 = False
   
   Set f409_array_d2(DetailIndex) = mCArrayD2
   
   SetDataDetailD2 = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetRowDataDetail")
   Err.Raise gErrhandler.LastErrNo, "GetRowDataDetail", gErrhandler.LastErrMsg
End Function

Private Sub Class_Initialize()
On Error GoTo ErrHandle
   
   Set f409_array_d = New CgrdArray
   Set f409_array_s = New CgrdArray
   Set f409_array_lst = New CgrdArray
   ReDim f409_array_d2(1) As CgrdArray
   Set f409_array_d2(0) = New CgrdArray
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Class_Initialize")
   Err.Raise gErrhandler.LastErrNo, "Class_Initialize", gErrhandler.LastErrMsg
End Sub

Private Sub Class_Terminate()
On Error GoTo ErrHandle
   Dim i As Long
   Set f409_array_d = Nothing
   Set f409_array_s = Nothing
   Set f409_array_lst = Nothing
   If UBound(f409_array_d2) > 0 Then
      For i = 0 To UBound(f409_array_d2) - 1
         Set f409_array_d2(i) = Nothing
      Next
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Class_Terminate")
   Err.Raise gErrhandler.LastErrNo, "Class_Terminate", gErrhandler.LastErrMsg
End Sub















