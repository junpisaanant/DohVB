VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsF20_DTO"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME As String = "clsF20"

Private f20_array As CgrdArray

Private ret_code As String

Private part_type As String
Private inform As String
Private from_desc As String
Private org_addr As String
Private consign_addr As String

Private record_count As String
Private f20_id As String
Private f20_no As String
Private f20_date As String
Private f20_date_fr As String
Private f20_date_to As String
Private f20_part_type As String
Private status As String
Private f101_no As String
Private f101_date As String
Private procure_method As String
Private procure_reason As String
Private ref_doc_no As String
Private ref_doc_date As String
Private f109_no As String
Private f109_date As String
Private f128_no As String
Private f128_date As String
Private tot_amt As String

Public Property Get GET_F20_ARRAY() As CgrdArray
   Set GET_F20_ARRAY = f20_array
End Property

Public Property Let SET_F20_ARRAY(ByVal val As CgrdArray)
   Set f20_array = val
End Property

Public Property Get GET_RET_CODE() As String
   GET_RET_CODE = ret_code
End Property

Public Property Let SET_RET_CODE(ByVal val As String)
   ret_code = val
End Property

Public Property Get GET_PART_TYPE() As String
   GET_PART_TYPE = part_type
End Property

Public Property Let SET_PART_TYPE(ByVal val As String)
   part_type = val
End Property

Public Property Get GET_INFORM() As String
   GET_INFORM = inform
End Property

Public Property Let SET_INFORM(ByVal val As String)
   inform = val
End Property

Public Property Get GET_FROM_DESC() As String
   GET_FROM_DESC = from_desc
End Property

Public Property Let SET_FROM_DESC(ByVal val As String)
   from_desc = val
End Property

Public Property Get GET_ORG_ADDR() As String
   GET_ORG_ADDR = org_addr
End Property

Public Property Let SET_ORG_ADDR(ByVal val As String)
   org_addr = val
End Property

Public Property Get GET_CONSIGN_ADDR() As String
   GET_CONSIGN_ADDR = consign_addr
End Property

Public Property Let SET_CONSIGN_ADDR(ByVal val As String)
   consign_addr = val
End Property

Public Property Get GET_RECORD_COUNT() As String
   GET_RECORD_COUNT = record_count
End Property

Public Property Let SET_RECORD_COUNT(ByVal val As String)
   record_count = val
End Property

Public Property Get GET_F20_ID() As String
   GET_F20_ID = f20_id
End Property

Public Property Let SET_F20_ID(ByVal val As String)
   f20_id = val
End Property

Public Property Get GET_F20_NO() As String
   GET_F20_NO = f20_no
End Property

Public Property Let SET_F20_NO(ByVal val As String)
   f20_no = val
End Property

Public Property Get GET_F20_DATE() As String
   GET_F20_DATE = f20_date
End Property

Public Property Let SET_F20_DATE(ByVal val As String)
   f20_date = val
End Property

Public Property Get GET_F20_DATE_FR() As String
   GET_F20_DATE_FR = f20_date_fr
End Property

Public Property Let SET_F20_DATE_FR(ByVal val As String)
   f20_date_fr = val
End Property

Public Property Get GET_F20_DATE_TO() As String
   GET_F20_DATE_TO = f20_date_to
End Property

Public Property Let SET_F20_DATE_TO(ByVal val As String)
   f20_date_to = val
End Property

Public Property Get GET_F20_PART_TYPE() As String
   GET_F20_PART_TYPE = f20_part_type
End Property

Public Property Let SET_F20_PART_TYPE(ByVal val As String)
   f20_part_type = val
End Property

Public Property Get GET_STATUS() As String
   GET_STATUS = status
End Property

Public Property Let SET_STATUS(ByVal val As String)
   status = val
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

Public Property Get GET_PROCURE_METHOD() As String
   GET_PROCURE_METHOD = procure_method
End Property

Public Property Let SET_PROCURE_METHOD(ByVal val As String)
   procure_method = val
End Property

Public Property Get GET_PROCURE_REASON() As String
   GET_PROCURE_REASON = procure_reason
End Property

Public Property Let SET_PROCURE_REASON(ByVal val As String)
   procure_reason = val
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

Public Property Get GET_TOT_AMT() As String
   GET_TOT_AMT = tot_amt
End Property

Public Property Let SET_TOT_AMT(ByVal val As String)
   tot_amt = val
End Property

Public Function GetDataDetail(ByRef strResult As String, ByVal rowIndex As Long, ByVal colIndex As Long) As Boolean
On Error GoTo ErrHandle
   
   GetDataDetail = False
   
   strResult = ""
   If f20_array Is Nothing Then Exit Function
   If rowIndex >= 0 And _
      colIndex >= 0 And _
      rowIndex <= f20_array.ItemCount And _
      colIndex <= f20_array.ColumnCount And _
      f20_array.ItemCount > 0 Then
      strResult = f20_array.data(rowIndex, colIndex)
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
   
   ReDim pdata(f20_array.ColumnCount) As String
   If f20_array Is Nothing Then Exit Function
   If rowIndex < 0 Or _
      rowIndex > f20_array.ItemCount Or _
      f20_array.ItemCount <= 0 Then Exit Function
   
   Dim i As Long
   For i = 0 To f20_array.ColumnCount - 1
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
   
   Set f20_array = New CgrdArray
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Class_Initialize")
   Err.Raise gErrhandler.LastErrNo, "Class_Initialize", gErrhandler.LastErrMsg
End Sub

Private Sub Class_Terminate()
On Error GoTo ErrHandle
   
   Set f20_array = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Class_Terminate")
   Err.Raise gErrhandler.LastErrNo, "Class_Terminate", gErrhandler.LastErrMsg
End Sub
