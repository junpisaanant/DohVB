VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsF101_DAO"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Private Const MODULE_NAME As String = "clsF101"

Private e6_service As clsE6Service_DAO
Private e6_data As clsE6Service_DTO

Private f20_service As clsF20_DAO
Private f20_data As clsF20_DTO

Private blNotLoadName As Boolean

Private serviceName As String

Public Enum LST_F101
   COL_F101_ID = 0
   COL_F101_NO
   COL_SUBECT
   COL_F101_DATE
   COL_EXPECT_PRICE
   COL_VAT_TYPE
   COL_COUNT
End Enum

Public Enum GET_F101
   COL_F101_ORDER_NO = 0
   COL_ORDER_DETAIL
   COL_UNIT_ID
   COL_UNIT_CODE
   COL_UNIT_NAME
   COL_QUANTITY
   COL_LAST_PRICE_DATE
   COL_LAST_PRICE
   COL_LAST_PRICE_NOVAT
   COL_QUOTATION_PRICE
   COL_TOT_QUOTATION_PRICE
   COL_COUNT
End Enum

Public Enum GET_F101_E
   COL_F101_D_ID = GET_F101.COL_COUNT
   COL_EQ_TYPE_CODE
   COL_EQ_TYPE_NAME
   COL_COUNT
End Enum

Public Enum GET_F101_P
   COL_F101_P_ID = GET_F101.COL_COUNT
   COL_OFF_EQ_TYPE_CODE
   COL_OFF_EQ_TYPE_NAME
   COL_ASSET_OFF_EQ_ID
   COL_ASSET_OFF_EQ_CODE
   COL_ASSET_OFF_EQ_NAME
   COL_COUNT
End Enum

Public Enum GET_F101_S
   COL_F101_S_ID
   COL_F409_ID
   COL_F409_NO
   COL_F409_D_ID
   COL_OFF_EQ_ID
   COL_OFF_EQ_NO
   COL_SERVICE_DESC
   COL_F101_ORDER_NO
   COL_QUANTITY
   COL_UNIT
   COL_LAST_PRICE_DATE
   COL_LAST_PRICE
   COL_LAST_PRICE_NOVAT
   COL_QUOTATION_PRICE
   COL_TOT_QUOTATION_PRICE
   COL_REMARK
   COL_MAIN_ORDER_NO
   COL_DTL_ORDER_NO
   COL_COUNT
End Enum

Public Enum GET_F101_F
   COL_F20_F_ID = 0
   COL_F20_F_NO
   COL_COUNT
End Enum

Public Enum SRH_F101
   COL_F101_NO = 0
   COL_F101_DATE
   COL_F20_NO
   COL_TOT_AMOUNT
   COL_PROCURE_METHOD
   COL_STATUS
   COL_COUNT
End Enum

Public Enum REPEMSFB02_DETAIL
   COL_F101_ORDER_NO
   COL_QUANTITY
   COL_UNIT_NAME
   COL_ORDER_DETAIL
   COL_LAST_PRICE_DATE
   COL_LAST_PRICE
   COL_QUOTATION_PRICE
   COL_TOTAL_QUOTATION_PRICE
   COL_REMARK_S
   COL_COUNT
End Enum

Public Enum REPEMSFB02_ACC
   COL_PLAN_CODE
   COL_PROJECT_CODE
   COL_FUND_CODE
   COL_MONEY_CODE
   COL_ACC_NAME
   COL_RESERVE_AMT
   COL_COUNT
End Enum

Public Enum REPEMSFB03_DETAIL
   COL_F101_ORDER_NO
   COL_QUANTITY
   COL_UNIT_NAME
   COL_ORDER_DETAIL
   COL_QUOTATION_PRICE
   COL_TOTAL_QUOTATION_PRICE
   COL_COUNT
End Enum


Private Enum RESERVE_SERVICE_OPTION
   REQ_RESERVE = 1
   CANCEL_RESERVE
End Enum

Public Function GetVat(ByVal vatDate As String, f101_data As clsF101_DTO) As Boolean
On Error GoTo ErrHandle
    
   GetVat = False
   
   If f101_data Is Nothing Then GoTo BEFORE_EXIT

   e6_data.SET_VAT_DATE = vatDate
   
   If Not e6_service.GetVat(e6_data) Then GoTo BEFORE_EXIT
   f101_data.SET_E6VAT = e6_data
   
   GetVat = True
    
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetVat")
   Err.Raise gErrhandler.LastErrNo, "GetVat", gErrhandler.LastErrMsg
End Function

Public Function LstF20(f101_data As clsF101_DTO) As Boolean
On Error GoTo ErrHandle
    
   LstF20 = False
   
   If f101_data Is Nothing Then GoTo BEFORE_EXIT
   
   If Not f20_service.LstF20(f20_data) Then GoTo BEFORE_EXIT

   f101_data.SET_F_REC_COUNT = f20_data.GET_RECORD_COUNT
   f101_data.SET_CARRAY_F20 = f20_data.GET_F20_ARRAY
   
   LstF20 = True
    
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LstF20")
   Err.Raise gErrhandler.LastErrNo, "LstF20", gErrhandler.LastErrMsg
End Function

Public Function SrhF101(f101_data As clsF101_DTO) As Boolean
On Error GoTo ErrHandle
    
   SrhF101 = False
   
   If f101_data Is Nothing Then GoTo BEFORE_EXIT
   
   Dim sIn As Long
   Dim sOut As Long
   Dim retCode As Long
   Dim retMsg As String

   Dim i As Integer
   Dim j As Integer
   Dim rowCount As Integer
   Dim colCount As Integer
   
   Dim pdata() As String
   Dim cArray As CgrdArray
   Dim clsPipe As clsPipeData
      
   serviceName = "E11_SrhF101"
   
   sIn = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, sIn) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "PART_TYPE", gCurrAppPartType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "ORG_ID", gUser.org_id) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "F101_NO", f101_data.GET_F101_NO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "F101_DATE_FR", f101_data.GET_F101_DATE_FR) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "F101_DATE_TO", f101_data.GET_F101_DATE_TO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "F20_NO", f101_data.GET_F20_NO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "F20_DATE_FR", f101_data.GET_F20_DATE_FR) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "F20_DATE_TO", f101_data.GET_F20_DATE_TO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "REQ_STATUS", f101_data.GET_DOC_STATUS) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, serviceName, sIn, sOut) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, sOut, retCode, retMsg, True) Then GoTo BEFORE_EXIT
   
   rowCount = gSaSc.SASDGetValue(sOut, "RECORD_COUNT")
   colCount = gSaSc.SASDGetValue(sOut, "COL_COUNT")
   
   If Not CheckColumnEqual(colCount, SRH_F101.COL_COUNT) Then GoTo BEFORE_EXIT
   
   f101_data.SET_ROW_COUNT = rowCount

   Set clsPipe = New clsPipeData
   If rowCount > 0 Then
      If Not clsPipe.init(gSaSc, ColumnPipe, rowCount, colCount, sOut) Then
         GoTo BEFORE_EXIT
      End If
         
      Call clsPipe.SetValue(SRH_F101.COL_F101_NO, "F101_NO")
      Call clsPipe.SetValue(SRH_F101.COL_F101_DATE, "F101_DATE")
      Call clsPipe.SetValue(SRH_F101.COL_F20_NO, "F20_NO")
      Call clsPipe.SetValue(SRH_F101.COL_TOT_AMOUNT, "TOT_AMOUNT")
      Call clsPipe.SetValue(SRH_F101.COL_PROCURE_METHOD, "PROCURE_METHOD")
      Call clsPipe.SetValue(SRH_F101.COL_STATUS, "STATUS")
         
      Set cArray = New CgrdArray
      Call cArray.init(colCount)
      ReDim pdata(colCount) As String
      
      For i = 0 To rowCount - 1
         For j = 0 To colCount - 1
            pdata(j) = clsPipe.GetValue(j)
         Next
                                            
         If Not cArray.Add(pdata) Then
            GoTo BEFORE_EXIT
         End If
      Next
         
      f101_data.SET_CARRAY = cArray
   End If
   
   SrhF101 = True
    
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Call gErrhandler.LogError(MODULE_NAME, "SrhF101")
   Err.Raise gErrhandler.LastErrNo, "SrhF101", gErrhandler.LastErrMsg
End Function

Public Function LstF101(ByVal serviceOption As String, f101_data As clsF101_DTO, Optional ByVal dataFlag As String = "") As Boolean
On Error GoTo ErrHandle
    
   LstF101 = False
   
   If f101_data Is Nothing Then GoTo BEFORE_EXIT
   
   Dim sIn As Long
   Dim sOut As Long
   Dim retCode As Long
   Dim retMsg As String

   Dim i As Integer
   Dim j As Integer
   Dim rowCount As Integer
   Dim colCount As Integer
   
   Dim pdata() As String
   Dim cArray As CgrdArray
   Dim clsPipe As clsPipeData
      
   serviceName = "E11_LstF101"
   
   sIn = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, sIn) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "SERVICE_OPTION", serviceOption) Then GoTo BEFORE_EXIT
   
   If val(serviceOption) = 2 Then
      If Not SASDAddVar(gSaSc, sIn, "DATA_FLAG", dataFlag) Then GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSaSc, sIn, "BUDGET_EQUIP_TYPE", gBudgetEquipType.NonGov_Code) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "PART_TYPE", gCurrAppPartType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "ORG_ID", gUser.org_id) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "F101_NO", f101_data.GET_F101_NO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "SUBJECT", f101_data.GET_SUBJECT) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "F101_DATE_FR", f101_data.GET_F101_DATE_FR) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "F101_DATE_TO", f101_data.GET_F101_DATE_TO) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, serviceName, sIn, sOut) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, sOut, retCode, retMsg, True) Then GoTo BEFORE_EXIT
   
   rowCount = gSaSc.SASDGetValue(sOut, "ROW_COUNT")
   colCount = gSaSc.SASDGetValue(sOut, "COL_COUNT")
   
   If Not CheckColumnEqual(colCount, LST_F101.COL_COUNT) Then GoTo BEFORE_EXIT
   
   f101_data.SET_ROW_COUNT = rowCount

   Set clsPipe = New clsPipeData
   If rowCount > 0 Then
      If Not clsPipe.init(gSaSc, ColumnPipe, rowCount, colCount, sOut) Then
         GoTo BEFORE_EXIT
      End If
         
      Call clsPipe.SetValue(LST_F101.COL_F101_ID, "F101_ID")
      Call clsPipe.SetValue(LST_F101.COL_F101_NO, "F101_NO")
      Call clsPipe.SetValue(LST_F101.COL_SUBECT, "SUBJECT")
      Call clsPipe.SetValue(LST_F101.COL_F101_DATE, "F101_DATE")
      Call clsPipe.SetValue(LST_F101.COL_EXPECT_PRICE, "EXPECT_PRICE")
      Call clsPipe.SetValue(LST_F101.COL_VAT_TYPE, "VAT_TYPE")
         
      Set cArray = New CgrdArray
      Call cArray.init(colCount)
      ReDim pdata(colCount) As String
      
      For i = 0 To rowCount - 1
         For j = 0 To colCount - 1
            pdata(j) = clsPipe.GetValue(j)
         Next
                                            
         If Not cArray.Add(pdata) Then
            GoTo BEFORE_EXIT
         End If
      Next
         
      f101_data.SET_CARRAY = cArray
   End If
   
   LstF101 = True
    
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Call gErrhandler.LogError(MODULE_NAME, "LstF101")
   Err.Raise gErrhandler.LastErrNo, "LstF101", gErrhandler.LastErrMsg
End Function

Public Function GetF101(f101_data As clsF101_DTO, Optional ByVal dataFlag As String = "") As Boolean
On Error GoTo ErrHandle

   GetF101 = False

   If f101_data Is Nothing Then GoTo BEFORE_EXIT

   Dim sIn As Long
   Dim sOut As Long
   Dim retCode As Long
   Dim retMsg As String

   Dim i As Integer
   Dim j As Integer
   Dim rowCount As Integer
   Dim rowCountD As Long
   Dim colCount As Integer
   Dim colCountD  As Long
   
   Dim pdata() As String
   Dim nameDetail() As String
   Dim cArray As CgrdArray
   Dim cArray_F20 As CgrdArray
   Dim clsPipe As clsPipeData
   Dim clsPipeF20 As clsPipeData
   
   serviceName = "E11_GetF101"

   sIn = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, sIn) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "F101_NO", f101_data.GET_F101_NO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "DATA_FLAG", dataFlag) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "BUDGET_EQUIP_TYPE", gBudgetEquipType.NonGov_Code) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "PART_TYPE", gCurrAppPartType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "ORG_ID", gUser.org_id) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, serviceName, sIn, sOut) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, sOut, retCode, retMsg, True) Then GoTo BEFORE_EXIT

   rowCount = val(gSaSc.SASDGetValue(sOut, "ROW_COUNT"))
   colCount = val(gSaSc.SASDGetValue(sOut, "COL_COUNT"))
   
   f101_data.SET_ROW_COUNT = rowCount
   f101_data.SET_F101_ID = SASDGetValue(gSaSc, sOut, "F101_ID")
   f101_data.SET_F101_NO = SASDGetValue(gSaSc, sOut, "F101_NO")
   f101_data.SET_F101_DATE = SASDGetValue(gSaSc, sOut, "F101_DATE")
   f101_data.SET_INFORM = SASDGetValue(gSaSc, sOut, "INFORM")
   f101_data.SET_SUBJECT = SASDGetValue(gSaSc, sOut, "SUBJECT")
   f101_data.SET_REASON = SASDGetValue(gSaSc, sOut, "REASON")
   f101_data.SET_PROCURE_METHOD = SASDGetValue(gSaSc, sOut, "PROCURE_METHOD")
   f101_data.SET_PROCURE_METHOD_DESC = SASDGetValue(gSaSc, sOut, "PROCURE_METHOD_DESC")
   f101_data.SET_PART_TYPE = SASDGetValue(gSaSc, sOut, "PART_TYPE")
   f101_data.SET_PART_TYPE_DESC = SASDGetValue(gSaSc, sOut, "PART_TYPE_DESC")
   f101_data.SET_PROCURE_REASON = SASDGetValue(gSaSc, sOut, "PROCURE_REASON")
   f101_data.SET_EXPECT_PRICE = SASDGetValue(gSaSc, sOut, "EXPECT_PRICE")
   f101_data.SET_EXPECT_DATE = SASDGetValue(gSaSc, sOut, "EXPECT_DATE")
   f101_data.SET_EXPECT_DATE_TYPE = SASDGetValue(gSaSc, sOut, "EXPECT_DATE_TYPE")
   f101_data.SET_VAT_TYPE = SASDGetValue(gSaSc, sOut, "VAT_TYPE")
   f101_data.SET_VAT_RATE = SASDGetValue(gSaSc, sOut, "VAT_RATE")
   f101_data.SET_VAT_AMT = SASDGetValue(gSaSc, sOut, "VAT_AMT")
   f101_data.SET_TOT_AMT_NOVAT = SASDGetValue(gSaSc, sOut, "TOT_AMT_NOVAT")
   f101_data.SET_DOC_STATUS = SASDGetValue(gSaSc, sOut, "DOC_STATUS")
   f101_data.SET_REQ_STATUS = SASDGetValue(gSaSc, sOut, "REQ_STATUS")
   f101_data.SET_REQ_BG_STEP = SASDGetValue(gSaSc, sOut, "REQ_BG_STEP")
   f101_data.SET_RESERVE_STATUS = SASDGetValue(gSaSc, sOut, "RESERVE_STATUS")
   f101_data.SET_TOT_LIST = SASDGetValue(gSaSc, sOut, "TOT_LIST")
   f101_data.SET_TOT_AMOUNT = SASDGetValue(gSaSc, sOut, "TOT_AMOUNT")
   f101_data.SET_CREATE_USER = SASDGetValue(gSaSc, sOut, "CREATE_USER")
   f101_data.SET_CREATE_DATETIME = SASDGetValue(gSaSc, sOut, "CREATE_DATETIME")
   f101_data.SET_UPDATE_USER = SASDGetValue(gSaSc, sOut, "UPDATE_USER")
   f101_data.SET_UPDATE_DATETIME = SASDGetValue(gSaSc, sOut, "UPDATE_DATETIME")
   f101_data.SET_TENDER1_NAME = SASDGetValue(gSaSc, sOut, "TENDER1_NAME")
   f101_data.SET_TENDER1_POS = SASDGetValue(gSaSc, sOut, "TENDER1_POS")
   f101_data.SET_TENDER2_NAME = SASDGetValue(gSaSc, sOut, "TENDER2_NAME")
   f101_data.SET_TENDER2_POS = SASDGetValue(gSaSc, sOut, "TENDER2_POS")
   f101_data.SET_TENDER3_NAME = SASDGetValue(gSaSc, sOut, "TENDER3_NAME")
   f101_data.SET_TENDER3_POS = SASDGetValue(gSaSc, sOut, "TENDER3_POS")
   f101_data.SET_TENDER4_NAME = SASDGetValue(gSaSc, sOut, "TENDER4_NAME")
   f101_data.SET_TENDER4_POS = SASDGetValue(gSaSc, sOut, "TENDER4_POS")
   f101_data.SET_TENDER5_NAME = SASDGetValue(gSaSc, sOut, "TENDER5_NAME")
   f101_data.SET_TENDER5_POS = SASDGetValue(gSaSc, sOut, "TENDER5_POS")
   f101_data.SET_TENDER6_NAME = SASDGetValue(gSaSc, sOut, "TENDER6_NAME")
   f101_data.SET_TENDER6_POS = SASDGetValue(gSaSc, sOut, "TENDER6_POS")
   f101_data.SET_TENDER7_NAME = SASDGetValue(gSaSc, sOut, "TENDER7_NAME")
   f101_data.SET_TENDER7_POS = SASDGetValue(gSaSc, sOut, "TENDER7_POS")
   f101_data.SET_TENDER1_RES = SASDGetValue(gSaSc, sOut, "TENDER1_RES")
   f101_data.SET_TENDER2_RES = SASDGetValue(gSaSc, sOut, "TENDER2_RES")
   f101_data.SET_TENDER3_RES = SASDGetValue(gSaSc, sOut, "TENDER3_RES")
   f101_data.SET_TENDER4_RES = SASDGetValue(gSaSc, sOut, "TENDER4_RES")
   f101_data.SET_TENDER5_RES = SASDGetValue(gSaSc, sOut, "TENDER5_RES")
   f101_data.SET_TENDER6_RES = SASDGetValue(gSaSc, sOut, "TENDER6_RES")
   f101_data.SET_TENDER7_RES = SASDGetValue(gSaSc, sOut, "TENDER7_RES")
   f101_data.SET_EXAMINE1_NAME = SASDGetValue(gSaSc, sOut, "EXAMINE1_NAME")
   f101_data.SET_EXAMINE1_POS = SASDGetValue(gSaSc, sOut, "EXAMINE1_POS")
   f101_data.SET_EXAMINE1_RES = SASDGetValue(gSaSc, sOut, "EXAMINE1_RES")
   f101_data.SET_EXAMINE2_NAME = SASDGetValue(gSaSc, sOut, "EXAMINE2_NAME")
   f101_data.SET_EXAMINE2_POS = SASDGetValue(gSaSc, sOut, "EXAMINE2_POS")
   f101_data.SET_EXAMINE2_RES = SASDGetValue(gSaSc, sOut, "EXAMINE2_RES")
   f101_data.SET_EXAMINE3_NAME = SASDGetValue(gSaSc, sOut, "EXAMINE3_NAME")
   f101_data.SET_EXAMINE3_POS = SASDGetValue(gSaSc, sOut, "EXAMINE3_POS")
   f101_data.SET_EXAMINE3_RES = SASDGetValue(gSaSc, sOut, "EXAMINE3_RES")
   f101_data.SET_EXAMINE4_NAME = SASDGetValue(gSaSc, sOut, "EXAMINE4_NAME")
   f101_data.SET_EXAMINE4_POS = SASDGetValue(gSaSc, sOut, "EXAMINE4_POS")
   f101_data.SET_EXAMINE4_RES = SASDGetValue(gSaSc, sOut, "EXAMINE4_RES")
   f101_data.SET_EXAMINE5_NAME = SASDGetValue(gSaSc, sOut, "EXAMINE5_NAME")
   f101_data.SET_EXAMINE5_POS = SASDGetValue(gSaSc, sOut, "EXAMINE5_POS")
   f101_data.SET_EXAMINE5_RES = SASDGetValue(gSaSc, sOut, "EXAMINE5_RES")
   f101_data.SET_ASSESS1_NAME = SASDGetValue(gSaSc, sOut, "ASSESS1_NAME")
   f101_data.SET_ASSESS1_POS = SASDGetValue(gSaSc, sOut, "ASSESS1_POS")
   f101_data.SET_ASSESS2_NAME = SASDGetValue(gSaSc, sOut, "ASSESS2_NAME")
   f101_data.SET_ASSESS2_POS = SASDGetValue(gSaSc, sOut, "ASSESS2_POS")
   f101_data.SET_ASSESS3_NAME = SASDGetValue(gSaSc, sOut, "ASSESS3_NAME")
   f101_data.SET_ASSESS3_POS = SASDGetValue(gSaSc, sOut, "ASSESS3_POS")
   f101_data.SET_RECEIVE_CASE1_NAME = SASDGetValue(gSaSc, sOut, "RECEIVE_CASE1_NAME")
   f101_data.SET_RECEIVE_CASE1_POS = SASDGetValue(gSaSc, sOut, "RECEIVE_CASE1_POS")
   f101_data.SET_RECEIVE_CASE2_NAME = SASDGetValue(gSaSc, sOut, "RECEIVE_CASE2_NAME")
   f101_data.SET_RECEIVE_CASE2_POS = SASDGetValue(gSaSc, sOut, "RECEIVE_CASE2_POS")
   f101_data.SET_COMMITTEE1_NAME = SASDGetValue(gSaSc, sOut, "COMMITTEE1_NAME")
   f101_data.SET_COMMITTEE1_POS = SASDGetValue(gSaSc, sOut, "COMMITTEE1_POS")
   f101_data.SET_COMMITTEE2_NAME = SASDGetValue(gSaSc, sOut, "COMMITTEE2_NAME")
   f101_data.SET_COMMITTEE2_POS = SASDGetValue(gSaSc, sOut, "COMMITTEE2_POS")
   f101_data.SET_COMMITTEE3_NAME = SASDGetValue(gSaSc, sOut, "COMMITTEE3_NAME")
   f101_data.SET_COMMITTEE3_POS = SASDGetValue(gSaSc, sOut, "COMMITTEE3_POS")
   f101_data.SET_REMARK1 = SASDGetValue(gSaSc, sOut, "REMARK1")
   f101_data.SET_REMARK2 = SASDGetValue(gSaSc, sOut, "REMARK2")
   f101_data.SET_REMARK3 = SASDGetValue(gSaSc, sOut, "REMARK3")
   f101_data.SET_REMARK4 = SASDGetValue(gSaSc, sOut, "REMARK4")
   f101_data.SET_REMARK5 = SASDGetValue(gSaSc, sOut, "REMARK5")
   f101_data.SET_PROPOSE_NAME = SASDGetValue(gSaSc, sOut, "PROPOSE_NAME")
   f101_data.SET_PROPOSE_POS = SASDGetValue(gSaSc, sOut, "PROPOSE_POS")
   f101_data.SET_PROPOSE_DATE = SASDGetValue(gSaSc, sOut, "PROPOSE_DATE")
   f101_data.SET_CONTROL_BUDGET_NAME = SASDGetValue(gSaSc, sOut, "CONTROL_BUDGET_NAME")
   f101_data.SET_CONTROL_BUDGET_POS = SASDGetValue(gSaSc, sOut, "CONTROL_BUDGET_POS")
   f101_data.SET_CONTROL_BUDGET_DATE = SASDGetValue(gSaSc, sOut, "CONTROL_BUDGET_DATE")
   f101_data.SET_AUDIT_NAME = SASDGetValue(gSaSc, sOut, "AUDIT_NAME")
   f101_data.SET_AUDIT_POS = SASDGetValue(gSaSc, sOut, "AUDIT_POS")
   f101_data.SET_AUDIT_DATE = SASDGetValue(gSaSc, sOut, "AUDIT_DATE")
   f101_data.SET_APPROVE_NAME = SASDGetValue(gSaSc, sOut, "APPROVE_NAME")
   f101_data.SET_APPROVE_POS = SASDGetValue(gSaSc, sOut, "APPROVE_POS")
   f101_data.SET_APPROVE_DATE = SASDGetValue(gSaSc, sOut, "APPROVE_DATE")

   If gCurrAppPartType = gAppType.App_Part_Type_E Then
       rowCountD = val(gSaSc.SASDGetValue(sOut, "E_REC_COUNT"))
       colCountD = val(gSaSc.SASDGetValue(sOut, "E_COL_COUNT"))
       
       If Not CheckColumnEqual(colCountD, GET_F101_E.COL_COUNT) Then GoTo BEFORE_EXIT
       
       f101_data.SET_E_REC_COUNT = rowCountD
       
       ReDim pdata(GET_F101_E.COL_COUNT) As String
   ElseIf gCurrAppPartType = gAppType.App_Part_Type_P Then
       rowCountD = val(gSaSc.SASDGetValue(sOut, "P_REC_COUNT"))
       colCountD = val(gSaSc.SASDGetValue(sOut, "P_COL_COUNT"))
       
       If Not CheckColumnEqual(colCountD, GET_F101_P.COL_COUNT) Then GoTo BEFORE_EXIT
       
       f101_data.SET_P_REC_COUNT = rowCountD
       
       ReDim pdata(GET_F101_P.COL_COUNT) As String
   ElseIf gCurrAppPartType = gAppType.App_Part_Type_S Then
      f101_data.SET_EXPECT_DATE_FR = SASDGetValue(gSaSc, sOut, "EXPECT_DATE_FR")
      f101_data.SET_EXPECT_DATE_TO = SASDGetValue(gSaSc, sOut, "EXPECT_DATE_TO")
      f101_data.SET_SERVICE_TYPE = SASDGetValue(gSaSc, sOut, "SERVICE_TYPE")
      f101_data.SET_REF_DOC_NO = SASDGetValue(gSaSc, sOut, "REF_DOC_NO")
      f101_data.SET_REF_DOC_DATE = SASDGetValue(gSaSc, sOut, "REF_DOC_DATE")
      
      rowCountD = val(gSaSc.SASDGetValue(sOut, "S_REC_COUNT"))
      colCountD = val(gSaSc.SASDGetValue(sOut, "S_COL_COUNT"))
      
'      If Not CheckColumnEqual(colCountD, GET_F101_S.COL_COUNT) Then GoTo BEFORE_EXIT
       
      f101_data.SET_S_REC_COUNT = rowCountD
      ReDim pdata(GET_F101_S.COL_COUNT) As String
   End If
    
   Set clsPipe = New clsPipeData
   If rowCountD > 0 Then
      If Not blNotLoadName Then Call SetNameDetail(gCurrAppPartType, nameDetail)
           
      If Not clsPipe.init(gSaSc, ColumnPipe, rowCountD, colCountD, sOut) Then
         GoTo BEFORE_EXIT
      End If
         
      For i = 0 To colCountD - 1
         pdata(i) = SASDGetValue(gSaSc, sOut, nameDetail(i))
         Call clsPipe.SetValue(i, nameDetail(i))
      Next i
         
      Set cArray = New CgrdArray
      Call cArray.init(colCountD)
      ReDim pdata(colCountD) As String
      For i = 0 To rowCountD - 1
         For j = 0 To colCountD - 1
            pdata(j) = clsPipe.GetValue(j)
         Next
                                            
         If Not cArray.Add(pdata) Then
            GoTo BEFORE_EXIT
         End If
      Next
         
      f101_data.SET_CARRAY = cArray
      If gCurrAppPartType = gAppType.App_Part_Type_E Then
         f101_data.SET_E_F101_ORDER_NO = pdata(GET_F101.COL_F101_ORDER_NO)
         f101_data.SET_E_ORDER_DETAIL = pdata(GET_F101.COL_ORDER_DETAIL)
         f101_data.SET_E_UNIT_ID = pdata(GET_F101.COL_UNIT_ID)
         f101_data.SET_E_UNIT_CODE = pdata(GET_F101.COL_UNIT_CODE)
         f101_data.SET_E_UNIT_NAME = pdata(GET_F101.COL_UNIT_NAME)
         f101_data.SET_E_QUANTITY = pdata(GET_F101.COL_QUANTITY)
         f101_data.SET_E_LAST_PRICE_DATE = pdata(GET_F101.COL_LAST_PRICE_DATE)
         f101_data.SET_E_LAST_PRICE = pdata(GET_F101.COL_LAST_PRICE)
         f101_data.SET_E_LAST_PRICE_NOVAT = pdata(GET_F101.COL_LAST_PRICE_NOVAT)
         f101_data.SET_E_QUOTATION_PRICE = pdata(GET_F101.COL_QUOTATION_PRICE)
         f101_data.SET_E_TOT_QUOTATION_PRICE = pdata(GET_F101.COL_TOT_QUOTATION_PRICE)
         f101_data.SET_E_F101_D_ID = pdata(GET_F101_E.COL_F101_D_ID)
         f101_data.SET_E_EQ_TYPE_CODE = pdata(GET_F101_E.COL_EQ_TYPE_CODE)
         f101_data.SET_E_EQ_TYPE_NAME = pdata(GET_F101_E.COL_EQ_TYPE_NAME)
      ElseIf gCurrAppPartType = gAppType.App_Part_Type_P Then
         f101_data.SET_P_F101_ORDER_NO = pdata(GET_F101.COL_F101_ORDER_NO)
         f101_data.SET_P_ORDER_DETAIL = pdata(GET_F101.COL_ORDER_DETAIL)
         f101_data.SET_P_UNIT_ID = pdata(GET_F101.COL_UNIT_ID)
         f101_data.SET_P_UNIT_CODE = pdata(GET_F101.COL_UNIT_CODE)
         f101_data.SET_P_UNIT_NAME = pdata(GET_F101.COL_UNIT_NAME)
         f101_data.SET_P_QUANTITY = pdata(GET_F101.COL_QUANTITY)
         f101_data.SET_P_LAST_PRICE_DATE = pdata(GET_F101.COL_LAST_PRICE_DATE)
         f101_data.SET_P_LAST_PRICE = pdata(GET_F101.COL_LAST_PRICE)
         f101_data.SET_P_LAST_PRICE_NOVAT = pdata(GET_F101.COL_LAST_PRICE_NOVAT)
         f101_data.SET_P_QUOTATION_PRICE = pdata(GET_F101.COL_QUOTATION_PRICE)
         f101_data.SET_P_TOT_QUOTATION_PRICE = pdata(GET_F101.COL_TOT_QUOTATION_PRICE)
         f101_data.SET_P_F101_P_ID = pdata(GET_F101_P.COL_F101_P_ID)
         f101_data.SET_P_ASSET_OFF_EQ_ID = pdata(GET_F101_P.COL_ASSET_OFF_EQ_ID)
         f101_data.SET_P_ASSET_OFF_EQ_CODE = pdata(GET_F101_P.COL_ASSET_OFF_EQ_CODE)
         f101_data.SET_P_ASSET_OFF_EQ_NAME = pdata(GET_F101_P.COL_ASSET_OFF_EQ_NAME)
         f101_data.SET_P_OFF_EQ_TYPE_CODE = pdata(GET_F101_P.COL_OFF_EQ_TYPE_CODE)
         f101_data.SET_P_OFF_EQ_TYPE_NAME = pdata(GET_F101_P.COL_OFF_EQ_TYPE_NAME)
      ElseIf gCurrAppPartType = gAppType.App_Part_Type_S Then
         f101_data.SET_F409_ID = (pdata(GET_F101_S.COL_F409_ID))
         f101_data.SET_F409_NO = (pdata(GET_F101_S.COL_F409_NO))
      End If
   End If
    
   rowCountD = val(gSaSc.SASDGetValue(sOut, "F_REC_COUNT"))
   colCountD = val(gSaSc.SASDGetValue(sOut, "F_COL_COUNT"))
   
   If Not CheckColumnEqual(colCountD, GET_F101_F.COL_COUNT) Then GoTo BEFORE_EXIT
   
   f101_data.SET_F20_ID = SASDGetValue(gSaSc, sOut, "F20_ID")
   f101_data.SET_F20_NO = SASDGetValue(gSaSc, sOut, "F20_NO")
   
   Set clsPipeF20 = New clsPipeData
   f101_data.SET_F_REC_COUNT = rowCountD
   If rowCountD > 0 Then
      If Not clsPipeF20.init(gSaSc, ColumnPipe, rowCountD, colCountD, sOut) Then
         GoTo BEFORE_EXIT
      End If
      
      Call clsPipeF20.SetValue(GET_F101_F.COL_F20_F_ID, "F20_ID")
      Call clsPipeF20.SetValue(GET_F101_F.COL_F20_F_NO, "F20_NO")
      
      Set cArray = New CgrdArray
      Call cArray.init(colCountD)
      ReDim pdata(colCountD) As String
      For i = 0 To rowCountD - 1
         For j = 0 To colCountD - 1
            pdata(j) = clsPipeF20.GetValue(j)
         Next
                                            
         If Not cArray.Add(pdata) Then
            GoTo BEFORE_EXIT
         End If
      Next
      
      f101_data.SET_CARRAY_F20 = cArray
   End If
   
   f101_data.SET_LAST_F101_NO = f101_data.GET_F101_NO
   
   GetF101 = True
       
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Call gErrhandler.LogError(MODULE_NAME, "GetF101")
   Err.Raise gErrhandler.LastErrNo, "GetF101", gErrhandler.LastErrMsg
End Function

Public Function GetRefF20(f101_data As clsF101_DTO) As Boolean
On Error GoTo ErrHandle
    
   GetRefF20 = False
   
   If f101_data Is Nothing Then GoTo BEFORE_EXIT
   
   f20_data.SET_RECORD_COUNT = f101_data.GET_F_REC_COUNT
   f20_data.SET_F20_ID = f101_data.GET_F20_ID
   f20_data.SET_F20_NO = f101_data.GET_F20_NO
   f20_data.SET_F20_PART_TYPE = f101_data.GET_F20_PART_TYPE
   f20_data.SET_F101_DATE = f101_data.GET_F101_DATE
   
   If Not f20_service.GetRefF20(f20_data) Then GoTo BEFORE_EXIT
   
   f101_data.SET_CARRAY_F20 = f20_data.GET_F20_ARRAY
   
   GetRefF20 = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetRefF20")
   Err.Raise gErrhandler.LastErrNo, "GetRefF20", gErrhandler.LastErrMsg
End Function


Public Function GetRefF409(f101_data As clsF101_DTO, f409_no As String) As Boolean
On Error GoTo ErrHandle
    
   GetRefF409 = False
      
   Dim cArray As CgrdArray
   Dim clsPipe As clsPipeData
   Dim pdata() As String

   Dim i As Integer
   Dim j As Integer
   Dim rowCount As Integer
   Dim colCount As Integer
   Dim strTmp As String

   Dim retMsg As String
   Dim sIn As Long
   Dim sOut As Long
   Dim retCode As Long

   serviceName = "E11_GetRefF409"
   sIn = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, sIn) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "ORG_ID", gUser.org_id) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "BUDGET_TYPE", gCurrBudgetType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "F409_NO", f409_no) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "F101_DATE", f101_data.GET_F101_DATE) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, serviceName, sIn, sOut) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, sOut, retCode, retMsg, True) Then GoTo BEFORE_EXIT

   f101_data.SET_F409_ID = SASDGetValue(gSaSc, sOut, "F409_ID")
   f101_data.SET_F409_NO = SASDGetValue(gSaSc, sOut, "F409_NO")
   f101_data.SET_EXPECT_DATE = SASDGetValue(gSaSc, sOut, "SERVICE_TYPE")
   f101_data.SET_EXPECT_DATE_TYPE = SASDGetValue(gSaSc, sOut, "SERVICE_TYPE")
   
   rowCount = gSaSc.SASDGetValue(sOut, "S_REC_COUNT")

   Set clsPipe = New clsPipeData
   If rowCount > 0 Then

      If Not clsPipe.init(gSaSc, ColumnPipe, rowCount, GET_F101_S.COL_COUNT, sOut) Then
         GoTo BEFORE_EXIT
      End If
          
      Call clsPipe.SetValue(GET_F101_S.COL_F409_D_ID, "S_F409_D_ID")
      Call clsPipe.SetValue(GET_F101_S.COL_OFF_EQ_ID, "S_OFF_EQ_ID")
      Call clsPipe.SetValue(GET_F101_S.COL_OFF_EQ_NO, "S_OFF_EQ_NO")
      Call clsPipe.SetValue(GET_F101_S.COL_SERVICE_DESC, "S_REPAIR_DESC ")
      Call clsPipe.SetValue(GET_F101_S.COL_QUANTITY, "S_QUANTITY")
      Call clsPipe.SetValue(GET_F101_S.COL_LAST_PRICE_DATE, "S_LAST_PRICE_DATE")
      Call clsPipe.SetValue(GET_F101_S.COL_LAST_PRICE, "S_LAST_PRICE")
      Call clsPipe.SetValue(GET_F101_S.COL_LAST_PRICE_NOVAT, "S_LAST_PRICE_NO_VAT")
      Call clsPipe.SetValue(GET_F101_S.COL_MAIN_ORDER_NO, "S_MAIN_ORDER_NO")
      Call clsPipe.SetValue(GET_F101_S.COL_DTL_ORDER_NO, "S_DTL_ORDER_NO")

      Set cArray = New CgrdArray
      Call cArray.init(GET_F101_S.COL_COUNT)
      ReDim pdata(GET_F101_S.COL_COUNT) As String

      For i = 0 To rowCount - 1
         For j = 0 To GET_F101_S.COL_COUNT - 1
            pdata(j) = clsPipe.GetValue(j)
         Next

         If Not cArray.Add(pdata) Then
            GoTo BEFORE_EXIT
         End If
      Next
   
    f101_data.SET_CARRAY = cArray

   End If
   
   
   GetRefF409 = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetRefF20")
   Err.Raise gErrhandler.LastErrNo, "GetRefF20", gErrhandler.LastErrMsg
End Function

Public Function DelF101(f101_data As clsF101_DTO) As Boolean
On Error GoTo ErrHandle
    
   DelF101 = False
   
   If f101_data Is Nothing Then GoTo BEFORE_EXIT
   
   Dim sIn As Long
   Dim sOut As Long
   Dim retCode As Long
   Dim retMsg As String
    
   serviceName = "E11_DelF101"
   
   sIn = gSaSc.SASDAlloc
      
   If Not SASDClear(gSaSc, sIn) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "F101_ID", f101_data.GET_F101_ID) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, serviceName, sIn, sOut) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Delete(gSaSc, sOut, retCode, retMsg, True) Then GoTo BEFORE_EXIT

   DelF101 = True
    
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Call gErrhandler.LogError(MODULE_NAME, "DelF101")
   Err.Raise gErrhandler.LastErrNo, "DelF101", gErrhandler.LastErrMsg
End Function

Public Function SendF101(f101_data As clsF101_DTO, ByVal serviceOption As String) As Boolean
On Error GoTo ErrHandle
    
   SendF101 = False
   
   If Trim(f101_data.GET_F101_ID) = "" Or Trim(serviceOption) = "" Then GoTo BEFORE_EXIT
   
   Dim retMsg As String
   Dim sIn As Long
   Dim sOut As Long
   Dim retCode As Long
   
   serviceName = "E11_SendF101"
   
   sIn = gSaSc.SASDAlloc
      
   If Not SASDClear(gSaSc, sIn) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "F101_ID", f101_data.GET_F101_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "SERVICE_OPTION", serviceOption) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, serviceName, sIn, sOut) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Update(gSaSc, sOut, retCode, retMsg, True) Then GoTo BEFORE_EXIT
   
   Select Case serviceOption
      Case RESERVE_SERVICE_OPTION.REQ_RESERVE
         f101_data.SET_RESERVE_STATUS = RESERVE_STATUS_YES
         f101_data.SET_REQ_STATUS = gReqStatusF101.ReserveReq
         f101_data.SET_DOC_STATUS = gSTATUS_OK
      
      Case RESERVE_SERVICE_OPTION.CANCEL_RESERVE
         f101_data.SET_RESERVE_STATUS = RESERVE_STATUS_NO
         f101_data.SET_REQ_STATUS = IIf(f101_data.GET_REQ_BG_STEP = "Y", gReqStatusF101.Quotation, gReqStatusF101.Open)
         f101_data.SET_DOC_STATUS = gSTATUS_CANCEL
   End Select
   
   SendF101 = True
    
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Call gErrhandler.LogError(MODULE_NAME, "SendF101")
   Err.Raise gErrhandler.LastErrNo, "SendF101", gErrhandler.LastErrMsg
End Function

Public Function InsF101(f101_data As clsF101_DTO) As Boolean
On Error GoTo ErrHandle
    
   InsF101 = False
   
   If f101_data Is Nothing Then GoTo BEFORE_EXIT
   
   Dim retMsg As String
   Dim sIn As Long
   Dim sOut As Long
   Dim retCode As Long
   
   serviceName = "E11_InsF101"
   
   sIn = gSaSc.SASDAlloc
      
   If Not SASDClear(gSaSc, sIn) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "BUDGET_EQUIP_TYPE", gBudgetEquipType.NonGov_Code) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "PART_TYPE", gCurrAppPartType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "ORG_ID", gUser.org_id) Then GoTo BEFORE_EXIT
   If Not AddVarForInsUpd(sIn, f101_data) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, serviceName, sIn, sOut) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Insert(gSaSc, sOut, retCode, retMsg, True) Then GoTo BEFORE_EXIT

   InsF101 = True
    
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Call gErrhandler.LogError(MODULE_NAME, "InsF101")
   Err.Raise gErrhandler.LastErrNo, "InsF101", gErrhandler.LastErrMsg
End Function

Public Function UpdF101(f101_data As clsF101_DTO) As Boolean
On Error GoTo ErrHandle
    
   UpdF101 = False
   
   If f101_data Is Nothing Then GoTo BEFORE_EXIT
   
   Dim retMsg As String
   Dim sIn As Long
   Dim sOut As Long
   Dim retCode As Long
   
   serviceName = "E11_UpdF101"
   
   sIn = gSaSc.SASDAlloc
      
   If Not SASDClear(gSaSc, sIn) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "F101_ID", f101_data.GET_F101_ID) Then GoTo BEFORE_EXIT
   
   If Not AddVarForInsUpd(sIn, f101_data) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, serviceName, sIn, sOut) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Update(gSaSc, sOut, retCode, retMsg, True) Then GoTo BEFORE_EXIT

   UpdF101 = True
    
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Call gErrhandler.LogError(MODULE_NAME, "UpdF101")
   Err.Raise gErrhandler.LastErrNo, "UpdF101", gErrhandler.LastErrMsg
End Function

Private Function AddVarForInsUpd(ByRef sIn, f101_data As clsF101_DTO) As Boolean
On Error GoTo ErrHandle
    
    AddVarForInsUpd = False
    
    If f101_data Is Nothing Then GoTo BEFORE_EXIT
    
    If Not SASDAddVar(gSaSc, sIn, "F101_NO", f101_data.GET_F101_NO) Then GoTo BEFORE_EXIT
    If Not SASDAddVar(gSaSc, sIn, "F101_DATE", f101_data.GET_F101_DATE) Then GoTo BEFORE_EXIT
    If Not SASDAddVar(gSaSc, sIn, "INFORM", f101_data.GET_INFORM) Then GoTo BEFORE_EXIT
    If Not SASDAddVar(gSaSc, sIn, "SUBJECT", f101_data.GET_SUBJECT) Then GoTo BEFORE_EXIT
    If Not SASDAddVar(gSaSc, sIn, "REASON", f101_data.GET_REASON) Then GoTo BEFORE_EXIT
    If Not SASDAddVar(gSaSc, sIn, "PROCURE_METHOD", f101_data.GET_PROCURE_METHOD) Then GoTo BEFORE_EXIT
    If Not SASDAddVar(gSaSc, sIn, "PROCURE_REASON", f101_data.GET_PROCURE_REASON) Then GoTo BEFORE_EXIT
    If Not SASDAddVar(gSaSc, sIn, "EXPECT_PRICE", f101_data.GET_EXPECT_PRICE) Then GoTo BEFORE_EXIT
    If Not SASDAddVar(gSaSc, sIn, "EXPECT_DATE", f101_data.GET_EXPECT_DATE) Then GoTo BEFORE_EXIT
    If Not SASDAddVar(gSaSc, sIn, "EXPECT_DATE_TYPE", f101_data.GET_EXPECT_DATE_TYPE) Then GoTo BEFORE_EXIT
    
    If gCurrAppPartType = gAppType.App_Part_Type_S Then
    
      If Not SASDAddVar(gSaSc, sIn, "SERVICE_TYPE", f101_data.GET_SERVICE_TYPE) Then GoTo BEFORE_EXIT
      
      If f101_data.GET_EXPECT_DATE_TYPE = gExpectDate.Date Then
         If Not SASDAddVar(gSaSc, sIn, "EXPECT_DATE_FR", f101_data.GET_EXPECT_DATE_FR) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSaSc, sIn, "EXPECT_DATE_TO", f101_data.GET_EXPECT_DATE_TO) Then GoTo BEFORE_EXIT
      End If
      If f101_data.GET_SERVICE_TYPE = "O" Then
         If Not SASDAddVar(gSaSc, sIn, "REF_DOC_NO", f101_data.GET_REF_DOC_NO) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSaSc, sIn, "REF_DOC_DATE", f101_data.GET_REF_DOC_DATE) Then GoTo BEFORE_EXIT
      End If
    End If
        
    If Not SASDAddVar(gSaSc, sIn, "VAT_TYPE", f101_data.GET_VAT_TYPE) Then GoTo BEFORE_EXIT
    If Not SASDAddVar(gSaSc, sIn, "VAT_RATE", f101_data.GET_VAT_RATE) Then GoTo BEFORE_EXIT
    If Not SASDAddVar(gSaSc, sIn, "VAT_AMT", f101_data.GET_VAT_AMT) Then GoTo BEFORE_EXIT
    If Not SASDAddVar(gSaSc, sIn, "TOT_AMT_NOVAT", f101_data.GET_TOT_AMT_NOVAT) Then GoTo BEFORE_EXIT
    If Not SASDAddVar(gSaSc, sIn, "TOT_AMOUNT", f101_data.GET_TOT_AMOUNT) Then GoTo BEFORE_EXIT
    If Not SASDAddVar(gSaSc, sIn, "TOT_LIST", f101_data.GET_TOT_LIST) Then GoTo BEFORE_EXIT
    
    If Not SASDAddVar(gSaSc, sIn, "TENDER1_NAME", f101_data.GET_TENDER1_NAME) Then GoTo BEFORE_EXIT
    If Not SASDAddVar(gSaSc, sIn, "TENDER1_POS", f101_data.GET_TENDER1_POS) Then GoTo BEFORE_EXIT
    If Not SASDAddVar(gSaSc, sIn, "TENDER2_NAME", f101_data.GET_TENDER2_NAME) Then GoTo BEFORE_EXIT
    If Not SASDAddVar(gSaSc, sIn, "TENDER2_POS", f101_data.GET_TENDER2_POS) Then GoTo BEFORE_EXIT
    If Not SASDAddVar(gSaSc, sIn, "TENDER3_NAME", f101_data.GET_TENDER3_NAME) Then GoTo BEFORE_EXIT
    If Not SASDAddVar(gSaSc, sIn, "TENDER3_POS", f101_data.GET_TENDER3_POS) Then GoTo BEFORE_EXIT
    If Not SASDAddVar(gSaSc, sIn, "TENDER4_NAME", f101_data.GET_TENDER4_NAME) Then GoTo BEFORE_EXIT
    If Not SASDAddVar(gSaSc, sIn, "TENDER4_POS", f101_data.GET_TENDER4_POS) Then GoTo BEFORE_EXIT
    If Not SASDAddVar(gSaSc, sIn, "TENDER5_NAME", f101_data.GET_TENDER5_NAME) Then GoTo BEFORE_EXIT
    If Not SASDAddVar(gSaSc, sIn, "TENDER5_POS", f101_data.GET_TENDER5_POS) Then GoTo BEFORE_EXIT
    If Not SASDAddVar(gSaSc, sIn, "TENDER6_NAME", f101_data.GET_TENDER6_NAME) Then GoTo BEFORE_EXIT
    If Not SASDAddVar(gSaSc, sIn, "TENDER6_POS", f101_data.GET_TENDER6_POS) Then GoTo BEFORE_EXIT
    If Not SASDAddVar(gSaSc, sIn, "TENDER7_NAME", f101_data.GET_TENDER7_NAME) Then GoTo BEFORE_EXIT
    If Not SASDAddVar(gSaSc, sIn, "TENDER7_POS", f101_data.GET_TENDER7_POS) Then GoTo BEFORE_EXIT
    If Not SASDAddVar(gSaSc, sIn, "TENDER1_RES", f101_data.GET_TENDER1_RES) Then GoTo BEFORE_EXIT
    If Not SASDAddVar(gSaSc, sIn, "TENDER2_RES", f101_data.GET_TENDER2_RES) Then GoTo BEFORE_EXIT
    If Not SASDAddVar(gSaSc, sIn, "TENDER3_RES", f101_data.GET_TENDER3_RES) Then GoTo BEFORE_EXIT
    If Not SASDAddVar(gSaSc, sIn, "TENDER4_RES", f101_data.GET_TENDER4_RES) Then GoTo BEFORE_EXIT
    If Not SASDAddVar(gSaSc, sIn, "TENDER5_RES", f101_data.GET_TENDER5_RES) Then GoTo BEFORE_EXIT
    If Not SASDAddVar(gSaSc, sIn, "TENDER6_RES", f101_data.GET_TENDER6_RES) Then GoTo BEFORE_EXIT
    If Not SASDAddVar(gSaSc, sIn, "TENDER7_RES", f101_data.GET_TENDER7_RES) Then GoTo BEFORE_EXIT
    If Not SASDAddVar(gSaSc, sIn, "EXAMINE1_NAME", f101_data.GET_EXAMINE1_NAME) Then GoTo BEFORE_EXIT
    If Not SASDAddVar(gSaSc, sIn, "EXAMINE1_POS", f101_data.GET_EXAMINE1_POS) Then GoTo BEFORE_EXIT
    If Not SASDAddVar(gSaSc, sIn, "EXAMINE1_RES", f101_data.GET_EXAMINE1_RES) Then GoTo BEFORE_EXIT
    If Not SASDAddVar(gSaSc, sIn, "EXAMINE2_NAME", f101_data.GET_EXAMINE2_NAME) Then GoTo BEFORE_EXIT
    If Not SASDAddVar(gSaSc, sIn, "EXAMINE2_POS", f101_data.GET_EXAMINE2_POS) Then GoTo BEFORE_EXIT
    If Not SASDAddVar(gSaSc, sIn, "EXAMINE2_RES", f101_data.GET_EXAMINE2_RES) Then GoTo BEFORE_EXIT
    If Not SASDAddVar(gSaSc, sIn, "EXAMINE3_NAME", f101_data.GET_EXAMINE3_NAME) Then GoTo BEFORE_EXIT
    If Not SASDAddVar(gSaSc, sIn, "EXAMINE3_POS", f101_data.GET_EXAMINE3_POS) Then GoTo BEFORE_EXIT
    If Not SASDAddVar(gSaSc, sIn, "EXAMINE3_RES", f101_data.GET_EXAMINE3_RES) Then GoTo BEFORE_EXIT
    If Not SASDAddVar(gSaSc, sIn, "EXAMINE4_NAME", f101_data.GET_EXAMINE4_NAME) Then GoTo BEFORE_EXIT
    If Not SASDAddVar(gSaSc, sIn, "EXAMINE4_POS", f101_data.GET_EXAMINE4_POS) Then GoTo BEFORE_EXIT
    If Not SASDAddVar(gSaSc, sIn, "EXAMINE4_RES", f101_data.GET_EXAMINE4_RES) Then GoTo BEFORE_EXIT
    If Not SASDAddVar(gSaSc, sIn, "EXAMINE5_NAME", f101_data.GET_EXAMINE5_NAME) Then GoTo BEFORE_EXIT
    If Not SASDAddVar(gSaSc, sIn, "EXAMINE5_POS", f101_data.GET_EXAMINE5_POS) Then GoTo BEFORE_EXIT
    If Not SASDAddVar(gSaSc, sIn, "EXAMINE5_RES", f101_data.GET_EXAMINE5_RES) Then GoTo BEFORE_EXIT
    If Not SASDAddVar(gSaSc, sIn, "ASSESS1_NAME", f101_data.GET_ASSESS1_NAME) Then GoTo BEFORE_EXIT
    If Not SASDAddVar(gSaSc, sIn, "ASSESS1_POS", f101_data.GET_ASSESS1_POS) Then GoTo BEFORE_EXIT
    If Not SASDAddVar(gSaSc, sIn, "ASSESS2_NAME", f101_data.GET_ASSESS2_NAME) Then GoTo BEFORE_EXIT
    If Not SASDAddVar(gSaSc, sIn, "ASSESS2_POS", f101_data.GET_ASSESS2_POS) Then GoTo BEFORE_EXIT
    If Not SASDAddVar(gSaSc, sIn, "ASSESS3_NAME", f101_data.GET_ASSESS3_NAME) Then GoTo BEFORE_EXIT
    If Not SASDAddVar(gSaSc, sIn, "ASSESS3_POS", f101_data.GET_ASSESS3_POS) Then GoTo BEFORE_EXIT
    If Not SASDAddVar(gSaSc, sIn, "RECEIVE_CASE1_NAME", f101_data.GET_RECEIVE_CASE1_NAME) Then GoTo BEFORE_EXIT
    If Not SASDAddVar(gSaSc, sIn, "RECEIVE_CASE1_POS", f101_data.GET_RECEIVE_CASE1_POS) Then GoTo BEFORE_EXIT
    If Not SASDAddVar(gSaSc, sIn, "RECEIVE_CASE2_NAME", f101_data.GET_RECEIVE_CASE2_NAME) Then GoTo BEFORE_EXIT
    If Not SASDAddVar(gSaSc, sIn, "RECEIVE_CASE2_POS", f101_data.GET_RECEIVE_CASE2_POS) Then GoTo BEFORE_EXIT
    If Not SASDAddVar(gSaSc, sIn, "COMMITTEE1_NAME", f101_data.GET_COMMITTEE1_NAME) Then GoTo BEFORE_EXIT
    If Not SASDAddVar(gSaSc, sIn, "COMMITTEE1_POS", f101_data.GET_COMMITTEE1_POS) Then GoTo BEFORE_EXIT
    If Not SASDAddVar(gSaSc, sIn, "COMMITTEE2_NAME", f101_data.GET_COMMITTEE2_NAME) Then GoTo BEFORE_EXIT
    If Not SASDAddVar(gSaSc, sIn, "COMMITTEE2_POS", f101_data.GET_COMMITTEE2_POS) Then GoTo BEFORE_EXIT
    If Not SASDAddVar(gSaSc, sIn, "COMMITTEE3_NAME", f101_data.GET_COMMITTEE3_NAME) Then GoTo BEFORE_EXIT
    If Not SASDAddVar(gSaSc, sIn, "COMMITTEE3_POS", f101_data.GET_COMMITTEE3_POS) Then GoTo BEFORE_EXIT
    If Not SASDAddVar(gSaSc, sIn, "REMARK1", f101_data.GET_REMARK1) Then GoTo BEFORE_EXIT
    If Not SASDAddVar(gSaSc, sIn, "REMARK2", f101_data.GET_REMARK2) Then GoTo BEFORE_EXIT
    If Not SASDAddVar(gSaSc, sIn, "REMARK3", f101_data.GET_REMARK3) Then GoTo BEFORE_EXIT
    If Not SASDAddVar(gSaSc, sIn, "REMARK4", f101_data.GET_REMARK4) Then GoTo BEFORE_EXIT
    If Not SASDAddVar(gSaSc, sIn, "REMARK5", f101_data.GET_REMARK5) Then GoTo BEFORE_EXIT
    If Not SASDAddVar(gSaSc, sIn, "PROPOSE_NAME", f101_data.GET_PROPOSE_NAME) Then GoTo BEFORE_EXIT
    If Not SASDAddVar(gSaSc, sIn, "PROPOSE_POS", f101_data.GET_PROPOSE_POS) Then GoTo BEFORE_EXIT
    If Not SASDAddVar(gSaSc, sIn, "PROPOSE_DATE", f101_data.GET_PROPOSE_DATE) Then GoTo BEFORE_EXIT
    If Not SASDAddVar(gSaSc, sIn, "CONTROL_BUDGET_NAME", f101_data.GET_CONTROL_BUDGET_NAME) Then GoTo BEFORE_EXIT
    If Not SASDAddVar(gSaSc, sIn, "CONTROL_BUDGET_POS", f101_data.GET_CONTROL_BUDGET_POS) Then GoTo BEFORE_EXIT
    If Not SASDAddVar(gSaSc, sIn, "CONTROL_BUDGET_DATE", f101_data.GET_CONTROL_BUDGET_DATE) Then GoTo BEFORE_EXIT
    If Not SASDAddVar(gSaSc, sIn, "AUDIT_NAME", f101_data.GET_AUDIT_NAME) Then GoTo BEFORE_EXIT
    If Not SASDAddVar(gSaSc, sIn, "AUDIT_POS", f101_data.GET_AUDIT_POS) Then GoTo BEFORE_EXIT
    If Not SASDAddVar(gSaSc, sIn, "AUDIT_DATE", f101_data.GET_AUDIT_DATE) Then GoTo BEFORE_EXIT
    If Not SASDAddVar(gSaSc, sIn, "APPROVE_NAME", f101_data.GET_APPROVE_NAME) Then GoTo BEFORE_EXIT
    If Not SASDAddVar(gSaSc, sIn, "APPROVE_POS", f101_data.GET_APPROVE_POS) Then GoTo BEFORE_EXIT
    If Not SASDAddVar(gSaSc, sIn, "APPROVE_DATE", f101_data.GET_APPROVE_DATE) Then GoTo BEFORE_EXIT
    
    If Not SASDAddVar(gSaSc, sIn, "REQ_BG_STEP", f101_data.GET_REQ_BG_STEP) Then GoTo BEFORE_EXIT

    If f101_data.GET_PART_TYPE = gAppType.App_Part_Type_E Then
        If Not SASDAddVar(gSaSc, sIn, "E_REC_COUNT", f101_data.GET_E_REC_COUNT) Then GoTo BEFORE_EXIT
        If Not SASDAddVar(gSaSc, sIn, "E_F101_ORDER_NO", f101_data.GET_E_F101_ORDER_NO) Then GoTo BEFORE_EXIT
        If Not SASDAddVar(gSaSc, sIn, "E_ORDER_DETAIL", f101_data.GET_E_ORDER_DETAIL) Then GoTo BEFORE_EXIT
        If Not SASDAddVar(gSaSc, sIn, "E_EQ_TYPE_CODE", f101_data.GET_E_EQ_TYPE_CODE) Then GoTo BEFORE_EXIT
        If Not SASDAddVar(gSaSc, sIn, "E_EQ_TYPE_NAME", f101_data.GET_E_EQ_TYPE_NAME) Then GoTo BEFORE_EXIT
        If Not SASDAddVar(gSaSc, sIn, "E_UNIT_ID", f101_data.GET_E_UNIT_ID) Then GoTo BEFORE_EXIT
        If Not SASDAddVar(gSaSc, sIn, "E_QUANTITY", f101_data.GET_E_QUANTITY) Then GoTo BEFORE_EXIT
        If Not SASDAddVar(gSaSc, sIn, "E_LAST_PRICE_DATE", f101_data.GET_E_LAST_PRICE_DATE) Then GoTo BEFORE_EXIT
        If Not SASDAddVar(gSaSc, sIn, "E_LAST_PRICE", f101_data.GET_E_LAST_PRICE) Then GoTo BEFORE_EXIT
        If Not SASDAddVar(gSaSc, sIn, "E_QUOTATION_PRICE", f101_data.GET_E_QUOTATION_PRICE) Then GoTo BEFORE_EXIT
    ElseIf f101_data.GET_PART_TYPE = gAppType.App_Part_Type_P Then
        If Not SASDAddVar(gSaSc, sIn, "P_REC_COUNT", f101_data.GET_P_REC_COUNT) Then GoTo BEFORE_EXIT
        If Not SASDAddVar(gSaSc, sIn, "P_F101_ORDER_NO", f101_data.GET_P_F101_ORDER_NO) Then GoTo BEFORE_EXIT
        If Not SASDAddVar(gSaSc, sIn, "P_ORDER_DETAIL", f101_data.GET_P_ORDER_DETAIL) Then GoTo BEFORE_EXIT
        If Not SASDAddVar(gSaSc, sIn, "P_ASSET_OFF_EQ_ID", f101_data.GET_P_ASSET_OFF_EQ_ID) Then GoTo BEFORE_EXIT
        If Not SASDAddVar(gSaSc, sIn, "P_ASSET_OFF_EQ_NAME", f101_data.GET_P_ASSET_OFF_EQ_NAME) Then GoTo BEFORE_EXIT
        If Not SASDAddVar(gSaSc, sIn, "P_UNIT_ID", f101_data.GET_P_UNIT_ID) Then GoTo BEFORE_EXIT
        If Not SASDAddVar(gSaSc, sIn, "P_QUANTITY", f101_data.GET_P_QUANTITY) Then GoTo BEFORE_EXIT
        If Not SASDAddVar(gSaSc, sIn, "P_LAST_PRICE_DATE", f101_data.GET_P_LAST_PRICE_DATE) Then GoTo BEFORE_EXIT
        If Not SASDAddVar(gSaSc, sIn, "P_LAST_PRICE", f101_data.GET_P_LAST_PRICE) Then GoTo BEFORE_EXIT
        If Not SASDAddVar(gSaSc, sIn, "P_QUOTATION_PRICE", f101_data.GET_P_QUOTATION_PRICE) Then GoTo BEFORE_EXIT
    ElseIf f101_data.GET_PART_TYPE = gAppType.App_Part_Type_S Then
        If Not SASDAddVar(gSaSc, sIn, "S_REC_COUNT", f101_data.GET_S_REC_COUNT) Then GoTo BEFORE_EXIT
        If Not SASDAddVar(gSaSc, sIn, "S_F101_ORDER_NO", f101_data.GET_S_F101_ORDER_NO) Then GoTo BEFORE_EXIT
        If Not SASDAddVar(gSaSc, sIn, "S_QUANTITY", f101_data.GET_S_QUANTITY) Then GoTo BEFORE_EXIT
        If Not SASDAddVar(gSaSc, sIn, "S_UNIT", f101_data.GET_S_UNIT) Then GoTo BEFORE_EXIT
        If Not SASDAddVar(gSaSc, sIn, "S_SERVICE_DESC", f101_data.GET_S_SERVICE_DESC) Then GoTo BEFORE_EXIT
        If Not SASDAddVar(gSaSc, sIn, "S_LAST_PRICE_DATE", f101_data.GET_S_LAST_PRICE_DATE) Then GoTo BEFORE_EXIT
        If Not SASDAddVar(gSaSc, sIn, "S_QUOTATION_PRICE", f101_data.GET_S_QUOTATION_PRICE) Then GoTo BEFORE_EXIT
        If Not SASDAddVar(gSaSc, sIn, "S_TOT_QUOTATION_PRICE", f101_data.GET_S_TOT_QUOTATION_PRICE) Then GoTo BEFORE_EXIT
        If Not SASDAddVar(gSaSc, sIn, "S_F101_S_ID", f101_data.GET_S_F101_S_ID) Then GoTo BEFORE_EXIT
        If Not SASDAddVar(gSaSc, sIn, "S_LAST_PRICE", f101_data.GET_S_LAST_PRICE) Then GoTo BEFORE_EXIT
        If Not SASDAddVar(gSaSc, sIn, "S_REMARK", f101_data.GET_S_REMARK) Then GoTo BEFORE_EXIT
        If f101_data.GET_SERVICE_TYPE = "R" Then
            If Not SASDAddVar(gSaSc, sIn, "F409_ID", f101_data.GET_S_F409_ID) Then GoTo BEFORE_EXIT
            If Not SASDAddVar(gSaSc, sIn, "F409_D_ID", f101_data.GET_F409_D_ID) Then GoTo BEFORE_EXIT
            If Not SASDAddVar(gSaSc, sIn, "S_F409_D_ID", f101_data.GET_S_F409_D_ID) Then GoTo BEFORE_EXIT
            If Not SASDAddVar(gSaSc, sIn, "OFF_EQ_ID", f101_data.GET_S_OFF_EQ_ID) Then GoTo BEFORE_EXIT
        End If
    End If
    
    If Not SASDAddVar(gSaSc, sIn, "F_REC_COUNT", f101_data.GET_F_REC_COUNT) Then GoTo BEFORE_EXIT
    If Not SASDAddVar(gSaSc, sIn, "F20_ID", f101_data.GET_F20_ID) Then GoTo BEFORE_EXIT
    
    AddVarForInsUpd = True
    
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddVarForInsUpd")
   Err.Raise gErrhandler.LastErrNo, "AddVarForInsUpd", gErrhandler.LastErrMsg
End Function

Public Sub SetNameDetail(ByVal partType As String, nameDetail() As String)
On Error GoTo ErrHandle

   Dim partName As String
   If partType <> gAppType.App_Part_Type_S Then
      If partType = gAppType.App_Part_Type_E Then
         partName = "E_"
         ReDim nameDetail(GET_F101_E.COL_COUNT) As String
         nameDetail(GET_F101_E.COL_F101_D_ID) = "E_F101_D_ID"
         nameDetail(GET_F101_E.COL_EQ_TYPE_CODE) = "E_EQ_TYPE_CODE"
         nameDetail(GET_F101_E.COL_EQ_TYPE_NAME) = "E_EQ_TYPE_NAME"
      ElseIf partType = gAppType.App_Part_Type_P Then
         partName = "P_"
         ReDim nameDetail(GET_F101_P.COL_COUNT) As String
         nameDetail(GET_F101_P.COL_F101_P_ID) = "P_F101_P_ID"
         nameDetail(GET_F101_P.COL_OFF_EQ_TYPE_CODE) = "P_OFF_EQ_TYPE_CODE"
         nameDetail(GET_F101_P.COL_OFF_EQ_TYPE_NAME) = "P_OFF_EQ_TYPE_NAME"
         nameDetail(GET_F101_P.COL_ASSET_OFF_EQ_ID) = "P_ASSET_OFF_EQ_ID"
         nameDetail(GET_F101_P.COL_ASSET_OFF_EQ_CODE) = "P_ASSET_OFF_EQ_CODE"
         nameDetail(GET_F101_P.COL_ASSET_OFF_EQ_NAME) = "P_ASSET_OFF_EQ_NAME"
      End If
       
      nameDetail(GET_F101.COL_F101_ORDER_NO) = partName & "F101_ORDER_NO"
      nameDetail(GET_F101.COL_ORDER_DETAIL) = partName & "ORDER_DETAIL"
      nameDetail(GET_F101.COL_UNIT_ID) = partName & "UNIT_ID"
      nameDetail(GET_F101.COL_UNIT_CODE) = partName & "UNIT_CODE"
      nameDetail(GET_F101.COL_UNIT_NAME) = partName & "UNIT_NAME"
      nameDetail(GET_F101.COL_QUANTITY) = partName & "QUANTITY"
      nameDetail(GET_F101.COL_LAST_PRICE_DATE) = partName & "LAST_PRICE_DATE"
      nameDetail(GET_F101.COL_LAST_PRICE) = partName & "LAST_PRICE"
      nameDetail(GET_F101.COL_LAST_PRICE_NOVAT) = partName & "LAST_PRICE_NOVAT"
      nameDetail(GET_F101.COL_QUOTATION_PRICE) = partName & "QUOTATION_PRICE"
      nameDetail(GET_F101.COL_TOT_QUOTATION_PRICE) = partName & "TOT_QUOTATION_PRICE"
      
   ElseIf partType = gAppType.App_Part_Type_S Then
      partName = "S_"
      ReDim nameDetail(GET_F101_S.COL_COUNT) As String
      nameDetail(GET_F101_S.COL_F101_S_ID) = partName & "F101_S_ID"
      nameDetail(GET_F101_S.COL_F409_ID) = partName & "F409_ID"
      nameDetail(GET_F101_S.COL_F409_NO) = partName & "F409_NO"
      nameDetail(GET_F101_S.COL_F409_D_ID) = partName & "F409_D_ID"
      nameDetail(GET_F101_S.COL_OFF_EQ_ID) = partName & "OFF_EQ_ID"
      nameDetail(GET_F101_S.COL_OFF_EQ_NO) = partName & "OFF_EQ_NO"
      nameDetail(GET_F101_S.COL_SERVICE_DESC) = partName & "SERVICE_DESC"
      nameDetail(GET_F101_S.COL_F101_ORDER_NO) = partName & "F101_ORDER_NO"
      nameDetail(GET_F101_S.COL_UNIT) = partName & "UNIT"
      nameDetail(GET_F101_S.COL_QUANTITY) = partName & "QUANTITY"
      nameDetail(GET_F101_S.COL_LAST_PRICE_DATE) = partName & "LAST_PRICE_DATE"
      nameDetail(GET_F101_S.COL_LAST_PRICE) = partName & "LAST_PRICE"
      nameDetail(GET_F101_S.COL_LAST_PRICE_NOVAT) = partName & "LAST_PRICE_NOVAT"
      nameDetail(GET_F101_S.COL_QUOTATION_PRICE) = partName & "QUOTATION_PRICE"
      nameDetail(GET_F101_S.COL_TOT_QUOTATION_PRICE) = partName & "TOT_QUOTATION_PRICE"
      nameDetail(GET_F101_S.COL_REMARK) = partName & "REMARK"
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetNameDetail")
   Err.Raise gErrhandler.LastErrNo, "SetNameDetail", gErrhandler.LastErrMsg
End Sub

Public Function RepEMSFB02(f101_data As clsF101_DTO) As Boolean
On Error GoTo ErrHandle

   RepEMSFB02 = False

   If f101_data Is Nothing Then GoTo BEFORE_EXIT

   Dim sIn As Long
   Dim sOut As Long
   Dim retCode As Long
   Dim retMsg As String

   Dim i As Integer
   Dim j As Integer
   Dim rowCount As Integer
   Dim colCount As Integer
   
   Dim pdata() As String
   Dim cArray As CgrdArray
   Dim cArray_Acc As CgrdArray
   Dim clsPipe As clsPipeData
   Dim clsPipeAcc As clsPipeData
   
   serviceName = "E11_RepEMSFB02"

   sIn = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, sIn) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "F101_ID", f101_data.GET_F101_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "PART_TYPE", gCurrAppPartType) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, serviceName, sIn, sOut) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, sOut, retCode, retMsg, True) Then GoTo BEFORE_EXIT

   f101_data.SET_F101_NO = SASDGetValue(gSaSc, sOut, "F101_NO")
   f101_data.SET_INFORM = SASDGetValue(gSaSc, sOut, "INFORM")
   f101_data.SET_SUBJECT = SASDGetValue(gSaSc, sOut, "SUBJECT")
   f101_data.SET_REASON = SASDGetValue(gSaSc, sOut, "REASON")
   f101_data.SET_PROCURE_METHOD = SASDGetValue(gSaSc, sOut, "PROCURE_METHOD")
   f101_data.SET_PROCURE_METHOD_DESC = SASDGetValue(gSaSc, sOut, "PROCURE_METHOD_DESC")
   f101_data.SET_PROCURE_REASON = SASDGetValue(gSaSc, sOut, "PROCURE_REASON")
   f101_data.SET_EXPECT_PRICE = SASDGetValue(gSaSc, sOut, "EXPECT_PRICE")
   f101_data.SET_EXPECT_DATE = SASDGetValue(gSaSc, sOut, "EXPECT_DATE")
   f101_data.SET_EXPECT_DATE_FR = SASDGetValue(gSaSc, sOut, "EXPECT_DATE_FR")
   f101_data.SET_EXPECT_DATE_TO = SASDGetValue(gSaSc, sOut, "EXPECT_DATE_TO")
   f101_data.SET_EXPECT_DATE_TYPE = SASDGetValue(gSaSc, sOut, "EXPECT_DATE_DESC")
   f101_data.SET_VAT_TYPE = SASDGetValue(gSaSc, sOut, "VAT_TYPE")
   f101_data.SET_VAT_RATE = SASDGetValue(gSaSc, sOut, "VAT_RATE")
   f101_data.SET_VAT_AMT = SASDGetValue(gSaSc, sOut, "VAT_AMT")
   f101_data.SET_TOT_AMT_NOVAT = SASDGetValue(gSaSc, sOut, "TOT_AMT_NOVAT")
   f101_data.SET_RESERVE_STATUS = SASDGetValue(gSaSc, sOut, "RESERVE_STATUS")
   f101_data.SET_TOT_LIST = SASDGetValue(gSaSc, sOut, "TOT_LIST")
   f101_data.SET_TOT_AMOUNT = SASDGetValue(gSaSc, sOut, "TOT_AMOUNT")
   
   f101_data.SET_TENDER1_NAME = SASDGetValue(gSaSc, sOut, "TENDER1_NAME")
   f101_data.SET_TENDER2_NAME = SASDGetValue(gSaSc, sOut, "TENDER2_NAME")
   f101_data.SET_TENDER3_NAME = SASDGetValue(gSaSc, sOut, "TENDER3_NAME")
   f101_data.SET_TENDER4_NAME = SASDGetValue(gSaSc, sOut, "TENDER4_NAME")
   f101_data.SET_TENDER5_NAME = SASDGetValue(gSaSc, sOut, "TENDER5_NAME")
   f101_data.SET_TENDER6_NAME = SASDGetValue(gSaSc, sOut, "TENDER6_NAME")
   f101_data.SET_TENDER7_NAME = SASDGetValue(gSaSc, sOut, "TENDER7_NAME")
   f101_data.SET_TENDER1_POS = SASDGetValue(gSaSc, sOut, "TENDER1_POS")
   f101_data.SET_TENDER2_POS = SASDGetValue(gSaSc, sOut, "TENDER2_POS")
   f101_data.SET_TENDER3_POS = SASDGetValue(gSaSc, sOut, "TENDER3_POS")
   f101_data.SET_TENDER4_POS = SASDGetValue(gSaSc, sOut, "TENDER4_POS")
   f101_data.SET_TENDER5_POS = SASDGetValue(gSaSc, sOut, "TENDER5_POS")
   f101_data.SET_TENDER6_POS = SASDGetValue(gSaSc, sOut, "TENDER6_POS")
   f101_data.SET_TENDER7_POS = SASDGetValue(gSaSc, sOut, "TENDER7_POS")
   f101_data.SET_TENDER1_RES = SASDGetValue(gSaSc, sOut, "TENDER1_RES")
   f101_data.SET_TENDER2_RES = SASDGetValue(gSaSc, sOut, "TENDER2_RES")
   f101_data.SET_TENDER3_RES = SASDGetValue(gSaSc, sOut, "TENDER3_RES")
   f101_data.SET_TENDER4_RES = SASDGetValue(gSaSc, sOut, "TENDER4_RES")
   f101_data.SET_TENDER5_RES = SASDGetValue(gSaSc, sOut, "TENDER5_RES")
   f101_data.SET_TENDER6_RES = SASDGetValue(gSaSc, sOut, "TENDER6_RES")
   f101_data.SET_TENDER7_RES = SASDGetValue(gSaSc, sOut, "TENDER7_RES")
   
   f101_data.SET_EXAMINE1_NAME = SASDGetValue(gSaSc, sOut, "EXAMINE1_NAME")
   f101_data.SET_EXAMINE2_NAME = SASDGetValue(gSaSc, sOut, "EXAMINE2_NAME")
   f101_data.SET_EXAMINE3_NAME = SASDGetValue(gSaSc, sOut, "EXAMINE3_NAME")
   f101_data.SET_EXAMINE4_NAME = SASDGetValue(gSaSc, sOut, "EXAMINE4_NAME")
   f101_data.SET_EXAMINE5_NAME = SASDGetValue(gSaSc, sOut, "EXAMINE5_NAME")
   f101_data.SET_EXAMINE1_POS = SASDGetValue(gSaSc, sOut, "EXAMINE1_POS")
   f101_data.SET_EXAMINE2_POS = SASDGetValue(gSaSc, sOut, "EXAMINE2_POS")
   f101_data.SET_EXAMINE3_POS = SASDGetValue(gSaSc, sOut, "EXAMINE3_POS")
   f101_data.SET_EXAMINE4_POS = SASDGetValue(gSaSc, sOut, "EXAMINE4_POS")
   f101_data.SET_EXAMINE5_POS = SASDGetValue(gSaSc, sOut, "EXAMINE5_POS")
   f101_data.SET_EXAMINE1_RES = SASDGetValue(gSaSc, sOut, "EXAMINE1_RES")
   f101_data.SET_EXAMINE2_RES = SASDGetValue(gSaSc, sOut, "EXAMINE2_RES")
   f101_data.SET_EXAMINE3_RES = SASDGetValue(gSaSc, sOut, "EXAMINE3_RES")
   f101_data.SET_EXAMINE4_RES = SASDGetValue(gSaSc, sOut, "EXAMINE4_RES")
   f101_data.SET_EXAMINE5_RES = SASDGetValue(gSaSc, sOut, "EXAMINE5_RES")
   
   f101_data.SET_ASSESS1_NAME = SASDGetValue(gSaSc, sOut, "ASSESS1_NAME")
   f101_data.SET_ASSESS2_NAME = SASDGetValue(gSaSc, sOut, "ASSESS2_NAME")
   f101_data.SET_ASSESS3_NAME = SASDGetValue(gSaSc, sOut, "ASSESS3_NAME")
   f101_data.SET_ASSESS1_POS = SASDGetValue(gSaSc, sOut, "ASSESS1_POS")
   f101_data.SET_ASSESS2_POS = SASDGetValue(gSaSc, sOut, "ASSESS2_POS")
   f101_data.SET_ASSESS3_POS = SASDGetValue(gSaSc, sOut, "ASSESS3_POS")
   
   f101_data.SET_RECEIVE_CASE1_NAME = SASDGetValue(gSaSc, sOut, "RECEIVE_CASE1_NAME")
   f101_data.SET_RECEIVE_CASE2_NAME = SASDGetValue(gSaSc, sOut, "RECEIVE_CASE2_NAME")
   f101_data.SET_RECEIVE_CASE1_POS = SASDGetValue(gSaSc, sOut, "RECEIVE_CASE1_POS")
   f101_data.SET_RECEIVE_CASE2_POS = SASDGetValue(gSaSc, sOut, "RECEIVE_CASE2_POS")
   f101_data.SET_COMMITTEE1_NAME = SASDGetValue(gSaSc, sOut, "COMMITTEE1_NAME")
   f101_data.SET_COMMITTEE1_POS = SASDGetValue(gSaSc, sOut, "COMMITTEE1_POS")
   f101_data.SET_COMMITTEE2_NAME = SASDGetValue(gSaSc, sOut, "COMMITTEE2_NAME")
   f101_data.SET_COMMITTEE2_POS = SASDGetValue(gSaSc, sOut, "COMMITTEE2_POS")
   f101_data.SET_COMMITTEE3_NAME = SASDGetValue(gSaSc, sOut, "COMMITTEE3_NAME")
   f101_data.SET_COMMITTEE3_POS = SASDGetValue(gSaSc, sOut, "COMMITTEE3_POS")
   
   f101_data.SET_REMARK1 = SASDGetValue(gSaSc, sOut, "REMARK1")
   f101_data.SET_REMARK2 = SASDGetValue(gSaSc, sOut, "REMARK2")
   f101_data.SET_REMARK3 = SASDGetValue(gSaSc, sOut, "REMARK3")
   f101_data.SET_REMARK4 = SASDGetValue(gSaSc, sOut, "REMARK4")
   f101_data.SET_REMARK5 = SASDGetValue(gSaSc, sOut, "REMARK5")
   
   f101_data.SET_PROPOSE_NAME = SASDGetValue(gSaSc, sOut, "PROPOSE_NAME")
   f101_data.SET_PROPOSE_POS = SASDGetValue(gSaSc, sOut, "PROPOSE_POS")
   f101_data.SET_PROPOSE_DATE = SASDGetValue(gSaSc, sOut, "PROPOSE_DATE")
   f101_data.SET_CONTROL_BUDGET_NAME = SASDGetValue(gSaSc, sOut, "CONTROL_BUDGET_NAME")
   f101_data.SET_CONTROL_BUDGET_POS = SASDGetValue(gSaSc, sOut, "CONTROL_BUDGET_POS")
   f101_data.SET_CONTROL_BUDGET_DATE = SASDGetValue(gSaSc, sOut, "CONTROL_BUDGET_DATE")
   f101_data.SET_AUDIT_NAME = SASDGetValue(gSaSc, sOut, "AUDIT_NAME")
   f101_data.SET_AUDIT_POS = SASDGetValue(gSaSc, sOut, "AUDIT_POS")
   f101_data.SET_AUDIT_DATE = SASDGetValue(gSaSc, sOut, "AUDIT_DATE")
   f101_data.SET_APPROVE_NAME = SASDGetValue(gSaSc, sOut, "APPROVE_NAME")
   f101_data.SET_APPROVE_POS = SASDGetValue(gSaSc, sOut, "APPROVE_POS")
   f101_data.SET_APPROVE_DATE = SASDGetValue(gSaSc, sOut, "APPROVE_DATE")
   
   rowCount = val(gSaSc.SASDGetValue(sOut, "D_REC_COUNT"))
   colCount = val(gSaSc.SASDGetValue(sOut, "D_COL_COUNT"))
   
   If Not gCurrAppPartType = PART_TYPE_S Then
      If Not CheckColumnEqual(colCount, REPEMSFB02_DETAIL.COL_COUNT - 1) Then GoTo BEFORE_EXIT
   Else
      If Not CheckColumnEqual(colCount, REPEMSFB02_DETAIL.COL_COUNT) Then GoTo BEFORE_EXIT
   End If
   
   f101_data.SET_ROW_COUNT = rowCount

   Set clsPipe = New clsPipeData
   If rowCount > 0 Then
   
      If Not clsPipe.init(gSaSc, ColumnPipe, rowCount, REPEMSFB02_DETAIL.COL_COUNT, sOut) Then
         GoTo BEFORE_EXIT
      End If
         
      Call clsPipe.SetValue(REPEMSFB02_DETAIL.COL_F101_ORDER_NO, "F101_ORDER_NO")
      Call clsPipe.SetValue(REPEMSFB02_DETAIL.COL_QUANTITY, "QUANTITY")
      Call clsPipe.SetValue(REPEMSFB02_DETAIL.COL_UNIT_NAME, "UNIT_NAME")
      Call clsPipe.SetValue(REPEMSFB02_DETAIL.COL_ORDER_DETAIL, "ORDER_DETAIL")
      Call clsPipe.SetValue(REPEMSFB02_DETAIL.COL_LAST_PRICE_DATE, "LAST_PRICE_DATE")
      Call clsPipe.SetValue(REPEMSFB02_DETAIL.COL_LAST_PRICE, "LAST_PRICE")
      Call clsPipe.SetValue(REPEMSFB02_DETAIL.COL_QUOTATION_PRICE, "QUOTATION_PRICE")
      Call clsPipe.SetValue(REPEMSFB02_DETAIL.COL_TOTAL_QUOTATION_PRICE, "TOT_QUOTATION_PRICE")
      Call clsPipe.SetValue(REPEMSFB02_DETAIL.COL_REMARK_S, "REMARK_S")
      
      Set cArray = New CgrdArray
      Call cArray.init(REPEMSFB02_DETAIL.COL_COUNT)
      ReDim pdata(REPEMSFB02_DETAIL.COL_COUNT) As String
      For i = 0 To rowCount - 1
         For j = 0 To REPEMSFB02_DETAIL.COL_COUNT - 1
            pdata(j) = clsPipe.GetValue(j)
         Next
                                            
         If Not cArray.Add(pdata) Then
            GoTo BEFORE_EXIT
         End If
      Next
         
      f101_data.SET_CARRAY = cArray
   End If
    
   rowCount = val(gSaSc.SASDGetValue(sOut, "C_REC_COUNT"))
   colCount = val(gSaSc.SASDGetValue(sOut, "C_COL_COUNT"))
   
   If Not CheckColumnEqual(colCount, REPEMSFB02_ACC.COL_COUNT) Then GoTo BEFORE_EXIT
   
   Set clsPipeAcc = New clsPipeData
   If rowCount > 0 Then
   
      If Not clsPipeAcc.init(gSaSc, ColumnPipe, rowCount, colCount, sOut) Then
         GoTo BEFORE_EXIT
      End If
      
      Call clsPipeAcc.SetValue(REPEMSFB02_ACC.COL_PLAN_CODE, "PLAN_CODE")
      Call clsPipeAcc.SetValue(REPEMSFB02_ACC.COL_PROJECT_CODE, "PROJECT_CODE")
      Call clsPipeAcc.SetValue(REPEMSFB02_ACC.COL_FUND_CODE, "FUND_CODE")
      Call clsPipeAcc.SetValue(REPEMSFB02_ACC.COL_MONEY_CODE, "MONEY_CODE")
      Call clsPipeAcc.SetValue(REPEMSFB02_ACC.COL_ACC_NAME, "ACC_NAME")
      Call clsPipeAcc.SetValue(REPEMSFB02_ACC.COL_RESERVE_AMT, "RESERVE_AMT")
      
      Set cArray_Acc = New CgrdArray
      Call cArray_Acc.init(colCount)
      ReDim pdata(colCount) As String
      For i = 0 To rowCount - 1
         For j = 0 To colCount - 1
            pdata(j) = clsPipeAcc.GetValue(j)
         Next
                                            
         If Not cArray_Acc.Add(pdata) Then
            GoTo BEFORE_EXIT
         End If
      Next
      
      f101_data.SET_CARRAY_ACC = cArray_Acc
   End If
   
   RepEMSFB02 = True
       
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Call gErrhandler.LogError(MODULE_NAME, "RepEMSFB02")
   Err.Raise gErrhandler.LastErrNo, "RepEMSFB02", gErrhandler.LastErrMsg
End Function

Public Function RepEMSFB03(f101_data As clsF101_DTO) As Boolean
On Error GoTo ErrHandle

   RepEMSFB03 = False

   If f101_data Is Nothing Then GoTo BEFORE_EXIT

   Dim sIn As Long
   Dim sOut As Long
   Dim retCode As Long
   Dim retMsg As String

   Dim i As Integer
   Dim j As Integer
   Dim rowCount As Integer
   Dim colCount As Integer
   
   Dim pdata() As String
   Dim cArray As CgrdArray
   Dim clsPipe As clsPipeData
   
   serviceName = "E11_RepEMSFB03"

   sIn = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, sIn) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "F101_ID", f101_data.GET_F101_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "PART_TYPE", gCurrAppPartType) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, serviceName, sIn, sOut) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, sOut, retCode, retMsg, True) Then GoTo BEFORE_EXIT

   rowCount = val(gSaSc.SASDGetValue(sOut, "RECORD_COUNT"))
   colCount = val(gSaSc.SASDGetValue(sOut, "COL_COUNT"))
   
   If Not CheckColumnEqual(colCount, REPEMSFB03_DETAIL.COL_COUNT) Then GoTo BEFORE_EXIT
   
   Set clsPipe = New clsPipeData
   If rowCount > 0 Then
   
      If Not clsPipe.init(gSaSc, ColumnPipe, rowCount, colCount, sOut) Then
         GoTo BEFORE_EXIT
      End If
      
      Call clsPipe.SetValue(REPEMSFB03_DETAIL.COL_F101_ORDER_NO, "F101_ORDER_NO")
      Call clsPipe.SetValue(REPEMSFB03_DETAIL.COL_QUANTITY, "QUANTITY")
      Call clsPipe.SetValue(REPEMSFB03_DETAIL.COL_UNIT_NAME, "UNIT_NAME")
      Call clsPipe.SetValue(REPEMSFB03_DETAIL.COL_ORDER_DETAIL, "ORDER_DETAIL")
      Call clsPipe.SetValue(REPEMSFB03_DETAIL.COL_QUOTATION_PRICE, "QUOTATION_PRICE")
      Call clsPipe.SetValue(REPEMSFB03_DETAIL.COL_TOTAL_QUOTATION_PRICE, "TOT_QUOTATION_PRICE")
      
      Set cArray = New CgrdArray
      Call cArray.init(colCount)
      ReDim pdata(colCount) As String
      For i = 0 To rowCount - 1
         For j = 0 To colCount - 1
            pdata(j) = clsPipe.GetValue(j)
         Next
                                            
         If Not cArray.Add(pdata) Then
            GoTo BEFORE_EXIT
         End If
      Next
      
      f101_data.SET_CARRAY = cArray
   End If

   RepEMSFB03 = True
       
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Call gErrhandler.LogError(MODULE_NAME, "RepEMSFB03")
   Err.Raise gErrhandler.LastErrNo, "RepEMSFB03", gErrhandler.LastErrMsg
End Function

Private Sub Class_Initialize()
On Error GoTo ErrHandle
    
    blNotLoadName = False
    Set e6_service = New clsE6Service_DAO
    Set e6_data = New clsE6Service_DTO
    
    Set f20_service = New clsF20_DAO
    Set f20_data = New clsF20_DTO
    
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Class_Initialize")
   Err.Raise gErrhandler.LastErrNo, "Class_Initialize", gErrhandler.LastErrMsg
End Sub

Private Sub Class_Terminate()
On Error GoTo ErrHandle
    
    Set e6_service = Nothing
    Set e6_data = Nothing
    
    Set f20_service = Nothing
    Set f20_data = Nothing
    
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Class_Terminate")
   Err.Raise gErrhandler.LastErrNo, "Class_Terminate", gErrhandler.LastErrMsg
End Sub

Private Function CheckColumnEqual(ByVal serviceCol As Integer, ByVal vbCol As Integer) As Boolean
On Error GoTo ErrHandle
   
   CheckColumnEqual = False
   
   If serviceCol <> vbCol Then
      Call MsgBox("จำนวนคอลัมม์ SERVICE กับ VB มีค่าไม่เท่ากัน กรุณาตรวจสอบใหม่อีกครั้ง", _
                   vbCritical, "ข้อผิดพลาด")
      GoTo BEFORE_EXIT
   End If
   
   CheckColumnEqual = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckColumnEqual")
   Err.Raise gErrhandler.LastErrNo, "ErrorMsg", gErrhandler.LastErrMsg
End Function
