VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsF109_DAO"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Private Const MODULE_NAME As String = "clsF109"

Private Const SVC_OPT_2 As String = "2"

Private Const PAY_TYPE_FULL As String = "1"
Private Const PAY_TYPE_PERIOD As String = "2"

Private e1_service As clsE1Service_DAO
Private e1_data As clsE1Service_DTO
Private e6_service As clsE6Service_DAO
Private e6_supplier As clsE6Service_DTO

Private serviceName As String

Public Enum LST_F109
   COL_F109_NO = 0
   COL_F109_DATE
   COL_F101_NO
   COL_SUPPLIER_NAME
   COL_TOTAL_AMT
   COL_F109_ID
   COL_COUNT
End Enum

Public Enum LST_F109_OPT_2
   COL_TOTAL_AMT_REC = LST_F109.COL_COUNT
   COL_TOTAL_AMT_REMAIN
   COL_PERIOD_FLAG
   COL_F109_PERIOD_ID
   COL_PERIOD_NO
   COL_COUNT
End Enum

Public Enum GET_F109
   COL_F109_ORDER_NO = 0
   COL_QUANTITY
   COL_UNIT_NAME
   COL_PRICE
   COL_COUNT
End Enum

Public Enum GET_F109_E
   COL_F109_D_ID = GET_F109.COL_COUNT
   COL_F101_D_ID
   COL_UNIT_ID
   COL_ORDER_DETAIL
   COL_PC_COUNTRY
   COL_EQ_TYPE_CODE
   COL_EQ_TYPE_NAME
   COL_EQ_MAKE_CODE
   COL_EQ_MAKE_NAME
   COL_EQ_MODEL_CODE
   COL_EQ_MODEL_NAME
   COL_COUNT
End Enum

Public Enum GET_F109_P
   COL_F109_P_ID = GET_F109.COL_COUNT
   COL_F101_P_ID
   COL_UNIT_ID
   COL_ORDER_DETAIL
   COL_PC_COUNTRY
   COL_OFF_EQ_TYPE_CODE
   COL_OFF_EQ_TYPE_NAME
   COL_ASSET_OFF_EQ_ID
   COL_ASSET_OFF_EQ_CODE
   COL_ASSET_OFF_EQ_NAME
   COL_OFF_EQ_PROPERTY
   COL_OFF_EQ_MODEL
   COL_COUNT
End Enum

Public Enum GET_F109_S
   COL_F109_S_ID = GET_F109.COL_COUNT
   COL_F101_S_ID
   COL_OFF_EQ_ID
   COL_SERVICE_DESC
   COL_SERVICE_DESC_INS
   COL_COUNT
End Enum

Public Enum GET_F109_N
   COL_PERIOD_ID = 0
   COL_PERIOD_NO
   COL_PERIOD_AMT
   COL_MINUS_INSUR_AMT
   COL_TOTAL_AMT
   COL_COUNT
End Enum

Public Enum GET_REFF101
   COL_F101_ORDER_NO = 0
   COL_QUANTITY
   COL_UNIT_NAME
   COL_PRICE
   COL_TOT_PRICE
   COL_COUNT
End Enum

Public Enum GET_REFF101_E
   COL_F101_D_ID = GET_REFF101.COL_COUNT
   COL_UNIT_ID
   COL_ORDER_DETAIL
   COL_EQ_TYPE_CODE
   COL_EQ_TYPE_NAME
   COL_COUNT
End Enum

Public Enum GET_REFF101_P
   COL_F101_P_ID = GET_REFF101.COL_COUNT
   COL_UNIT_ID
   COL_ORDER_DETAIL
   COL_OFF_EQ_TYPE_CODE
   COL_OFF_EQ_TYPE_NAME
   COL_ASSET_OFF_EQ_ID
   COL_ASSET_OFF_EQ_CODE
   COL_ASSET_OFF_EQ_NAME
   COL_COUNT
End Enum

Public Enum GET_REFF101_S
   COL_F101_S_ID = GET_REFF101.COL_COUNT
   COL_OFF_EQ_ID
   COL_SERVICE_DESC
   COL_SERVICE_DESC_INS
   COL_COUNT
End Enum

Public Enum REPEMSFB05_DETAIL
   COL_PRICE = 0
   COL_QUANTITY
   COL_TOT_PRICE
   COL_COUNT
End Enum

Public Function GetSupplier(f109_data As clsF109_DTO) As Boolean
On Error GoTo ErrHandle
    
   GetSupplier = False
   
   If f109_data Is Nothing Then GoTo BEFORE_EXIT
   
   e6_supplier.SET_SUPPLIER_CODE = f109_data.GET_SUPPLIER_CODE
   
   If Not e6_service.GetSupplier(e6_supplier) Then GoTo BEFORE_EXIT
   f109_data.SET_SUPPLIER_ID = e6_supplier.GET_SUPPLIER_ID
   f109_data.SET_SUPPLIER_CODE = e6_supplier.GET_SUPPLIER_CODE
   f109_data.SET_SUPPLIER_NAME = e6_supplier.GET_SUPPLIER_NAME
   
   GetSupplier = True
       
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetSupplier")
   Err.Raise gErrhandler.LastErrNo, "GetSupplier", gErrhandler.LastErrMsg
End Function

Public Function GetEquipMake(eq_make_code As String, f109_data As clsF109_DTO) As Boolean
On Error GoTo ErrHandle
   
   GetEquipMake = False
   
   If f109_data Is Nothing Then GoTo BEFORE_EXIT
   
   e1_data.SET_EQ_MAKE_CODE = eq_make_code
   
   If Not e1_service.GetEquipMake(e1_data) Then GoTo BEFORE_EXIT
   
   f109_data.SET_EQ_MAKE_CODE = e1_data.GET_EQ_MAKE_CODE
   f109_data.SET_EQ_MAKE_NAME = e1_data.GET_EQ_MAKE_NAME
   
   GetEquipMake = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetEquipMake")
   Err.Raise gErrhandler.LastErrNo, "GetEquipMake", gErrhandler.LastErrMsg
End Function

Public Function GetEquipModel(eq_make_code As String, eq_model_code As String, f109_data As clsF109_DTO) As Boolean
On Error GoTo ErrHandle
   
   GetEquipModel = False
   
   If f109_data Is Nothing Then GoTo BEFORE_EXIT
   
   e1_data.SET_EQ_MAKE_CODE = eq_make_code
   e1_data.SET_EQ_MODEL_CODE = eq_model_code
   
   If Not e1_service.GetEquipModel(e1_data) Then GoTo BEFORE_EXIT
   
   f109_data.SET_EQ_MODEL_CODE = e1_data.GET_EQ_MODEL_CODE
   f109_data.SET_EQ_MODEL_NAME = e1_data.GET_EQ_MODEL_NAME
   
   GetEquipModel = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetEquipModel")
   Err.Raise gErrhandler.LastErrNo, "GetEquipMake", gErrhandler.LastErrMsg
End Function

Public Function GetRefF101(f109_data As clsF109_DTO) As Boolean
On Error GoTo ErrHandle
   
   GetRefF101 = False

   If f109_data Is Nothing Then GoTo BEFORE_EXIT
   
   Dim clsPipe As clsPipeData
   Dim CARRAY As CgrdArray
   Dim pdata() As String
   
   Dim retMsg As String
   Dim sIn As Long
   Dim sOut As Long
   Dim retCode As Long
   
   Dim i As Long
   Dim j As Long
   Dim Rowcount As Long
   Dim colCount As Long
   
   Dim partType As String
   
   partType = gCurrAppPartType & "_"
   serviceName = "E11_GetRefF101"
   
   If f109_data Is Nothing Then Set f109_data = New clsF109_DTO

   sIn = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, sIn) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "F101_NO", f109_data.GET_F101_NO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "BUDGET_EQUIP_TYPE", gBudgetEquipType.NonGov_Code) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "PART_TYPE", gCurrAppPartType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "ORG_ID", gUser.org_id) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, serviceName, sIn, sOut) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, sOut, retCode, retMsg, True) Then GoTo BEFORE_EXIT
   
   f109_data.SET_F101_ID = SASDGetValue(gSaSc, sOut, "F101_ID")
   f109_data.SET_F101_NO = SASDGetValue(gSaSc, sOut, "F101_NO")
   f109_data.SET_F101_DATE = SASDGetValue(gSaSc, sOut, "F101_DATE")
   f109_data.SET_EXPECT_DATE = SASDGetValue(gSaSc, sOut, "EXPECT_DATE")
   f109_data.SET_EXPECT_DATE_TYPE = SASDGetValue(gSaSc, sOut, "EXPECT_DATE_TYPE")
   f109_data.SET_EXPECT_DATE_FR = SASDGetValue(gSaSc, sOut, "EXPECT_DATE_FR")
   f109_data.SET_EXPECT_DATE_TO = SASDGetValue(gSaSc, sOut, "EXPECT_DATE_TO")
   f109_data.SET_PROCURE_METHOD = SASDGetValue(gSaSc, sOut, "PROCURE_METHOD")
   f109_data.SET_SUPPLIER_ID = SASDGetValue(gSaSc, sOut, "SUPPLIER_ID")
   f109_data.SET_SUPPLIER_CODE = SASDGetValue(gSaSc, sOut, "SUPPLIER_CODE")
   f109_data.SET_SUPPLIER_NAME = SASDGetValue(gSaSc, sOut, "SUPPLIER_NAME")
   f109_data.SET_ADDRESS = SASDGetValue(gSaSc, sOut, "ADDRESS")
   f109_data.SET_TOTAL_AMT = SASDGetValue(gSaSc, sOut, "TOT_AMOUNT")
   f109_data.SET_VAT_TYPE = SASDGetValue(gSaSc, sOut, "VAT_TYPE")
   f109_data.SET_VAT_RATE = SASDGetValue(gSaSc, sOut, "VAT_RATE")
   f109_data.SET_VAT_AMT = SASDGetValue(gSaSc, sOut, "VAT_AMT")
   f109_data.SET_F122_R_ID = SASDGetValue(gSaSc, sOut, "F122_R_ID")
   f109_data.SET_TENDER_R_ID = SASDGetValue(gSaSc, sOut, "TENDER_R_ID")
   
   Rowcount = val(gSaSc.SASDGetValue(sOut, partType & "REC_COUNT"))
   colCount = val(gSaSc.SASDGetValue(sOut, partType & "COL_COUNT"))
    
   f109_data.SET_REC_COUNT_D = Rowcount
    
   Set clsPipe = New clsPipeData
   If Rowcount > 0 Then
           
      If Not clsPipe.init(gSaSc, ColumnPipe, Rowcount, colCount, sOut) Then
         GoTo BEFORE_EXIT
      End If
         
      Call clsPipe.SetValue(GET_REFF101.COL_F101_ORDER_NO, partType & "F101_ORDER_NO")
      Call clsPipe.SetValue(GET_REFF101.COL_QUANTITY, partType & "QUANTITY")
      Call clsPipe.SetValue(GET_REFF101.COL_UNIT_NAME, partType & "UNIT_NAME")
      Call clsPipe.SetValue(GET_REFF101.COL_PRICE, partType & "PRICE")
      Call clsPipe.SetValue(GET_REFF101.COL_TOT_PRICE, partType & "TOT_PRICE")
      
      Select Case gCurrAppPartType
         Case gAppType.App_Part_Type_E
            Call clsPipe.SetValue(GET_REFF101_E.COL_F101_D_ID, partType & "F101_D_ID")
            Call clsPipe.SetValue(GET_REFF101_E.COL_ORDER_DETAIL, partType & "ORDER_DETAIL")
            Call clsPipe.SetValue(GET_REFF101_E.COL_UNIT_ID, partType & "UNIT_ID")
            Call clsPipe.SetValue(GET_REFF101_E.COL_EQ_TYPE_CODE, partType & "EQ_TYPE_CODE")
            Call clsPipe.SetValue(GET_REFF101_E.COL_EQ_TYPE_NAME, partType & "EQ_TYPE_NAME")
         
         Case gAppType.App_Part_Type_P
            Call clsPipe.SetValue(GET_REFF101_P.COL_F101_P_ID, partType & "F101_P_ID")
            Call clsPipe.SetValue(GET_REFF101_P.COL_ORDER_DETAIL, partType & "ORDER_DETAIL")
            Call clsPipe.SetValue(GET_REFF101_P.COL_UNIT_ID, partType & "UNIT_ID")
            Call clsPipe.SetValue(GET_REFF101_P.COL_OFF_EQ_TYPE_CODE, partType & "OFF_EQ_TYPE_CODE")
            Call clsPipe.SetValue(GET_REFF101_P.COL_OFF_EQ_TYPE_NAME, partType & "OFF_EQ_TYPE_NAME")
            Call clsPipe.SetValue(GET_REFF101_P.COL_ASSET_OFF_EQ_ID, partType & "ASSET_OFF_EQ_ID")
            Call clsPipe.SetValue(GET_REFF101_P.COL_ASSET_OFF_EQ_CODE, partType & "ASSET_OFF_EQ_CODE")
            Call clsPipe.SetValue(GET_REFF101_P.COL_ASSET_OFF_EQ_NAME, partType & "ASSET_OFF_EQ_NAME")
      
         Case gAppType.App_Part_Type_S
            Call clsPipe.SetValue(GET_REFF101_S.COL_F101_S_ID, partType & "F101_S_ID")
            Call clsPipe.SetValue(GET_REFF101_S.COL_OFF_EQ_ID, partType & "OFF_EQ_ID")
            Call clsPipe.SetValue(GET_REFF101_S.COL_SERVICE_DESC, partType & "SERVICE_DESC")
            Call clsPipe.SetValue(GET_REFF101_S.COL_SERVICE_DESC_INS, partType & "SERVICE_DESC_INS")
      End Select
      
      Set CARRAY = New CgrdArray
      Call CARRAY.init(colCount)
      ReDim pdata(colCount) As String
      
      For i = 0 To Rowcount - 1
         For j = 0 To colCount - 1
            pdata(j) = clsPipe.GetValue(j)
         Next
                                            
         If Not CARRAY.Add(pdata) Then
            GoTo BEFORE_EXIT
         End If
      Next
         
      f109_data.SET_F109_ARRAY_D = CARRAY
      
   End If
   
   GetRefF101 = True
       
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Call gErrhandler.LogError(MODULE_NAME, "GetRefF101")
   Err.Raise gErrhandler.LastErrNo, "GetRefF101", gErrhandler.LastErrMsg
End Function

Public Function LstF109(serviceOption As Integer, f109_data As clsF109_DTO) As Boolean
On Error GoTo ErrHandle
    
   LstF109 = False
   
   If f109_data Is Nothing Then GoTo BEFORE_EXIT
   
   Dim CARRAY As CgrdArray
   Dim clsPipe As clsPipeData
   Dim pdata() As String
   
   Dim i As Integer
   Dim j As Integer
   Dim Rowcount As Integer
   Dim colCount As Integer
   
   Dim retMsg As String
   Dim sIn As Long
   Dim sOut As Long
   Dim retCode As Long
   
   serviceName = "E11_LstF109"
   
   sIn = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, sIn) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "ORG_ID", gUser.org_id) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "PART_TYPE", gCurrAppPartType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "SERVICE_OPTION", serviceOption) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "F109_NO", f109_data.GET_F109_NO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "F109_DATE_FR", f109_data.GET_F109_DATE_FR) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "F109_DATE_TO", f109_data.GET_F109_DATE_TO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "F101_NO", f109_data.GET_F101_NO) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, serviceName, sIn, sOut) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, sOut, retCode, retMsg, True) Then GoTo BEFORE_EXIT
   
   Rowcount = gSaSc.SASDGetValue(sOut, "RECORD_COUNT")
   colCount = gSaSc.SASDGetValue(sOut, "COL_COUNT")

   f109_data.SET_REC_COUNT_D = Rowcount
   
   Set clsPipe = New clsPipeData
   If Rowcount > 0 Then
      If Not clsPipe.init(gSaSc, ColumnPipe, Rowcount, colCount, sOut) Then
         GoTo BEFORE_EXIT
      End If
      
      Call clsPipe.SetValue(LST_F109.COL_F109_NO, "F109_NO")
      Call clsPipe.SetValue(LST_F109.COL_F109_DATE, "F109_DATE")
      Call clsPipe.SetValue(LST_F109.COL_F101_NO, "F101_NO")
      Call clsPipe.SetValue(LST_F109.COL_SUPPLIER_NAME, "SUPPLIER_NAME")
      Call clsPipe.SetValue(LST_F109.COL_TOTAL_AMT, "TOTAL_AMT")
      Call clsPipe.SetValue(LST_F109.COL_F109_ID, "F109_ID")
      
      If (serviceOption = SVC_OPT_2) Then
         Call clsPipe.SetValue(LST_F109_OPT_2.COL_TOTAL_AMT_REC, "TOTAL_REC_AMT")
         Call clsPipe.SetValue(LST_F109_OPT_2.COL_TOTAL_AMT_REMAIN, "TOT_REMAIN_AMT")
         Call clsPipe.SetValue(LST_F109_OPT_2.COL_PERIOD_FLAG, "PERIOD_FLAG ")
         Call clsPipe.SetValue(LST_F109_OPT_2.COL_F109_PERIOD_ID, "F109_PERIOD_ID")
         Call clsPipe.SetValue(LST_F109_OPT_2.COL_PERIOD_NO, "PERIOD_NO")
      End If
         
      Set CARRAY = New CgrdArray
      Call CARRAY.init(colCount)
      ReDim pdata(colCount) As String
      
      For i = 0 To Rowcount - 1
         For j = 0 To colCount - 1
            pdata(j) = clsPipe.GetValue(j)
         Next
                                            
         If Not CARRAY.Add(pdata) Then
            GoTo BEFORE_EXIT
         End If
      Next
         
      f109_data.SET_F109_ARRAY_D = CARRAY
   End If
   
   LstF109 = True
       
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Call gErrhandler.LogError(MODULE_NAME, "LstF109")
   Err.Raise gErrhandler.LastErrNo, "LstF109", gErrhandler.LastErrMsg
End Function

Public Function DelF109(f109_data As clsF109_DTO) As Boolean
On Error GoTo ErrHandle
    
   DelF109 = False
   
   If f109_data Is Nothing Then GoTo BEFORE_EXIT
   
   Dim retMsg As String
   Dim sIn As Long
   Dim sOut As Long
   Dim retCode As Long

   serviceName = "E11_DelF109"
   
   sIn = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, sIn) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "F109_ID", f109_data.GET_F109_ID) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, serviceName, sIn, sOut) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Delete(gSaSc, sOut, retCode, retMsg, True) Then GoTo BEFORE_EXIT
   
   DelF109 = True
       
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Call gErrhandler.LogError(MODULE_NAME, "DelF109")
   Err.Raise gErrhandler.LastErrNo, "DelF109", gErrhandler.LastErrMsg
End Function

Public Function GetF109(f109_data As clsF109_DTO) As Boolean
On Error GoTo ErrHandle
    
   GetF109 = False
   
   If f109_data Is Nothing Then GoTo BEFORE_EXIT
   
   Dim CARRAY As CgrdArray
   Dim clsPipe As clsPipeData
   Dim pdata() As String
   
   Dim i As Integer
   Dim j As Integer
   Dim Rowcount As Integer
   Dim colCount As Integer
   
   Dim retMsg As String
   Dim sIn As Long
   Dim sOut As Long
   Dim retCode As Long
   
   Dim partType As String
   partType = gCurrAppPartType & "_"
   
   serviceName = "E11_GetF109"
   
   sIn = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, sIn) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "F109_NO", f109_data.GET_F109_NO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "ORG_ID", gUser.org_id) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "PART_TYPE", gCurrAppPartType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, serviceName, sIn, sOut) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, sOut, retCode, retMsg, True) Then GoTo BEFORE_EXIT
   
   f109_data.SET_F109_ID = SASDGetValue(gSaSc, sOut, "F109_ID")
   f109_data.SET_F109_DATE = SASDGetValue(gSaSc, sOut, "F109_DATE")
   f109_data.SET_F101_ID = SASDGetValue(gSaSc, sOut, "F101_ID")
   f109_data.SET_F101_NO = SASDGetValue(gSaSc, sOut, "F101_NO")
   f109_data.SET_F101_DATE = SASDGetValue(gSaSc, sOut, "F101_DATE")
   f109_data.SET_START_BARGAIN_DATE = SASDGetValue(gSaSc, sOut, "START_BARGAIN_DATE")
   f109_data.SET_END_BARGAIN_DATE = SASDGetValue(gSaSc, sOut, "END_BARGAIN_DATE")
   f109_data.SET_DOC_STATUS = SASDGetValue(gSaSc, sOut, "DOC_STATUS")
   f109_data.SET_CONSIGN_LOC = SASDGetValue(gSaSc, sOut, "CONSIGN_LOC")
   f109_data.SET_CONSIGN_PERIOD = SASDGetValue(gSaSc, sOut, "CONSIGN_PERIOD")
   f109_data.SET_CONSIGN_PERIOD_TYPE = SASDGetValue(gSaSc, sOut, "CONSIGN_PERIOD_TYPE")
   f109_data.SET_FINISH_CONSIGN_DATE = SASDGetValue(gSaSc, sOut, "FINISH_CONSIGN_DATE")
   f109_data.SET_TOTAL_AMT = SASDGetValue(gSaSc, sOut, "TOTAL_AMT")
   f109_data.SET_TOTAL_QUANTITY = SASDGetValue(gSaSc, sOut, "TOTAL_QUANTITY")
   f109_data.SET_TOTAL_AMT_VAT = SASDGetValue(gSaSc, sOut, "TOTAL_VAT_AMT")
   f109_data.SET_VAT_TYPE = SASDGetValue(gSaSc, sOut, "VAT_TYPE")
   f109_data.SET_VAT_RATE = SASDGetValue(gSaSc, sOut, "VAT_RATE")
   f109_data.SET_SUPPLIER_ID = SASDGetValue(gSaSc, sOut, "SUPPLIER_ID")
   f109_data.SET_SUPPLIER_CODE = SASDGetValue(gSaSc, sOut, "SUPPLIER_CODE")
   f109_data.SET_SUPPLIER_NAME = SASDGetValue(gSaSc, sOut, "SUPPLIER_NAME")
   f109_data.SET_F122_R_ID = SASDGetValue(gSaSc, sOut, "F122_R_ID")
   f109_data.SET_TENDER_R_ID = SASDGetValue(gSaSc, sOut, "TENDER_R_ID")
   f109_data.SET_CREATE_USER = SASDGetValue(gSaSc, sOut, "CREATE_USER")
   f109_data.SET_CREATE_DATETIME = SASDGetValue(gSaSc, sOut, "CREATE_DATETIME")
   f109_data.SET_UPDATE_USER = SASDGetValue(gSaSc, sOut, "UPDATE_USER")
   f109_data.SET_UPDATE_DATETIME = SASDGetValue(gSaSc, sOut, "UPDATE_DATETIME")
   f109_data.SET_EXP_BUDGET_YEAR = SASDGetValue(gSaSc, sOut, "EXP_BUDGET_YEAR")
   f109_data.SET_HIGHWAY_NO = SASDGetValue(gSaSc, sOut, "HIGHWAY_NO")
   f109_data.SET_HIGHWAY_NAME = SASDGetValue(gSaSc, sOut, "HIGHWAY_NAME")
   f109_data.SET_HIGHWAY_AMT = SASDGetValue(gSaSc, sOut, "HIGHWAY_AMT")
   f109_data.SET_APP_MONEY_NO = SASDGetValue(gSaSc, sOut, "APP_MONEY_NO")
   f109_data.SET_APP_MONEY_DATE = SASDGetValue(gSaSc, sOut, "APP_MONEY_DATE")
   f109_data.SET_APP_MONEY_AMT = SASDGetValue(gSaSc, sOut, "APP_MONEY_AMT")
   f109_data.SET_ALLOCATE_DOC_NO = SASDGetValue(gSaSc, sOut, "ALLOCATE_DOC_NO")
   f109_data.SET_ALLOCATE_DOC_DATE = SASDGetValue(gSaSc, sOut, "ALLOCATE_DOC_DATE")
   f109_data.SET_COMPOUND_FLAG = SASDGetValue(gSaSc, sOut, "COMPOUND_FLAG")
   f109_data.SET_COMPOUND_YEAR_FROM = SASDGetValue(gSaSc, sOut, "COMPOUND_YEAR_FROM")
   f109_data.SET_COMPOUND_YEAR_TO = SASDGetValue(gSaSc, sOut, "COMPOUND_YEAR_TO")
   f109_data.SET_APPR_COMPOUND_NO = SASDGetValue(gSaSc, sOut, "APPR_COMPOUND_NO")
   f109_data.SET_APPR_COMPOUND_DATE = SASDGetValue(gSaSc, sOut, "APPR_COMPOUND_DATE")
   f109_data.SET_APPR_COMPOUND_AMT = SASDGetValue(gSaSc, sOut, "APPR_COMPOUND_AMT")
   f109_data.SET_BAIL_TYPE = SASDGetValue(gSaSc, sOut, "BAIL_TYPE")
   f109_data.SET_BAIL_PERCENT = SASDGetValue(gSaSc, sOut, "BAIL_PERCENT")
   f109_data.SET_BAIL_AMT = SASDGetValue(gSaSc, sOut, "BAIL_AMT")
   f109_data.SET_CASH_DESC = SASDGetValue(gSaSc, sOut, "CASH_DESC")
   f109_data.SET_BANK_NAME = SASDGetValue(gSaSc, sOut, "BANK_NAME")
   f109_data.SET_CHEQUE_NO = SASDGetValue(gSaSc, sOut, "CHEQUE_NO")
   f109_data.SET_CHEQUE_DATE = SASDGetValue(gSaSc, sOut, "CHEQUE_DATE")
   f109_data.SET_CHEQUE_AMT = SASDGetValue(gSaSc, sOut, "CHEQUE_AMT")
   f109_data.SET_BAIL_BANK_NAME = SASDGetValue(gSaSc, sOut, "BAIL_BANK_NAME")
   f109_data.SET_BAIL_BB_NAME = SASDGetValue(gSaSc, sOut, "BAIL_BB_NAME")
   f109_data.SET_BAIL_BB_NO = SASDGetValue(gSaSc, sOut, "BAIL_BB_NO")
   f109_data.SET_BAIL_BB_BRANCH = SASDGetValue(gSaSc, sOut, "BAIL_BB_BRANCH")
   f109_data.SET_BAIL_BB_DATE = SASDGetValue(gSaSc, sOut, "BAIL_BB_DATE")
   f109_data.SET_BAIL_OTHER_DESC = SASDGetValue(gSaSc, sOut, "BAIL_OTHER_DESC")
   f109_data.SET_FINE_PERCENT = SASDGetValue(gSaSc, sOut, "FINE_PERCENT")
   f109_data.SET_FINE_PERDAY = SASDGetValue(gSaSc, sOut, "FINE_PERDAY")
   f109_data.SET_FINE_DESC = SASDGetValue(gSaSc, sOut, "FINE_DESC")
   f109_data.SET_PAY_TYPE = ConvertPayType(SASDGetValue(gSaSc, sOut, "PAY_TYPE"), True)
   f109_data.SET_INSUR_PERCENT = SASDGetValue(gSaSc, sOut, "INSUR_PERCENT")
   f109_data.SET_INSUR_AMT = SASDGetValue(gSaSc, sOut, "INSUR_AMT")
   f109_data.SET_CASH_TYPE = SASDGetValue(gSaSc, sOut, "CASH_TYPE")
   f109_data.SET_PAY_PERIOD = SASDGetValue(gSaSc, sOut, "PAY_PERIOD")
   f109_data.SET_ADVANCE_PERCENT = SASDGetValue(gSaSc, sOut, "ADVANCE_PERCENT")
   f109_data.SET_ADVANCE_AMT = SASDGetValue(gSaSc, sOut, "ADVANCE_AMT")
   f109_data.SET_ADVANCE_PERIOD = SASDGetValue(gSaSc, sOut, "ADVANCE_PERIOD")
   f109_data.SET_OTHER_DESC = SASDGetValue(gSaSc, sOut, "OTHER_DESC")
   f109_data.SET_CASH_BANK_NAME = SASDGetValue(gSaSc, sOut, "CASH_BANK_NAME")
   f109_data.SET_BRANCH_NAME = SASDGetValue(gSaSc, sOut, "BRANCH_NAME")
   f109_data.SET_CASH_BB_NAME = SASDGetValue(gSaSc, sOut, "CASH_BB_NAME")
   f109_data.SET_CASH_BB_NO = SASDGetValue(gSaSc, sOut, "CASH_BB_NO")
   f109_data.SET_APPROVE_NAME = SASDGetValue(gSaSc, sOut, "APPROVE_NAME")
   f109_data.SET_APPROVE_POS = SASDGetValue(gSaSc, sOut, "APPROVE_POS")
   f109_data.SET_APPROVE_DATE = SASDGetValue(gSaSc, sOut, "APPROVE_DATE")
   f109_data.SET_CREATE_NAME = SASDGetValue(gSaSc, sOut, "CREATE_NAME")
   f109_data.SET_CREATE_POS = SASDGetValue(gSaSc, sOut, "CREATE_POS")
   f109_data.SET_BUYER_NAME = SASDGetValue(gSaSc, sOut, "BUYER_NAME")
   f109_data.SET_BUYER_POS = SASDGetValue(gSaSc, sOut, "BUYER_POS")
   f109_data.SET_ATTESTOR_BUYER_NAME = SASDGetValue(gSaSc, sOut, "ATTESTOR_BUYER_NAME")
   f109_data.SET_ATTESTOR_BUYER_POS = SASDGetValue(gSaSc, sOut, "ATTESTOR_BUYER_POS")
   f109_data.SET_VENDER_NAME = SASDGetValue(gSaSc, sOut, "VENDER_NAME")
   f109_data.SET_VENDER_POS = SASDGetValue(gSaSc, sOut, "VENDER_POS")
   f109_data.SET_ATTESTOR_VENDER_NAME = SASDGetValue(gSaSc, sOut, "ATTESTOR_VENDER_NAME")
   f109_data.SET_ATTESTOR_VENDER_POS = SASDGetValue(gSaSc, sOut, "ATTESTOR_VENDER_POS")
   
   Rowcount = SASDGetValue(gSaSc, sOut, partType & "REC_COUNT")
   colCount = SASDGetValue(gSaSc, sOut, partType & "COL_COUNT")

   f109_data.SET_REC_COUNT_D = Rowcount
   
   Set clsPipe = New clsPipeData
   If Rowcount > 0 Then
           
      If Not clsPipe.init(gSaSc, ColumnPipe, Rowcount, colCount, sOut) Then
         GoTo BEFORE_EXIT
      End If
      
      Call clsPipe.SetValue(GET_F109.COL_F109_ORDER_NO, partType & "F109_ORDER_NO")
      Call clsPipe.SetValue(GET_F109.COL_QUANTITY, partType & "QUANTITY")
      Call clsPipe.SetValue(GET_F109.COL_PRICE, partType & "PRICE")
      
      Select Case gCurrAppPartType
         Case gAppType.App_Part_Type_E
            Call clsPipe.SetValue(GET_F109.COL_UNIT_NAME, partType & "UNIT_NAME")
            Call clsPipe.SetValue(GET_F109_E.COL_F109_D_ID, partType & "F109_D_ID")
            Call clsPipe.SetValue(GET_F109_E.COL_F101_D_ID, partType & "F101_D_ID")
            Call clsPipe.SetValue(GET_F109_E.COL_UNIT_ID, partType & "UNIT_ID")
            Call clsPipe.SetValue(GET_F109_E.COL_ORDER_DETAIL, partType & "ORDER_DETAIL")
            Call clsPipe.SetValue(GET_F109_E.COL_PC_COUNTRY, partType & "PC_COUNTRY")
            Call clsPipe.SetValue(GET_F109_E.COL_EQ_TYPE_CODE, partType & "EQ_TYPE_CODE")
            Call clsPipe.SetValue(GET_F109_E.COL_EQ_TYPE_NAME, partType & "EQ_TYPE_NAME")
            Call clsPipe.SetValue(GET_F109_E.COL_EQ_MAKE_CODE, partType & "EQ_MAKE_CODE")
            Call clsPipe.SetValue(GET_F109_E.COL_EQ_MAKE_NAME, partType & "EQ_MAKE_NAME")
            Call clsPipe.SetValue(GET_F109_E.COL_EQ_MODEL_CODE, partType & "EQ_MODEL_CODE")
            Call clsPipe.SetValue(GET_F109_E.COL_EQ_MODEL_NAME, partType & "EQ_MODEL_NAME")
         
         Case gAppType.App_Part_Type_P
            Call clsPipe.SetValue(GET_F109.COL_UNIT_NAME, partType & "UNIT_NAME")
            Call clsPipe.SetValue(GET_F109_P.COL_F109_P_ID, partType & "F109_P_ID")
            Call clsPipe.SetValue(GET_F109_P.COL_F101_P_ID, partType & "F101_P_ID")
            Call clsPipe.SetValue(GET_F109_P.COL_UNIT_ID, partType & "UNIT_ID")
            Call clsPipe.SetValue(GET_F109_P.COL_ORDER_DETAIL, partType & "ORDER_DETAIL")
            Call clsPipe.SetValue(GET_F109_P.COL_PC_COUNTRY, partType & "PC_COUNTRY")
            Call clsPipe.SetValue(GET_F109_P.COL_OFF_EQ_TYPE_CODE, partType & "OFF_EQ_TYPE_CODE")
            Call clsPipe.SetValue(GET_F109_P.COL_OFF_EQ_TYPE_NAME, partType & "OFF_EQ_TYPE_NAME")
            Call clsPipe.SetValue(GET_F109_P.COL_ASSET_OFF_EQ_ID, partType & "ASSET_OFF_EQ_ID")
            Call clsPipe.SetValue(GET_F109_P.COL_ASSET_OFF_EQ_CODE, partType & "ASSET_OFF_EQ_CODE")
            Call clsPipe.SetValue(GET_F109_P.COL_ASSET_OFF_EQ_NAME, partType & "ASSET_OFF_EQ_NAME")
            Call clsPipe.SetValue(GET_F109_P.COL_OFF_EQ_PROPERTY, partType & "OFF_EQ_PROPERTY")
            Call clsPipe.SetValue(GET_F109_P.COL_OFF_EQ_MODEL, partType & "OFF_EQ_MODEL")

         Case gAppType.App_Part_Type_S
            Call clsPipe.SetValue(GET_F109.COL_UNIT_NAME, partType & "UNIT")
            Call clsPipe.SetValue(GET_F109_S.COL_F109_S_ID, partType & "F109_S_ID")
            Call clsPipe.SetValue(GET_F109_S.COL_F101_S_ID, partType & "F101_S_ID")
            Call clsPipe.SetValue(GET_F109_S.COL_OFF_EQ_ID, partType & "OFF_EQ_ID")
            Call clsPipe.SetValue(GET_F109_S.COL_SERVICE_DESC, partType & "SERVICE_DESC")
            Call clsPipe.SetValue(GET_F109_S.COL_SERVICE_DESC_INS, partType & "SERVICE_DESC_INS")
      End Select
      
      Set CARRAY = New CgrdArray
      Call CARRAY.init(colCount)
      ReDim pdata(colCount) As String
      
      For i = 0 To Rowcount - 1
         For j = 0 To colCount - 1
            pdata(j) = clsPipe.GetValue(j)
         Next
                                            
         If Not CARRAY.Add(pdata) Then
            GoTo BEFORE_EXIT
         End If
      Next
         
      f109_data.SET_F109_ARRAY_D = CARRAY
   End If
   
   Rowcount = SASDGetValue(gSaSc, sOut, "N_REC_COUNT")
   colCount = SASDGetValue(gSaSc, sOut, "N_COL_COUNT")

   f109_data.SET_REC_COUNT_N = Rowcount
   
   Set clsPipe = New clsPipeData
   If Rowcount > 0 Then
           
      If Not clsPipe.init(gSaSc, ColumnPipe, Rowcount, colCount, sOut) Then
         GoTo BEFORE_EXIT
      End If
      
      Call clsPipe.SetValue(GET_F109_N.COL_PERIOD_ID, "N_PERIOD_ID")
      Call clsPipe.SetValue(GET_F109_N.COL_PERIOD_NO, "N_PERIOD_NO")
      Call clsPipe.SetValue(GET_F109_N.COL_PERIOD_AMT, "N_PERIOD_AMT")
      Call clsPipe.SetValue(GET_F109_N.COL_MINUS_INSUR_AMT, "N_MINUS_INSUR_AMT")
      Call clsPipe.SetValue(GET_F109_N.COL_TOTAL_AMT, "N_TOTAL_AMT")
      
      Set CARRAY = New CgrdArray
      Call CARRAY.init(colCount)
      ReDim pdata(colCount) As String
      
      For i = 0 To Rowcount - 1
         For j = 0 To colCount - 1
            pdata(j) = clsPipe.GetValue(j)
         Next
                                            
         If Not CARRAY.Add(pdata) Then
            GoTo BEFORE_EXIT
         End If
      Next
         
      f109_data.SET_F109_ARRAY_N = CARRAY
   End If
   
   If f109_data.GET_PAY_TYPE = gF109Pay.Full And _
      f109_data.GET_CASH_TYPE = gF109Cash.Advance Then
      f109_data.SET_ADVANCE_AMT_REMAIN = CStr(val(f109_data.GET_TOTAL_AMT) - _
                                              val(f109_data.GET_ADVANCE_AMT))
   End If
   
   If f109_data.GET_VAT_TYPE = gVatType.ExcVat Then
      f109_data.SET_TOTAL_AMT = val(f109_data.GET_TOTAL_AMT) - val(f109_data.GET_TOTAL_AMT_VAT)
   End If
   
   GetF109 = True
       
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Call gErrhandler.LogError(MODULE_NAME, "GetF109")
   Err.Raise gErrhandler.LastErrNo, "GetF109", gErrhandler.LastErrMsg
End Function

Public Function InsF109(f109_data As clsF109_DTO) As Boolean
On Error GoTo ErrHandle
    
   InsF109 = False
   
   If f109_data Is Nothing Then GoTo BEFORE_EXIT
   
   Dim retMsg As String
   Dim sIn As Long
   Dim sOut As Long
   Dim retCode As Long
   Dim partType As String

   serviceName = "E11_InsF109"
   
   sIn = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, sIn) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, sIn, "ORG_ID", gUser.org_id) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "F101_ID", f109_data.GET_F101_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "F122_R_ID", f109_data.GET_F122_R_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "TENDER_R_ID", f109_data.GET_TENDER_R_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "VAT_TYPE", f109_data.GET_VAT_TYPE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "VAT_RATE", f109_data.GET_VAT_RATE) Then GoTo BEFORE_EXIT
   
   If Not AddVarForInsUpd(sIn, f109_data) Then GoTo BEFORE_EXIT
   
   Select Case gCurrAppPartType
      Case gAppType.App_Part_Type_E
         If Not SASDAddVar(gSaSc, sIn, "E_F109_ORDER_NO", f109_data.GET_F109_ORDER_NO) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSaSc, sIn, "E_QUANTITY", f109_data.GET_QUANTITY) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSaSc, sIn, "E_F101_D_ID", f109_data.GET_F101_D_ID) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSaSc, sIn, "E_UNIT_ID", f109_data.GET_UNIT_ID) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSaSc, sIn, "E_ORDER_DETAIL", f109_data.GET_ORDER_DETAIL) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSaSc, sIn, "E_EQ_TYPE_CODE", f109_data.GET_EQ_TYPE_CODE) Then GoTo BEFORE_EXIT
      
      Case gAppType.App_Part_Type_P
         If Not SASDAddVar(gSaSc, sIn, "P_F109_ORDER_NO", f109_data.GET_F109_ORDER_NO) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSaSc, sIn, "P_QUANTITY", f109_data.GET_QUANTITY) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSaSc, sIn, "P_F101_P_ID", f109_data.GET_F101_D_ID) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSaSc, sIn, "P_UNIT_ID", f109_data.GET_UNIT_ID) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSaSc, sIn, "P_ORDER_DETAIL", f109_data.GET_ORDER_DETAIL) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSaSc, sIn, "P_ASSET_OFF_EQ_ID", f109_data.GET_ASSET_OFF_EQ_ID) Then GoTo BEFORE_EXIT
         
      Case gAppType.App_Part_Type_S
         If Not SASDAddVar(gSaSc, sIn, "S_F109_ORDER_NO", f109_data.GET_F109_ORDER_NO) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSaSc, sIn, "S_QUANTITY", f109_data.GET_QUANTITY) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSaSc, sIn, "S_F101_S_ID", f109_data.GET_F101_D_ID) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSaSc, sIn, "S_UNIT", f109_data.GET_UNIT_NAME) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSaSc, sIn, "S_OFF_EQ_ID", f109_data.GET_OFF_EQ_ID) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSaSc, sIn, "S_SERVICE_DESC", f109_data.GET_SERVICE_DESC_INS) Then GoTo BEFORE_EXIT
   End Select
   
   If Not CallService(gSaSc, serviceName, sIn, sOut) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Insert(gSaSc, sOut, retCode, retMsg, True) Then GoTo BEFORE_EXIT
   
   InsF109 = True
       
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Call gErrhandler.LogError(MODULE_NAME, "InsF109")
   Err.Raise gErrhandler.LastErrNo, "InsF109", gErrhandler.LastErrMsg
End Function

Public Function UpdF109(f109_data As clsF109_DTO) As Boolean
On Error GoTo ErrHandle
    
   UpdF109 = False
   
   If f109_data Is Nothing Then GoTo BEFORE_EXIT
   
   Dim retMsg As String
   Dim sIn As Long
   Dim sOut As Long
   Dim retCode As Long

   serviceName = "E11_UpdF109"
   
   sIn = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, sIn) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "F109_ID", f109_data.GET_F109_ID) Then GoTo BEFORE_EXIT
   
   If Not AddVarForInsUpd(sIn, f109_data) Then GoTo BEFORE_EXIT
   
   Select Case gCurrAppPartType
      Case gAppType.App_Part_Type_E
         If Not SASDAddVar(gSaSc, sIn, "E_F109_D_ID", f109_data.GET_F109_D_ID) Then GoTo BEFORE_EXIT

      Case gAppType.App_Part_Type_P
         If Not SASDAddVar(gSaSc, sIn, "P_F109_P_ID", f109_data.GET_F109_D_ID) Then GoTo BEFORE_EXIT
   
      Case gAppType.App_Part_Type_S
         If Not SASDAddVar(gSaSc, sIn, "S_F109_S_ID", f109_data.GET_F109_D_ID) Then GoTo BEFORE_EXIT
   End Select
   
   If Not CallService(gSaSc, serviceName, sIn, sOut) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Update(gSaSc, sOut, retCode, retMsg, True) Then GoTo BEFORE_EXIT
   
   UpdF109 = True
       
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Call gErrhandler.LogError(MODULE_NAME, "UpdF109")
   Err.Raise gErrhandler.LastErrNo, "UpdF109", gErrhandler.LastErrMsg
End Function

Public Function RepEMSFB05(f109_data As clsF109_DTO) As Boolean
On Error GoTo ErrHandle

   RepEMSFB05 = False

   If f109_data Is Nothing Then GoTo BEFORE_EXIT

   Dim sIn As Long
   Dim sOut As Long
   Dim retCode As Long
   Dim retMsg As String

   Dim i As Integer
   Dim j As Integer
   Dim Rowcount As Integer
   Dim colCount As Integer
   
   Dim pdata() As String
   Dim CARRAY As CgrdArray
   Dim clsPipe As clsPipeData
   
   serviceName = "E11_RepEMSFB05"

   sIn = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, sIn) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "F109_ID", f109_data.GET_F109_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "PART_TYPE", gCurrAppPartType) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, serviceName, sIn, sOut) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, sOut, retCode, retMsg, True) Then GoTo BEFORE_EXIT

   f109_data.SET_F109_NO = SASDGetValue(gSaSc, sOut, "F109_NO")
   f109_data.SET_F109_DATE = SASDGetValue(gSaSc, sOut, "F109_DATE")
   f109_data.SET_SUPPLIER_NAME = SASDGetValue(gSaSc, sOut, "SUPPLIER_NAME")
   f109_data.SET_ORG_NAME = SASDGetValue(gSaSc, sOut, "ORG_NAME")
   f109_data.SET_APPROVE_POS = SASDGetValue(gSaSc, sOut, "APPROVE_POS")
   f109_data.SET_APPROVE_DATE = SASDGetValue(gSaSc, sOut, "APPROVE_DATE")
   f109_data.SET_PROCURE_METHOD = SASDGetValue(gSaSc, sOut, "PROCURE_METHOD_DESC")
   f109_data.SET_EXP_BUDGET_YEAR = SASDGetValue(gSaSc, sOut, "EXP_BUDGET_YEAR")
   f109_data.SET_BUY_DESCRIPTION = SASDGetValue(gSaSc, sOut, "BUY_DESCRIPTION")
   f109_data.sET_CHEQUE_DESC = SASDGetValue(gSaSc, sOut, "CHEQUE_DESC")
   f109_data.SET_BAIL_BB_DESC = SASDGetValue(gSaSc, sOut, "BAIL_BB_DESC")
   f109_data.SET_FINE_PERDAY = SASDGetValue(gSaSc, sOut, "FINE_PERDAY")
   f109_data.SET_FINE_DESC = SASDGetValue(gSaSc, sOut, "FINE_DESC")
   f109_data.SET_HIGHWAY_NO = SASDGetValue(gSaSc, sOut, "HIGHWAY_NO")
   f109_data.SET_HIGHWAY_NAME = SASDGetValue(gSaSc, sOut, "HIGHWAY_NAME")
   f109_data.SET_HIGHWAY_AMT = SASDGetValue(gSaSc, sOut, "HIGHWAY_AMT")
   f109_data.SET_APP_MONEY_NO = SASDGetValue(gSaSc, sOut, "APP_MONEY_NO")
   f109_data.SET_APP_MONEY_DATE = SASDGetValue(gSaSc, sOut, "APP_MONEY_DATE")
   f109_data.SET_APP_MONEY_AMT = SASDGetValue(gSaSc, sOut, "APP_MONEY_AMT")
   f109_data.SET_ADVANCE_PERCENT = SASDGetValue(gSaSc, sOut, "ADVANCE_PERCENT")
   f109_data.SET_ADVANCE_AMT = SASDGetValue(gSaSc, sOut, "ADVANCE_AMT")
   f109_data.SET_ALLOCATE_DOC_NO = SASDGetValue(gSaSc, sOut, "ALLOCATE_DOC_NO")
   f109_data.SET_ALLOCATE_DOC_DATE = SASDGetValue(gSaSc, sOut, "ALLOCATE_DOC_DATE")
   f109_data.SET_COMPOUND_YEAR_FROM = SASDGetValue(gSaSc, sOut, "COMPOUND_YEAR_FROM")
   f109_data.SET_COMPOUND_YEAR_TO = SASDGetValue(gSaSc, sOut, "COMPOUND_YEAR_TO")
   f109_data.SET_APPR_COMPOUND_NO = SASDGetValue(gSaSc, sOut, "APPR_COMPOUND_NO")
   f109_data.SET_APPR_COMPOUND_DATE = SASDGetValue(gSaSc, sOut, "APPR_COMPOUND_DATE")
   f109_data.SET_APPR_COMPOUND_AMT = SASDGetValue(gSaSc, sOut, "APPR_COMPOUND_AMT")
   f109_data.SET_BAIL_AMT = SASDGetValue(gSaSc, sOut, "BAIL_AMT")
   f109_data.SET_BAIL_TYPE = SASDGetValue(gSaSc, sOut, "BAIL_TYPE")
   f109_data.SET_CASH_DESC = SASDGetValue(gSaSc, sOut, "CASH_DESC")
   f109_data.SET_BAIL_OTHER_DESC = SASDGetValue(gSaSc, sOut, "BAIL_OTHER_DESC")
   f109_data.SET_INSUR_PERCENT = SASDGetValue(gSaSc, sOut, "INSUR_PERCENT")
   f109_data.SET_FINE_PERCENT = SASDGetValue(gSaSc, sOut, "FINE_PERCENT")
   f109_data.SET_START_BARGAIN_DATE = SASDGetValue(gSaSc, sOut, "START_BARGAIN_DATE")
   f109_data.SET_END_BARGAIN_DATE = SASDGetValue(gSaSc, sOut, "END_BARGAIN_DATE")
   f109_data.SET_CONSIGN_PERIOD = SASDGetValue(gSaSc, sOut, "CONSIGN_PERIOD")
   f109_data.SET_CONSIGN_PERIOD_TYPE = SASDGetValue(gSaSc, sOut, "CONSIGN_PERIOD_TYPE")
   f109_data.SET_CREATE_NAME = SASDGetValue(gSaSc, sOut, "CREATE_NAME")
   f109_data.SET_CREATE_POS = SASDGetValue(gSaSc, sOut, "CREATE_POS")

   Rowcount = val(gSaSc.SASDGetValue(sOut, "D_REC_COUNT"))
   colCount = val(gSaSc.SASDGetValue(sOut, "D_COL_COUNT"))

   f109_data.SET_REC_COUNT_D = Rowcount

   Set clsPipe = New clsPipeData
   If Rowcount > 0 Then

      If Not clsPipe.init(gSaSc, ColumnPipe, Rowcount, colCount, sOut) Then
         GoTo BEFORE_EXIT
      End If

      Call clsPipe.SetValue(REPEMSFB05_DETAIL.COL_PRICE, "PRICE")
      Call clsPipe.SetValue(REPEMSFB05_DETAIL.COL_QUANTITY, "QUANTITY")
      Call clsPipe.SetValue(REPEMSFB05_DETAIL.COL_TOT_PRICE, "TOT_PRICE")

      Set CARRAY = New CgrdArray
      Call CARRAY.init(colCount)
      ReDim pdata(colCount) As String
      For i = 0 To Rowcount - 1
         For j = 0 To colCount - 1
            pdata(j) = clsPipe.GetValue(j)
         Next

         If Not CARRAY.Add(pdata) Then
            GoTo BEFORE_EXIT
         End If
      Next

      f109_data.SET_F109_ARRAY_D = CARRAY
   End If
   
   RepEMSFB05 = True
       
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Call gErrhandler.LogError(MODULE_NAME, "RepEMSFB05")
   Err.Raise gErrhandler.LastErrNo, "RepEMSFB05", gErrhandler.LastErrMsg
End Function

Private Function AddVarForInsUpd(ByRef sIn, f109_data As clsF109_DTO) As Boolean
On Error GoTo ErrHandle
    
   AddVarForInsUpd = False

   Dim partType As String
   Dim totalAmt As Double
   Dim blnExcVat
   
   totalAmt = val(f109_data.GET_TOTAL_AMT)
   If f109_data.GET_VAT_TYPE = gVatType.ExcVat Then blnExcVat = True
   
   If blnExcVat Then
      totalAmt = totalAmt + val(f109_data.GET_TOTAL_AMT_VAT)
   End If
   
   If Not SASDAddVar(gSaSc, sIn, "PART_TYPE", gCurrAppPartType) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, sIn, "F109_NO", f109_data.GET_F109_NO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "F109_DATE", f109_data.GET_F109_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "SUPPLIER_ID", f109_data.GET_SUPPLIER_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "START_BARGAIN_DATE", f109_data.GET_START_BARGAIN_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "END_BARGAIN_DATE", f109_data.GET_END_BARGAIN_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "CONSIGN_LOC", f109_data.GET_CONSIGN_LOC) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "CONSIGN_PERIOD", f109_data.GET_CONSIGN_PERIOD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "CONSIGN_PERIOD_TYPE", f109_data.GET_CONSIGN_PERIOD_TYPE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "FINISH_CONSIGN_DATE", f109_data.GET_FINISH_CONSIGN_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "TOTAL_AMT", CStr(totalAmt)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "TOTAL_QUANTITY", f109_data.GET_TOTAL_QUANTITY) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "TOTAL_VAT_AMT", f109_data.GET_TOTAL_AMT_VAT) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, sIn, "EXP_BUDGET_YEAR", f109_data.GET_EXP_BUDGET_YEAR) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "HIGHWAY_NO", f109_data.GET_HIGHWAY_NO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "HIGHWAY_NAME", f109_data.GET_HIGHWAY_NAME) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "HIGHWAY_AMT", f109_data.GET_HIGHWAY_AMT) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "APP_MONEY_NO", f109_data.GET_APP_MONEY_NO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "APP_MONEY_DATE", f109_data.GET_APP_MONEY_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "APP_MONEY_AMT", f109_data.GET_APP_MONEY_AMT) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "ALLOCATE_DOC_NO", f109_data.GET_ALLOCATE_DOC_NO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "ALLOCATE_DOC_DATE", f109_data.GET_ALLOCATE_DOC_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "COMPOUND_FLAG", f109_data.GET_COMPOUND_FLAG) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "COMPOUND_YEAR_FROM", f109_data.GET_COMPOUND_YEAR_FROM) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "COMPOUND_YEAR_TO", f109_data.GET_COMPOUND_YEAR_TO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "APPR_COMPOUND_NO", f109_data.GET_APPR_COMPOUND_NO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "APPR_COMPOUND_DATE", f109_data.GET_APPR_COMPOUND_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "APPR_COMPOUND_AMT", f109_data.GET_APPR_COMPOUND_AMT) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, sIn, "BAIL_TYPE", f109_data.GET_BAIL_TYPE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "BAIL_PERCENT", f109_data.GET_BAIL_PERCENT) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "BAIL_AMT", f109_data.GET_BAIL_AMT) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "CASH_DESC", f109_data.GET_CASH_DESC) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "BANK_NAME", f109_data.GET_BANK_NAME) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "CHEQUE_NO", f109_data.GET_CHEQUE_NO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "CHEQUE_DATE", f109_data.GET_CHEQUE_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "CHEQUE_AMT", f109_data.GET_CHEQUE_AMT) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "BAIL_BANK_NAME", f109_data.GET_BAIL_BANK_NAME) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "BAIL_BB_NAME", f109_data.GET_BAIL_BB_NAME) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "BAIL_BB_NO", f109_data.GET_BAIL_BB_NO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "BAIL_BB_BRANCH", f109_data.GET_BAIL_BB_BRANCH) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "BAIL_BB_DATE", f109_data.GET_BAIL_BB_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "BAIL_OTHER_DESC", f109_data.GET_BAIL_OTHER_DESC) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "FINE_PERCENT", f109_data.GET_FINE_PERCENT) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "FINE_PERDAY", f109_data.GET_FINE_PERDAY) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "FINE_DESC", f109_data.GET_FINE_DESC) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, sIn, "PAY_TYPE", ConvertPayType(f109_data.GET_PAY_TYPE)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "INSUR_PERCENT", f109_data.GET_INSUR_PERCENT) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "INSUR_AMT", f109_data.GET_INSUR_AMT) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "CASH_TYPE", f109_data.GET_CASH_TYPE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "PAY_PERIOD", f109_data.GET_PAY_PERIOD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "ADVANCE_PERCENT", f109_data.GET_ADVANCE_PERCENT) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "ADVANCE_AMT", f109_data.GET_ADVANCE_AMT) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "ADVANCE_PERIOD", f109_data.GET_ADVANCE_PERIOD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "OTHER_DESC", f109_data.GET_OTHER_DESC) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "CASH_BANK_NAME", f109_data.GET_CASH_BANK_NAME) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "BRANCH_NAME", f109_data.GET_BRANCH_NAME) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "CASH_BB_NAME", f109_data.GET_CASH_BB_NAME) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "CASH_BB_NO", f109_data.GET_CASH_BB_NO) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, sIn, "APPROVE_NAME", f109_data.GET_APPROVE_NAME) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "APPROVE_POS", f109_data.GET_APPROVE_POS) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "APPROVE_DATE", f109_data.GET_APPROVE_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "CREATE_NAME", f109_data.GET_CREATE_NAME) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "CREATE_POS", f109_data.GET_CREATE_POS) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "BUYER_NAME", f109_data.GET_BUYER_NAME) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "BUYER_POS", f109_data.GET_BUYER_POS) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "ATTESTOR_BUYER_NAME", f109_data.GET_ATTESTOR_BUYER_NAME) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "ATTESTOR_BUYER_POS", f109_data.GET_ATTESTOR_BUYER_POS) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "VENDER_NAME", f109_data.GET_VENDER_NAME) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "VENDER_POS", f109_data.GET_VENDER_POS) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "ATTESTOR_VENDER_NAME", f109_data.GET_ATTESTOR_VENDER_NAME) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "ATTESTOR_VENDER_POS", f109_data.GET_ATTESTOR_VENDER_POS) Then GoTo BEFORE_EXIT
   
   Select Case gCurrAppPartType
      Case gAppType.App_Part_Type_E
         If Not SASDAddVar(gSaSc, sIn, "E_REC_COUNT", f109_data.GET_REC_COUNT_D) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSaSc, sIn, "E_PRICE", f109_data.GET_PRICE) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSaSc, sIn, "E_PC_COUNTRY", f109_data.GET_PC_COUNTRY) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSaSc, sIn, "E_EQ_MAKE_CODE", f109_data.GET_EQ_MAKE_CODE) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSaSc, sIn, "E_EQ_MODEL_CODE", f109_data.GET_EQ_MODEL_CODE) Then GoTo BEFORE_EXIT

      Case gAppType.App_Part_Type_P
         If Not SASDAddVar(gSaSc, sIn, "P_REC_COUNT", f109_data.GET_REC_COUNT_D) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSaSc, sIn, "P_PRICE", f109_data.GET_PRICE) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSaSc, sIn, "P_PC_COUNTRY", f109_data.GET_PC_COUNTRY) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSaSc, sIn, "P_OFF_EQ_PROPERTY", f109_data.GET_OFF_EQ_PROPERTY) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSaSc, sIn, "P_OFF_EQ_MODEL", f109_data.GET_OFF_EQ_MODEL) Then GoTo BEFORE_EXIT
      
      Case gAppType.App_Part_Type_S
         If Not SASDAddVar(gSaSc, sIn, "S_REC_COUNT", f109_data.GET_REC_COUNT_D) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSaSc, sIn, "S_PRICE", f109_data.GET_PRICE) Then GoTo BEFORE_EXIT
   End Select
   
   If Not SASDAddVar(gSaSc, sIn, "N_REC_COUNT", f109_data.GET_REC_COUNT_N) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "N_PERIOD_NO", f109_data.GET_PERIOD_NO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "N_PERIOD_AMT", f109_data.GET_PERIOD_AMT) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "N_MINUS_INSUR_AMT", f109_data.GET_MINUS_INSUR_AMT) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "N_TOTAL_AMT", f109_data.GET_TOTAL_AMT_N) Then GoTo BEFORE_EXIT
   
   AddVarForInsUpd = True
    
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddVarForInsUpd")
   Err.Raise gErrhandler.LastErrNo, "AddVarForInsUpd", gErrhandler.LastErrMsg
End Function

Private Function ConvertPayType(ByVal PayType As String, Optional ByVal isOutPut As Boolean = False) As String
On Error GoTo ErrHandle
   
   Select Case PayType
      Case PAY_TYPE_FULL
         PayType = IIf(isOutPut, PAY_TYPE_FULL, E11_PAY_TYPE_FULL)
      
      Case PAY_TYPE_PERIOD
         PayType = IIf(isOutPut, PAY_TYPE_PERIOD, E11_PAY_TYPE_PERIOD)
      
      Case E11_PAY_TYPE_FULL
         PayType = PAY_TYPE_FULL
      
      Case E11_PAY_TYPE_PERIOD
         PayType = PAY_TYPE_PERIOD
   End Select
   
   ConvertPayType = PayType
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ConvertPayType")
   Err.Raise gErrhandler.LastErrNo, "ConvertPayType", gErrhandler.LastErrMsg
End Function

Private Sub Class_Initialize()
On Error GoTo ErrHandle
    
   Set e1_service = New clsE1Service_DAO
   Set e1_data = New clsE1Service_DTO
   
   Set e6_service = New clsE6Service_DAO
   Set e6_supplier = New clsE6Service_DTO
    
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Class_Initialize")
   Err.Raise gErrhandler.LastErrNo, "Class_Initialize", gErrhandler.LastErrMsg
End Sub

Private Sub Class_Terminate()
On Error GoTo ErrHandle
    
   Set e1_service = Nothing
   Set e1_data = Nothing
   
   Set e6_service = Nothing
   Set e6_supplier = Nothing
    
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Class_Terminate")
   Err.Raise gErrhandler.LastErrNo, "Class_Terminate", gErrhandler.LastErrMsg
End Sub
