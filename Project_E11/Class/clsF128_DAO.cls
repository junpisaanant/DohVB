VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsF128_DAO"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Private Const MODULE_NAME As String = "clsF128"

Private serviceName As String

Private e1_service As clsE1Service_DAO
Private e1_data As clsE1Service_DTO
Private e6_service As clsE6Service_DAO
Private e6_supplier As clsE6Service_DTO

Private f109_service As clsF109_DAO
Private f109_data As clsF109_DTO

Private Enum LIST_F128
   COL_F128_ID = 0
   COL_F128_NO
   COL_F128_DATE
   COL_SUBJECT
   COL_F101_NO
   COL_SUPPLIER_NAME
   COL_TOT_AMTOUNT
   COL_COUNT
End Enum

Public Enum GET_F128
   COL_F128_ORDER_NO = 0
   COL_QUANTITY
   COL_UNIT_NAME
   COL_PRICE
   COL_COUNT
End Enum

Public Enum GET_F128_E
   COL_F128_D_ID = GET_F128.COL_COUNT
   COL_F101_D_ID
   COL_ORDER_DETAIL
   COL_UNIT_ID
   COL_PC_COUNTRY
   COL_EQ_TYPE_CODE
   COL_EQ_TYPE_NAME
   COL_EQ_MAKE_CODE
   COL_EQ_MAKE_NAME
   COL_EQ_MODEL_CODE
   COL_EQ_MODEL_NAME
   COL_COUNT
End Enum

Public Enum GET_F128_P
   COL_F128_P_ID = GET_F128.COL_COUNT
   COL_F101_P_ID
   COL_ORDER_DETAIL
   COL_UNIT_ID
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

Public Enum GET_F128_S
   COL_F128_S_ID = GET_F128.COL_COUNT
   COL_F101_S_ID
   COL_OFF_EQ_ID
   COL_SERVICE_DESC
   COL_SERVICE_DESC_INS
   COL_COUNT
End Enum

Public Enum REPEMSFB08_DETAIL
   COL_ORDER_NO = 0
   COL_QUANTITY
   COL_UNIT_NAME
   COL_ORDER_DETAIL
   COL_PRICE
   COL_TOT_PRICE
   COL_REMARK_S
   COL_COUNT
End Enum

Public Enum REPEMSFB10_DETAIL
   COL_ORDER_NO = 0
   COL_GPSC_CODE
   COL_DETAIL
   COL_QUANTITY
   COL_UNIT_NAME
   COL_PRICE
   COL_TOT_PRICE_NOVAT
   COL_VAT_TYPE
   COL_VAT_RATE
   COL_VAT_AMT
   COL_TOT_PRICE
   COL_COUNT
End Enum

Public Function GetEquipMake(eq_make_code As String, f128_data As clsF128_DTO) As Boolean
On Error GoTo ErrHandle
   
   GetEquipMake = False
   
   If f128_data Is Nothing Then GoTo BEFORE_EXIT
   
   e1_data.SET_EQ_MAKE_CODE = eq_make_code
   
   If Not e1_service.GetEquipMake(e1_data) Then GoTo BEFORE_EXIT
   
   f128_data.SET_EQ_MAKE_CODE = e1_data.GET_EQ_MAKE_CODE
   f128_data.SET_EQ_MAKE_NAME = e1_data.GET_EQ_MAKE_NAME
   
   GetEquipMake = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetEquipMake")
   Err.Raise gErrhandler.LastErrNo, "GetEquipMake", gErrhandler.LastErrMsg
End Function

Public Function GetEquipModel(eq_make_code As String, eq_model_code As String, f128_data As clsF128_DTO) As Boolean
On Error GoTo ErrHandle
   
   GetEquipModel = False
   
   If f128_data Is Nothing Then GoTo BEFORE_EXIT
   
   e1_data.SET_EQ_MAKE_CODE = eq_make_code
   e1_data.SET_EQ_MODEL_CODE = eq_model_code
   
   If Not e1_service.GetEquipModel(e1_data) Then GoTo BEFORE_EXIT
   
   f128_data.SET_EQ_MODEL_CODE = e1_data.GET_EQ_MODEL_CODE
   f128_data.SET_EQ_MODEL_NAME = e1_data.GET_EQ_MODEL_NAME
   
   GetEquipModel = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetEquipModel")
   Err.Raise gErrhandler.LastErrNo, "GetEquipMake", gErrhandler.LastErrMsg
End Function

Public Function GetSupplier(supplierCode As String, f128_data As clsF128_DTO) As Boolean
On Error GoTo ErrHandle
    
   GetSupplier = False
   
   If f128_data Is Nothing Then GoTo BEFORE_EXIT
   
   e6_supplier.SET_SUPPLIER_CODE = supplierCode
   
   If Not e6_service.GetSupplier(e6_supplier) Then GoTo BEFORE_EXIT
   f128_data.SET_SUPPLIER_ID = e6_supplier.GET_SUPPLIER_ID
   f128_data.SET_SUPPLIER_CODE = e6_supplier.GET_SUPPLIER_CODE
   f128_data.SET_SUPPLIER_NAME = e6_supplier.GET_SUPPLIER_NAME
   f128_data.SET_ADDRESS = e6_supplier.GET_ADDRESS
   
   GetSupplier = True
       
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetSupplier")
   Err.Raise gErrhandler.LastErrNo, "GetSupplier", gErrhandler.LastErrMsg
End Function

Public Function GetRefF101(ByVal f101_no As String, f128_data As clsF128_DTO) As Boolean
On Error GoTo ErrHandle
    
   GetRefF101 = False
   
   If f128_data Is Nothing Then GoTo BEFORE_EXIT
   
   f109_data.SET_F101_NO = f101_no
   
   If Not f109_service.GetRefF101(f109_data) Then GoTo BEFORE_EXIT
   
   f128_data.SET_F101_ID = f109_data.GET_F101_ID
   f128_data.SET_F101_NO = f109_data.GET_F101_NO
   f128_data.SET_F101_DATE = f109_data.GET_F101_DATE
   f128_data.SET_CONSIGN_PERIOD = f109_data.GET_EXPECT_DATE
   f128_data.SET_CONSIGN_PERIOD_TYPE = f109_data.GET_EXPECT_DATE_TYPE
   f128_data.SET_CONSIGN_DATE_FR = f109_data.GET_EXPECT_DATE_FR
   f128_data.SET_CONSIGN_DATE_TO = f109_data.GET_EXPECT_DATE_TO
   f128_data.SET_VAT_TYPE = f109_data.GET_VAT_TYPE
   f128_data.SET_VAT_RATE = f109_data.GET_VAT_RATE
   f128_data.SET_PROCURE_METHOD = f109_data.GET_PROCURE_METHOD
   f128_data.SET_SUPPLIER_ID = f109_data.GET_SUPPLIER_ID
   f128_data.SET_SUPPLIER_CODE = f109_data.GET_SUPPLIER_CODE
   f128_data.SET_SUPPLIER_NAME = f109_data.GET_SUPPLIER_NAME
   f128_data.SET_ADDRESS = f109_data.GET_ADDRESS
   f128_data.SET_TOT_AMOUNT = f109_data.GET_TOTAL_AMT
   f128_data.SET_VAT_TYPE = f109_data.GET_VAT_TYPE
   f128_data.SET_VAT_RATE = f109_data.GET_VAT_RATE
   f128_data.SET_VAT_AMOUNT = f109_data.GET_VAT_AMT
   f128_data.SET_F122_R_ID = f109_data.GET_F122_R_ID
   f128_data.SET_TENDER_R_ID = f109_data.GET_TENDER_R_ID
   f128_data.SET_F128_ARRAY_D = f109_data.GET_F109_ARRAY_D

   GetRefF101 = True
       
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetRefF101")
   Err.Raise gErrhandler.LastErrNo, "GetRefF101", gErrhandler.LastErrMsg
End Function

Public Function LstF128(ByVal serviceOption As Integer, f128_data As clsF128_DTO) As Boolean
On Error GoTo ErrHandle
    
   LstF128 = False
   
   If f128_data Is Nothing Then GoTo BEFORE_EXIT
   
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
   
   serviceName = "E11_LstF128"
   
   sIn = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, sIn) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "ORG_ID", gUser.org_id) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "PART_TYPE", gCurrAppPartType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "SERVICE_OPTION", serviceOption) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "F101_NO", f128_data.GET_F101_NO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "F128_NO", f128_data.GET_F128_NO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "F128_DATE_FR", f128_data.GET_F128_DATE_FR) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "F128_DATE_TO", f128_data.GET_F128_DATE_TO) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, serviceName, sIn, sOut) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, sOut, retCode, retMsg, True) Then GoTo BEFORE_EXIT
   
   Rowcount = gSaSc.SASDGetValue(sOut, "RECORD_COUNT")
   colCount = gSaSc.SASDGetValue(sOut, "COL_COUNT")

   f128_data.SET_REC_COUNT = Rowcount
   
   Set clsPipe = New clsPipeData
   If Rowcount > 0 Then
           
      If Not clsPipe.init(gSaSc, ColumnPipe, Rowcount, colCount, sOut) Then
         GoTo BEFORE_EXIT
      End If
      
      Call clsPipe.SetValue(LIST_F128.COL_F128_ID, "F128_ID")
      Call clsPipe.SetValue(LIST_F128.COL_F128_NO, "F128_NO")
      Call clsPipe.SetValue(LIST_F128.COL_F128_DATE, "F128_DATE")
      Call clsPipe.SetValue(LIST_F128.COL_SUBJECT, "SUBJECT")
      Call clsPipe.SetValue(LIST_F128.COL_F101_NO, "F101_NO")
      Call clsPipe.SetValue(LIST_F128.COL_SUPPLIER_NAME, "SUPPLIER_NAME")
      Call clsPipe.SetValue(LIST_F128.COL_TOT_AMTOUNT, "TOT_AMTOUNT")
         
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
         
      f128_data.SET_F128_ARRAY_D = CARRAY
   End If
   
   LstF128 = True
       
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Call gErrhandler.LogError(MODULE_NAME, "LstF128")
   Err.Raise gErrhandler.LastErrNo, "LstF128", gErrhandler.LastErrMsg
End Function

Public Function DelF128(f128_data As clsF128_DTO) As Boolean
On Error GoTo ErrHandle
    
   DelF128 = False
   
   If f128_data Is Nothing Then GoTo BEFORE_EXIT
   
   Dim retMsg As String
   Dim sIn As Long
   Dim sOut As Long
   Dim retCode As Long

   serviceName = "E11_DelF128"
   
   sIn = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, sIn) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "F128_ID", f128_data.GET_F128_ID) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, serviceName, sIn, sOut) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Delete(gSaSc, sOut, retCode, retMsg, True) Then GoTo BEFORE_EXIT
   
   DelF128 = True
       
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Call gErrhandler.LogError(MODULE_NAME, "DelF128")
   Err.Raise gErrhandler.LastErrNo, "DelF128", gErrhandler.LastErrMsg
End Function

Public Function GetF128(f128_data As clsF128_DTO) As Boolean
On Error GoTo ErrHandle
    
   GetF128 = False
   
   If f128_data Is Nothing Then GoTo BEFORE_EXIT
   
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
   serviceName = "E11_GetF128"
   
   sIn = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, sIn) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "F128_NO", f128_data.GET_F128_NO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "ORG_ID", gUser.org_id) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "PART_TYPE", gCurrAppPartType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "BUDGET_TYPE", gCurrBudgetType) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, serviceName, sIn, sOut) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, sOut, retCode, retMsg, True) Then GoTo BEFORE_EXIT
   
   f128_data.SET_F128_ID = gSaSc.SASDGetValue(sOut, "F128_ID")
   f128_data.SET_F128_NO = gSaSc.SASDGetValue(sOut, "F128_NO")
   f128_data.SET_F128_DATE = gSaSc.SASDGetValue(sOut, "F128_DATE")
   f128_data.SET_F101_ID = gSaSc.SASDGetValue(sOut, "F101_ID")
   f128_data.SET_F101_NO = gSaSc.SASDGetValue(sOut, "F101_NO")
   f128_data.SET_F101_DATE = gSaSc.SASDGetValue(sOut, "F101_DATE")
   f128_data.SET_AUTH_NAME = gSaSc.SASDGetValue(sOut, "AUTH_NAME")
   f128_data.SET_AUTH_POS = gSaSc.SASDGetValue(sOut, "AUTH_POS")
   f128_data.SET_DOC_STATUS = gSaSc.SASDGetValue(sOut, "DOC_STATUS")
   f128_data.SET_PAY_TYPE = gSaSc.SASDGetValue(sOut, "PAY_TYPE")
   f128_data.SET_CONSIGN_LOC = gSaSc.SASDGetValue(sOut, "CONSIGN_LOC")
   f128_data.SET_CONSIGN_PERIOD = gSaSc.SASDGetValue(sOut, "CONSIGN_PERIOD")
   f128_data.SET_CONSIGN_PERIOD_TYPE = gSaSc.SASDGetValue(sOut, "CONSIGN_PERIOD_TYPE")
   f128_data.SET_REF_DESC = gSaSc.SASDGetValue(sOut, "REF_DESC")
   f128_data.SET_CONSIGN_DATE_FR = gSaSc.SASDGetValue(sOut, "CONSIGN_DATE_FR")
   f128_data.SET_CONSIGN_DATE_TO = gSaSc.SASDGetValue(sOut, "CONSIGN_DATE_TO")
   f128_data.SET_FINE_PERCENT = gSaSc.SASDGetValue(sOut, "FINE_PERCENT")
   f128_data.SET_FINE_PERDAY = gSaSc.SASDGetValue(sOut, "FINE_PERDAY")
   f128_data.SET_DESC1 = gSaSc.SASDGetValue(sOut, "DESC1")
   f128_data.SET_DESC2 = gSaSc.SASDGetValue(sOut, "DESC2")
   f128_data.SET_REMARK1 = gSaSc.SASDGetValue(sOut, "REMARK1")
   f128_data.SET_REMARK2 = gSaSc.SASDGetValue(sOut, "REMARK2")
   f128_data.SET_REMARK3 = gSaSc.SASDGetValue(sOut, "REMARK3")
   f128_data.SET_REMARK4 = gSaSc.SASDGetValue(sOut, "REMARK4")
   f128_data.SET_VAT_TYPE = gSaSc.SASDGetValue(sOut, "VAT_TYPE")
   f128_data.SET_VAT_RATE = gSaSc.SASDGetValue(sOut, "VAT_RATE")
   f128_data.SET_VAT_AMOUNT = gSaSc.SASDGetValue(sOut, "VAT_AMOUNT")
   f128_data.SET_TOT_AMOUNT = gSaSc.SASDGetValue(sOut, "TOT_AMOUNT")
   f128_data.SET_TOT_AMOUNT_NOVAT = gSaSc.SASDGetValue(sOut, "TOT_AMOUNT_NOVAT")
   f128_data.SET_GFMIS_ACC_NO = gSaSc.SASDGetValue(sOut, "GFMIS_ACC_NO")
   f128_data.SET_GFMIS_ACC_NAME = gSaSc.SASDGetValue(sOut, "GFMIS_ACC_NAME")
   f128_data.SET_GFMIS_BANK_NAME = gSaSc.SASDGetValue(sOut, "GFMIS_BANK_NAME")
   
   f128_data.SET_SUPPLIER_ID = gSaSc.SASDGetValue(sOut, "SUPPLIER_ID")
   f128_data.SET_SUPPLIER_CODE = gSaSc.SASDGetValue(sOut, "SUPPLIER_CODE")
   f128_data.SET_SUPPLIER_NAME = gSaSc.SASDGetValue(sOut, "SUPPLIER_NAME")
   f128_data.SET_ADDRESS = gSaSc.SASDGetValue(sOut, "SUPPLIER_ADDR")
   f128_data.SET_F122_R_ID = gSaSc.SASDGetValue(sOut, "F122_R_ID")
   f128_data.SET_TENDER_R_ID = gSaSc.SASDGetValue(sOut, "TENDER_R_ID")
   
   f128_data.SET_CREATE_USER = gSaSc.SASDGetValue(sOut, "CREATE_USER")
   f128_data.SET_CREATE_DATETIME = gSaSc.SASDGetValue(sOut, "CREATE_DATETIME")
   f128_data.SET_UPDATE_USER = gSaSc.SASDGetValue(sOut, "UPDATE_USER")
   f128_data.SET_UPDATE_DATETIME = gSaSc.SASDGetValue(sOut, "UPDATE_DATETIME")
   
   Rowcount = gSaSc.SASDGetValue(sOut, partType & "REC_COUNT")
   colCount = gSaSc.SASDGetValue(sOut, "COL_COUNT")

   f128_data.SET_REC_COUNT_D = Rowcount
   
   Set clsPipe = New clsPipeData
   If Rowcount > 0 Then
           
      If Not clsPipe.init(gSaSc, ColumnPipe, Rowcount, colCount, sOut) Then
         GoTo BEFORE_EXIT
      End If
      
      Call clsPipe.SetValue(GET_F128.COL_F128_ORDER_NO, partType & "F128_ORDER_NO")
      Call clsPipe.SetValue(GET_F128.COL_QUANTITY, partType & "QUANTITY")
      Call clsPipe.SetValue(GET_F128.COL_UNIT_NAME, partType & "UNIT_NAME")
      Call clsPipe.SetValue(GET_F128.COL_PRICE, partType & "PRICE")
      
      Select Case gCurrAppPartType
         Case gAppType.App_Part_Type_E
            Call clsPipe.SetValue(GET_F128_E.COL_F128_D_ID, partType & "F128_D_ID")
            Call clsPipe.SetValue(GET_F128_E.COL_F101_D_ID, partType & "F101_D_ID")
            Call clsPipe.SetValue(GET_F128_E.COL_ORDER_DETAIL, partType & "ORDER_DETAIL")
            Call clsPipe.SetValue(GET_F128_E.COL_UNIT_ID, partType & "UNIT_ID")
            Call clsPipe.SetValue(GET_F128_E.COL_PC_COUNTRY, partType & "PC_COUNTRY")
            Call clsPipe.SetValue(GET_F128_E.COL_EQ_TYPE_CODE, partType & "EQ_TYPE_CODE")
            Call clsPipe.SetValue(GET_F128_E.COL_EQ_TYPE_NAME, partType & "EQ_TYPE_NAME")
            Call clsPipe.SetValue(GET_F128_E.COL_EQ_MAKE_CODE, partType & "EQ_MAKE_CODE")
            Call clsPipe.SetValue(GET_F128_E.COL_EQ_MAKE_NAME, partType & "EQ_MAKE_NAME")
            Call clsPipe.SetValue(GET_F128_E.COL_EQ_MODEL_CODE, partType & "EQ_MODEL_CODE")
            Call clsPipe.SetValue(GET_F128_E.COL_EQ_MODEL_NAME, partType & "EQ_MODEL_NAME")
         
         Case gAppType.App_Part_Type_P
            Call clsPipe.SetValue(GET_F128_P.COL_F128_P_ID, partType & "F128_P_ID")
            Call clsPipe.SetValue(GET_F128_P.COL_F101_P_ID, partType & "F101_P_ID")
            Call clsPipe.SetValue(GET_F128_P.COL_ORDER_DETAIL, partType & "ORDER_DETAIL")
            Call clsPipe.SetValue(GET_F128_P.COL_UNIT_ID, partType & "UNIT_ID")
            Call clsPipe.SetValue(GET_F128_P.COL_PC_COUNTRY, partType & "PC_COUNTRY")
            Call clsPipe.SetValue(GET_F128_P.COL_OFF_EQ_TYPE_CODE, partType & "OFF_EQ_TYPE_CODE")
            Call clsPipe.SetValue(GET_F128_P.COL_OFF_EQ_TYPE_NAME, partType & "OFF_EQ_TYPE_NAME")
            Call clsPipe.SetValue(GET_F128_P.COL_ASSET_OFF_EQ_ID, partType & "ASSET_OFF_EQ_ID")
            Call clsPipe.SetValue(GET_F128_P.COL_ASSET_OFF_EQ_CODE, partType & "ASSET_OFF_EQ_CODE")
            Call clsPipe.SetValue(GET_F128_P.COL_ASSET_OFF_EQ_NAME, partType & "ASSET_OFF_EQ_NAME")
            Call clsPipe.SetValue(GET_F128_P.COL_OFF_EQ_PROPERTY, partType & "OFF_EQ_PROPERTY")
            Call clsPipe.SetValue(GET_F128_P.COL_OFF_EQ_MODEL, partType & "OFF_EQ_MODEL")
      
         Case gAppType.App_Part_Type_S
            Call clsPipe.SetValue(GET_F128_S.COL_F128_S_ID, partType & "F128_S_ID")
            Call clsPipe.SetValue(GET_F128_S.COL_F101_S_ID, partType & "F101_S_ID")
            Call clsPipe.SetValue(GET_F128_S.COL_OFF_EQ_ID, partType & "OFF_EQ_ID")
            Call clsPipe.SetValue(GET_F128_S.COL_SERVICE_DESC, partType & "SERVICE_DESC")
            Call clsPipe.SetValue(GET_F128_S.COL_SERVICE_DESC_INS, partType & "SERVICE_DESC_INS")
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
         
      f128_data.SET_F128_ARRAY_D = CARRAY
   End If
   
   GetF128 = True
       
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Call gErrhandler.LogError(MODULE_NAME, "GetF128")
   Err.Raise gErrhandler.LastErrNo, "GetF128", gErrhandler.LastErrMsg
End Function

Public Function InsF128(f128_data As clsF128_DTO) As Boolean
On Error GoTo ErrHandle
    
   InsF128 = False
   
   If f128_data Is Nothing Then GoTo BEFORE_EXIT
   
   Dim retMsg As String
   Dim sIn As Long
   Dim sOut As Long
   Dim retCode As Long
   Dim partType As String

   serviceName = "E11_InsF128"
   
   sIn = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, sIn) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, sIn, "ORG_ID", gUser.org_id) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "BUDGET_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "PART_TYPE", gCurrAppPartType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "F122_R_ID", f128_data.GET_F122_R_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "TENDER_R_ID", f128_data.GET_TENDER_R_ID) Then GoTo BEFORE_EXIT
   
   If Not AddVarForInsUpd(sIn, f128_data) Then GoTo BEFORE_EXIT
   
   partType = gCurrAppPartType & "_"
   
   If Not SASDAddVar(gSaSc, sIn, partType & "F128_ORDER_NO", f128_data.GET_F128_ORDER_NO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, partType & "QUANTITY", f128_data.GET_QUANTITY) Then GoTo BEFORE_EXIT
   
   Select Case gCurrAppPartType
      Case gAppType.App_Part_Type_E
         If Not SASDAddVar(gSaSc, sIn, "E_F101_D_ID", f128_data.GET_F101_D_ID) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSaSc, sIn, "E_ORDER_DETAIL", f128_data.GET_ORDER_DETAIL) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSaSc, sIn, "E_UNIT_ID", f128_data.GET_UNIT_ID) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSaSc, sIn, "E_EQ_TYPE_CODE", f128_data.GET_EQ_TYPE_CODE) Then GoTo BEFORE_EXIT
         
      Case gAppType.App_Part_Type_P
         If Not SASDAddVar(gSaSc, sIn, "P_F101_P_ID", f128_data.GET_F101_D_ID) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSaSc, sIn, "P_ORDER_DETAIL", f128_data.GET_ORDER_DETAIL) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSaSc, sIn, "P_UNIT_ID", f128_data.GET_UNIT_ID) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSaSc, sIn, "P_ASSET_OFF_EQ_ID", f128_data.GET_ASSET_OFF_EQ_ID) Then GoTo BEFORE_EXIT
         
      Case gAppType.App_Part_Type_S
         If Not SASDAddVar(gSaSc, sIn, "S_F101_S_ID", f128_data.GET_F101_D_ID) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSaSc, sIn, "S_UNIT", f128_data.GET_UNIT_NAME) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSaSc, sIn, "S_SERVICE_DESC", f128_data.GET_SERVICE_DESC_INS) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSaSc, sIn, "S_OFF_EQ_ID", f128_data.GET_OFF_EQ_ID) Then GoTo BEFORE_EXIT
   End Select
   
   If Not CallService(gSaSc, serviceName, sIn, sOut) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Insert(gSaSc, sOut, retCode, retMsg, True) Then GoTo BEFORE_EXIT
   
   InsF128 = True
       
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Call gErrhandler.LogError(MODULE_NAME, "InsF128")
   Err.Raise gErrhandler.LastErrNo, "InsF128", gErrhandler.LastErrMsg
End Function

Public Function UpdF128(f128_data As clsF128_DTO) As Boolean
On Error GoTo ErrHandle
    
   UpdF128 = False
   
   If f128_data Is Nothing Then GoTo BEFORE_EXIT
   
   Dim retMsg As String
   Dim sIn As Long
   Dim sOut As Long
   Dim retCode As Long

   serviceName = "E11_UpdF128"
   
   sIn = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, sIn) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "F128_ID", f128_data.GET_F128_ID) Then GoTo BEFORE_EXIT
   
   If Not AddVarForInsUpd(sIn, f128_data) Then GoTo BEFORE_EXIT
   
   Select Case gCurrAppPartType
      Case gAppType.App_Part_Type_E
         If Not SASDAddVar(gSaSc, sIn, "E_F128_D_ID", f128_data.GET_F128_D_ID) Then GoTo BEFORE_EXIT
      
      Case gAppType.App_Part_Type_P
         If Not SASDAddVar(gSaSc, sIn, "P_F128_P_ID", f128_data.GET_F128_D_ID) Then GoTo BEFORE_EXIT
         
      Case gAppType.App_Part_Type_S
         If Not SASDAddVar(gSaSc, sIn, "S_F128_S_ID", f128_data.GET_F128_D_ID) Then GoTo BEFORE_EXIT
   End Select
   
   If Not CallService(gSaSc, serviceName, sIn, sOut) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Update(gSaSc, sOut, retCode, retMsg, True) Then GoTo BEFORE_EXIT
   
   UpdF128 = True
       
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Call gErrhandler.LogError(MODULE_NAME, "UpdF128")
   Err.Raise gErrhandler.LastErrNo, "UpdF128", gErrhandler.LastErrMsg
End Function

Public Function RepEMSFB08(f128_data As clsF128_DTO) As Boolean
On Error GoTo ErrHandle

   RepEMSFB08 = False

   If f128_data Is Nothing Then GoTo BEFORE_EXIT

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
   
   serviceName = "E11_RepEMSFB08"

   sIn = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, sIn) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "F128_ID", f128_data.GET_F128_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "PART_TYPE", gCurrAppPartType) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, serviceName, sIn, sOut) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, sOut, retCode, retMsg, True) Then GoTo BEFORE_EXIT
   
   f128_data.SET_F128_NO = SASDGetValue(gSaSc, sOut, "F128_NO")
   f128_data.SET_F128_DATE = SASDGetValue(gSaSc, sOut, "F128_DATE")
   f128_data.SET_ORG_ADDR = SASDGetValue(gSaSc, sOut, "ORG_ADDR")
   f128_data.SET_ORG_NAME = SASDGetValue(gSaSc, sOut, "ORG_NAME")
   f128_data.SET_SUPPLIER_NAME = SASDGetValue(gSaSc, sOut, "SUPPLIER_NAME")
   f128_data.SET_ADDRESS = SASDGetValue(gSaSc, sOut, "SUPPLIER_ADDR")
   f128_data.SET_F101_NO = SASDGetValue(gSaSc, sOut, "F101_NO")
   f128_data.SET_REF_DESC = SASDGetValue(gSaSc, sOut, "REQ_REF_DESC")
   f128_data.SET_AUTH_NAME = SASDGetValue(gSaSc, sOut, "AUTH_NAME")
   f128_data.SET_AUTH_POS = SASDGetValue(gSaSc, sOut, "AUTH_POS")
   f128_data.SET_TOT_AMOUNT = SASDGetValue(gSaSc, sOut, "TOT_AMOUNT")
   f128_data.SET_VAT_TYPE = SASDGetValue(gSaSc, sOut, "VAT_TYPE")
   f128_data.SET_VAT_RATE = SASDGetValue(gSaSc, sOut, "VAT_RATE")
   f128_data.SET_VAT_AMOUNT = SASDGetValue(gSaSc, sOut, "VAT_AMOUNT")
   f128_data.SET_TOT_AMOUNT_NOVAT = SASDGetValue(gSaSc, sOut, "TOT_AMOUNT_NOVAT")
   f128_data.SET_CONSIGN_LOC = SASDGetValue(gSaSc, sOut, "CONSIGN_LOC")
   f128_data.SET_CONSIGN_PERIOD = SASDGetValue(gSaSc, sOut, "CONSIGN_PERIOD")
   f128_data.SET_CONSIGN_DATE_FR = SASDGetValue(gSaSc, sOut, "CONSIGN_DATE_FR")
   f128_data.SET_CONSIGN_DATE_TO = SASDGetValue(gSaSc, sOut, "CONSIGN_DATE_TO")
   f128_data.SET_CONSIGN_PERIOD_TYPE = SASDGetValue(gSaSc, sOut, "CONSIGN_TYPE")
   f128_data.SET_FINE_PERCENT = Format_Number(SASDGetValue(gSaSc, sOut, "FINE_PERCENT"), 2)
   f128_data.SET_FINE_PERDAY = Format_Number(SASDGetValue(gSaSc, sOut, "FINE_PERDAY"), 2)
   f128_data.SET_F20_NO = SASDGetValue(gSaSc, sOut, "F20_NO")
   
   Rowcount = val(gSaSc.SASDGetValue(sOut, "REC_COUNT"))
   colCount = val(gSaSc.SASDGetValue(sOut, "COL_COUNT"))
   
   If Not gCurrAppPartType = PART_TYPE_S Then
      If Not CheckColumnEqual(colCount, REPEMSFB08_DETAIL.COL_COUNT - 1) Then GoTo BEFORE_EXIT
   Else
      If Not CheckColumnEqual(colCount, REPEMSFB08_DETAIL.COL_COUNT) Then GoTo BEFORE_EXIT
   End If
   
   Set clsPipe = New clsPipeData
   If Rowcount > 0 Then
   
      If Not clsPipe.init(gSaSc, ColumnPipe, Rowcount, REPEMSFB08_DETAIL.COL_COUNT, sOut) Then
         GoTo BEFORE_EXIT
      End If
      
      Call clsPipe.SetValue(REPEMSFB08_DETAIL.COL_ORDER_NO, "ORDER_NO")
      Call clsPipe.SetValue(REPEMSFB08_DETAIL.COL_QUANTITY, "QUANTITY")
      Call clsPipe.SetValue(REPEMSFB08_DETAIL.COL_UNIT_NAME, "UNIT_NAME")
      Call clsPipe.SetValue(REPEMSFB08_DETAIL.COL_ORDER_DETAIL, "ORDER_DETAIL")
      Call clsPipe.SetValue(REPEMSFB08_DETAIL.COL_PRICE, "PRICE")
      Call clsPipe.SetValue(REPEMSFB08_DETAIL.COL_TOT_PRICE, "TOT_PRICE")
      Call clsPipe.SetValue(REPEMSFB08_DETAIL.COL_REMARK_S, "REMARK_S")
      
      Set CARRAY = New CgrdArray
      Call CARRAY.init(REPEMSFB08_DETAIL.COL_COUNT)
      ReDim pdata(REPEMSFB08_DETAIL.COL_COUNT) As String
      For i = 0 To Rowcount - 1
         For j = 0 To REPEMSFB08_DETAIL.COL_COUNT - 1
            pdata(j) = clsPipe.GetValue(j)
         Next
                                            
         If Not CARRAY.Add(pdata) Then
            GoTo BEFORE_EXIT
         End If
      Next
      
      f128_data.SET_F128_ARRAY_D = CARRAY
   End If

   RepEMSFB08 = True
       
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Call gErrhandler.LogError(MODULE_NAME, "RepEMSFB08")
   Err.Raise gErrhandler.LastErrNo, "RepEMSFB08", gErrhandler.LastErrMsg
End Function

Public Function RepEMSFB10(f128_data As clsF128_DTO) As Boolean
On Error GoTo ErrHandle

   RepEMSFB10 = False

   If f128_data Is Nothing Then GoTo BEFORE_EXIT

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
   
   serviceName = "E11_RepEMSFB10"

   sIn = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, sIn) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "F128_ID", f128_data.GET_F128_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "PART_TYPE", gCurrAppPartType) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, serviceName, sIn, sOut) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, sOut, retCode, retMsg, True) Then GoTo BEFORE_EXIT
   
   Rowcount = val(gSaSc.SASDGetValue(sOut, "REC_COUNT"))
   colCount = val(gSaSc.SASDGetValue(sOut, "COL_COUNT"))
   
   f128_data.SET_REC_COUNT = Rowcount
   
   If Not CheckColumnEqual(colCount, REPEMSFB10_DETAIL.COL_COUNT) Then GoTo BEFORE_EXIT
   
   Set clsPipe = New clsPipeData
   If Rowcount > 0 Then
   
      If Not clsPipe.init(gSaSc, ColumnPipe, Rowcount, colCount, sOut) Then
         GoTo BEFORE_EXIT
      End If
      
      Call clsPipe.SetValue(REPEMSFB10_DETAIL.COL_ORDER_NO, "ORDER_NO")
      Call clsPipe.SetValue(REPEMSFB10_DETAIL.COL_GPSC_CODE, "GPSC_CODE")
      Call clsPipe.SetValue(REPEMSFB10_DETAIL.COL_DETAIL, "DETAIL")
      Call clsPipe.SetValue(REPEMSFB10_DETAIL.COL_QUANTITY, "QUANTITY")
      Call clsPipe.SetValue(REPEMSFB10_DETAIL.COL_UNIT_NAME, "UNIT_NAME")
      Call clsPipe.SetValue(REPEMSFB10_DETAIL.COL_PRICE, "PRICE")
      Call clsPipe.SetValue(REPEMSFB10_DETAIL.COL_TOT_PRICE_NOVAT, "TOT_PRICE_NOVAT")
      Call clsPipe.SetValue(REPEMSFB10_DETAIL.COL_VAT_TYPE, "VAT_TYPE")
      Call clsPipe.SetValue(REPEMSFB10_DETAIL.COL_VAT_RATE, "VAT_RATE")
      Call clsPipe.SetValue(REPEMSFB10_DETAIL.COL_VAT_AMT, "VAT_AMT")
      Call clsPipe.SetValue(REPEMSFB10_DETAIL.COL_TOT_PRICE, "TOT_PRICE")
      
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
      
      f128_data.SET_F128_ARRAY_D = CARRAY
   End If

   RepEMSFB10 = True
       
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Call gErrhandler.LogError(MODULE_NAME, "RepEMSFB10")
   Err.Raise gErrhandler.LastErrNo, "RepEMSFB10", gErrhandler.LastErrMsg
End Function

Private Function AddVarForInsUpd(ByRef sIn, f128_data As clsF128_DTO) As Boolean
On Error GoTo ErrHandle
    
   AddVarForInsUpd = False

   Dim partType As String
   partType = gCurrAppPartType & "_"

   If Not SASDAddVar(gSaSc, sIn, "F101_ID", f128_data.GET_F101_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "PAY_TYPE", f128_data.GET_PAY_TYPE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "SUPPLIER_ID", f128_data.GET_SUPPLIER_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "F128_NO", f128_data.GET_F128_NO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "F128_DATE", f128_data.GET_F128_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "AUTH_NAME", f128_data.GET_AUTH_NAME) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "AUTH_POS", f128_data.GET_AUTH_POS) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "CONSIGN_LOC", f128_data.GET_CONSIGN_LOC) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "CONSIGN_PERIOD", f128_data.GET_CONSIGN_PERIOD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "CONSIGN_PERIOD_TYPE", f128_data.GET_CONSIGN_PERIOD_TYPE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "REF_DESC", f128_data.GET_REF_DESC) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "CONSIGN_DATE_FR", f128_data.GET_CONSIGN_DATE_FR) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "CONSIGN_DATE_TO", f128_data.GET_CONSIGN_DATE_TO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "FINE_PERCENT", f128_data.GET_FINE_PERCENT) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "FINE_PERDAY", f128_data.GET_FINE_PERDAY) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "DESC1", f128_data.GET_DESC1) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "DESC2", f128_data.GET_DESC2) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "REMARK1", f128_data.GET_REMARK1) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "REMARK2", f128_data.GET_REMARK2) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "REMARK3", f128_data.GET_REMARK3) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "REMARK4", f128_data.GET_REMARK4) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "VAT_TYPE", f128_data.GET_VAT_TYPE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "VAT_RATE", f128_data.GET_VAT_RATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "VAT_AMOUNT", f128_data.GET_VAT_AMOUNT) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "TOT_AMOUNT", f128_data.GET_TOT_AMOUNT) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "TOT_AMOUNT_NOVAT", f128_data.GET_TOT_AMOUNT_NOVAT) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "GFMIS_ACC_NO", f128_data.GET_GFMIS_ACC_NO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "GFMIS_ACC_NAME", f128_data.GET_GFMIS_ACC_NAME) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "GFMIS_BANK_NAME", f128_data.GET_GFMIS_BANK_NAME) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, sIn, partType & "REC_COUNT", f128_data.GET_REC_COUNT_D) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, partType & "PRICE", f128_data.GET_PRICE) Then GoTo BEFORE_EXIT
   
   Select Case gCurrAppPartType
      Case gAppType.App_Part_Type_E
         If Not SASDAddVar(gSaSc, sIn, "E_EQ_MAKE_CODE", f128_data.GET_EQ_MAKE_CODE) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSaSc, sIn, "E_EQ_MODEL_CODE", f128_data.GET_EQ_MODEL_CODE) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSaSc, sIn, "E_PC_COUNTRY", f128_data.GET_PC_COUNTRY) Then GoTo BEFORE_EXIT
      
      Case gAppType.App_Part_Type_P
         If Not SASDAddVar(gSaSc, sIn, "P_OFF_EQ_PROPERTY", f128_data.GET_OFF_EQ_PROPERTY) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSaSc, sIn, "P_OFF_EQ_MODEL", f128_data.GET_OFF_EQ_MODEL) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSaSc, sIn, "P_PC_COUNTRY", f128_data.GET_PC_COUNTRY) Then GoTo BEFORE_EXIT
   End Select
   
   AddVarForInsUpd = True
    
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddVarForInsUpd")
   Err.Raise gErrhandler.LastErrNo, "AddVarForInsUpd", gErrhandler.LastErrMsg
End Function

Private Sub Class_Initialize()
On Error GoTo ErrHandle
    
   Set e1_service = New clsE1Service_DAO
   Set e1_data = New clsE1Service_DTO
   
   Set e6_service = New clsE6Service_DAO
   Set e6_supplier = New clsE6Service_DTO
   
   Set f109_service = New clsF109_DAO
   Set f109_data = New clsF109_DTO
    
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
   
   Set f109_service = Nothing
   Set f109_data = Nothing
    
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


