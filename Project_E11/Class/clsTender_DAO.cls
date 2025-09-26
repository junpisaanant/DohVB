VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsTender_DAO"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Private Const MODULE_NAME As String = "clsTender"

Private serviceName As String

Private e6_service As clsE6Service_DAO
Private E6_Vat As clsE6Service_DTO
Private e6_supplier As clsE6Service_DTO

Private f101_service As clsF101_DAO
Private f101_data As clsF101_DTO

Private Const DATA_FLAG_T = "T"        ' For Call LstF101
Private Const SERVICE_OPTION = "2"     ' For Call LstF101

Public Enum LST_TENDER
   COL_TENDER_ID = 0
   COL_TENDER_NO
   COL_TENDER_NAME
   COL_TENDER_DATE
   COL_F101_NO
   COL_COUNT
End Enum

Public Enum LST_TENDERD
   COL_TENDER_ORDER_NO = 0
   COL_QUANTITY
   COL_OFFER_PRICE
   COL_TOT_OFFER_PRICE
   COL_COUNT
End Enum

Public Enum LST_TENDERD_E
   COL_F101_D_ID = LST_TENDERD.COL_COUNT
   COL_UNIT_ID
   COL_UNIT_NAME
   COL_ORDER_DETAIL
   COL_EQ_TYPE_CODE
   COL_EQ_TYPE_NAME
   COL_COUNT
End Enum

Public Enum LST_TENDERD_P
   COL_F101_P_ID = LST_TENDERD.COL_COUNT
   COL_UNIT_ID
   COL_UNIT_NAME
   COL_ORDER_DETAIL
   COL_ASSET_OFF_EQ_ID
   COL_ASSET_OFF_EQ_CODE
   COL_ASSET_OFF_EQ_NAME
   COL_OFF_EQ_TYPE_CODE
   COL_OFF_EQ_TYPE_NAME
   COL_COUNT
End Enum

Public Enum LST_TENDERD_S
   COL_F101_S_ID = LST_TENDERD.COL_COUNT
   COL_UNIT
   COL_OFF_EQ_ID
   COL_SERVICE_DESC
   COL_COUNT
End Enum

Public Enum GET_TENDER
   COL_TENDER_R_ID = 0
   COL_SUPPLIER_ORDER_NO
   COL_SUPPLIER_ID
   COL_SUPPLIER_CODE
   COL_SUPPLIER_NAME
   COL_SUPPLIER_ADDR
   COL_SUPPLIER_TAX_ID
   COL_FLAG_SELECT
   COL_VAT_TYPE
   COL_VAT_RATE
   COL_VAT_AMT
   COL_FLAG_ARREAR
   COL_OFFER_AMT
   COL_OFFER_AMT_NOVAT
   COL_COUNT
End Enum

Public Function GetVat(vatDate As String, tender_data As clsTender_DTO) As Boolean
On Error GoTo ErrHandle
    
   GetVat = False
   
   If tender_data Is Nothing Then GoTo BEFORE_EXIT
   
   E6_Vat.SET_VAT_DATE = vatDate
   
   If Not e6_service.GetVat(E6_Vat) Then GoTo BEFORE_EXIT
   tender_data.SET_E6_VAT = E6_Vat
   
   GetVat = True
       
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetVat")
   Err.Raise gErrhandler.LastErrNo, "GetVat", gErrhandler.LastErrMsg
End Function

Public Function GetSupplier(supplierCode As String, tender_data As clsTender_DTO) As Boolean
On Error GoTo ErrHandle
    
   GetSupplier = False
   
   If tender_data Is Nothing Then GoTo BEFORE_EXIT
   
   e6_supplier.SET_SUPPLIER_CODE = supplierCode
   
   If Not e6_service.GetSupplier(e6_supplier) Then GoTo BEFORE_EXIT
   tender_data.SET_E6_SUPPLIER = e6_supplier
   
   GetSupplier = True
       
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetSupplier")
   Err.Raise gErrhandler.LastErrNo, "GetSupplier", gErrhandler.LastErrMsg
End Function

Public Function GetF101(ByVal f101_no As String, tender_data As clsTender_DTO) As Boolean
On Error GoTo ErrHandle
    
   GetF101 = False
   
   If tender_data Is Nothing Then GoTo BEFORE_EXIT
   
   f101_data.SET_SUBJECT = ""
   f101_data.SET_F101_NO = f101_no
   f101_data.SET_F101_DATE_FR = ""
   f101_data.SET_F101_DATE_TO = ""
   
   'Change From GetF101 -> LstF101
   If Not f101_service.LstF101(SERVICE_OPTION, f101_data, DATA_FLAG_T) Then GoTo BEFORE_EXIT
   tender_data.SET_F101_ID = f101_data.GET_CARRAY.data(1, LST_F101.COL_F101_ID)
   tender_data.SET_F101_NO = f101_data.GET_CARRAY.data(1, LST_F101.COL_F101_NO)
   tender_data.SET_F101_DATE = f101_data.GET_CARRAY.data(1, LST_F101.COL_F101_DATE)
   
   GetF101 = True
       
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetF101")
   Err.Raise gErrhandler.LastErrNo, "GetF101", gErrhandler.LastErrMsg
End Function

Public Function LstTender(tender_data As clsTender_DTO) As Boolean
On Error GoTo ErrHandle
    
   LstTender = False
   
   If tender_data Is Nothing Then GoTo BEFORE_EXIT
   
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
   
   serviceName = "E11_LstTender"
   
   sIn = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, sIn) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "ORG_ID", gUser.org_id) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "PART_TYPE", gCurrAppPartType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "FLAG_QUALIFY", tender_data.GET_FLAG_QUALIFY) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "TENDER_NO", tender_data.GET_TENDER_NO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "F101_NO", tender_data.GET_F101_NO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "TENDER_DATE_FR", tender_data.GET_TENDER_DATE_FR) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "TENDER_DATE_TO", tender_data.GET_TENDER_DATE_TO) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, serviceName, sIn, sOut) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, sOut, retCode, retMsg, True) Then GoTo BEFORE_EXIT
   
   Rowcount = gSaSc.SASDGetValue(sOut, "RECORD_COUNT")
   colCount = gSaSc.SASDGetValue(sOut, "COL_COUNT")
   
   If Not CheckColumnEqual(colCount, LST_TENDER.COL_COUNT) Then GoTo BEFORE_EXIT
   
   tender_data.SET_REC_COUNT = Rowcount
   
   Set clsPipe = New clsPipeData
   If Rowcount > 0 Then
           
      If Not clsPipe.init(gSaSc, ColumnPipe, Rowcount, colCount, sOut) Then
         GoTo BEFORE_EXIT
      End If
      
      Call clsPipe.SetValue(LST_TENDER.COL_TENDER_ID, "TENDER_ID")
      Call clsPipe.SetValue(LST_TENDER.COL_TENDER_NO, "TENDER_NO")
      Call clsPipe.SetValue(LST_TENDER.COL_TENDER_NAME, "TENDER_NAME")
      Call clsPipe.SetValue(LST_TENDER.COL_TENDER_DATE, "TENDER_DATE")
      Call clsPipe.SetValue(LST_TENDER.COL_F101_NO, "F101_NO")
         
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
         
      tender_data.SET_ARRAY_M = CARRAY
   End If
   
   LstTender = True
       
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Call gErrhandler.LogError(MODULE_NAME, "LstTender")
   Err.Raise gErrhandler.LastErrNo, "LstTender", gErrhandler.LastErrMsg
End Function

Public Function LstTenderD(tender_data As clsTender_DTO) As Boolean
On Error GoTo ErrHandle
    
   LstTenderD = False
   
   If tender_data Is Nothing Then GoTo BEFORE_EXIT
   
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
   
   serviceName = "E11_LstTenderD"
   
   sIn = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, sIn) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "TENDER_R_ID", tender_data.GET_TENDER_R_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "PART_TYPE", gCurrAppPartType) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, serviceName, sIn, sOut) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, sOut, retCode, retMsg, True) Then GoTo BEFORE_EXIT
   
   tender_data.SET_TENDER_NO = gSaSc.SASDGetValue(sOut, "TENDER_NO")
   tender_data.SET_TENDER_DATE = gSaSc.SASDGetValue(sOut, "TENDER_DATE")
   tender_data.SET_TENDER_TIME = gSaSc.SASDGetValue(sOut, "TENDER_TIME")
   tender_data.SET_TENDER_NAME = gSaSc.SASDGetValue(sOut, "TENDER_NAME")
   tender_data.SET_TENDER_PLACE = gSaSc.SASDGetValue(sOut, "TENDER_PLACE")
   tender_data.SET_REMARK = gSaSc.SASDGetValue(sOut, "REMARK")
   tender_data.SET_SUPPLIER_CODE = gSaSc.SASDGetValue(sOut, "SUPPLIER_CODE")
   tender_data.SET_SUPPLIER_NAME = gSaSc.SASDGetValue(sOut, "SUPPLIER_NAME")
   tender_data.SET_F101_NO = gSaSc.SASDGetValue(sOut, "F101_NO")
   tender_data.SET_VAT_TYPE = gSaSc.SASDGetValue(sOut, "VAT_TYPE")
   tender_data.SET_VAT_RATE = gSaSc.SASDGetValue(sOut, "VAT_RATE")
   tender_data.SET_CREATE_USER = gSaSc.SASDGetValue(sOut, "CREATE_USER")
   tender_data.SET_CREATE_DATETIME = gSaSc.SASDGetValue(sOut, "CREATE_DATETIME")
   tender_data.SET_UPDATE_USER = gSaSc.SASDGetValue(sOut, "UPDATE_USER")
   tender_data.SET_UPDATE_DATETIME = gSaSc.SASDGetValue(sOut, "UPDATE_DATETIME")
   
   Rowcount = gSaSc.SASDGetValue(sOut, "REC_COUNT")
   colCount = gSaSc.SASDGetValue(sOut, "COL_COUNT")
   
   Dim vbCol As Integer
   
   Select Case gCurrAppPartType
      Case gAppType.App_Part_Type_E
         vbCol = LST_TENDERD_E.COL_COUNT
         
      Case gAppType.App_Part_Type_P
         vbCol = LST_TENDERD_P.COL_COUNT
         
      Case gAppType.App_Part_Type_S
         vbCol = LST_TENDERD_S.COL_COUNT
   End Select
   
   If Not CheckColumnEqual(colCount, vbCol) Then GoTo BEFORE_EXIT
   
   tender_data.SET_REC_COUNT = Rowcount
   
   Set clsPipe = New clsPipeData
   If Rowcount > 0 Then
           
      If Not clsPipe.init(gSaSc, ColumnPipe, Rowcount, colCount, sOut) Then
         GoTo BEFORE_EXIT
      End If
      
      Call clsPipe.SetValue(LST_TENDERD.COL_TENDER_ORDER_NO, "TENDER_ORDER_NO")
      Call clsPipe.SetValue(LST_TENDERD.COL_QUANTITY, "QUANTITY")
      Call clsPipe.SetValue(LST_TENDERD.COL_OFFER_PRICE, "OFFER_PRICE")
      Call clsPipe.SetValue(LST_TENDERD.COL_TOT_OFFER_PRICE, "TOT_OFFER_PRICE")
      
      Select Case gCurrAppPartType
         Case gAppType.App_Part_Type_E
            Call clsPipe.SetValue(LST_TENDERD_E.COL_F101_D_ID, "F101_D_ID")
            Call clsPipe.SetValue(LST_TENDERD_E.COL_UNIT_ID, "UNIT_ID")
            Call clsPipe.SetValue(LST_TENDERD_E.COL_UNIT_NAME, "UNIT_NAME")
            Call clsPipe.SetValue(LST_TENDERD_E.COL_ORDER_DETAIL, "ORDER_DETAIL")
            Call clsPipe.SetValue(LST_TENDERD_E.COL_EQ_TYPE_CODE, "EQ_TYPE_CODE")
            Call clsPipe.SetValue(LST_TENDERD_E.COL_EQ_TYPE_NAME, "EQ_TYPE_NAME")
         
         Case gAppType.App_Part_Type_P
            Call clsPipe.SetValue(LST_TENDERD_P.COL_F101_P_ID, "F101_P_ID")
            Call clsPipe.SetValue(LST_TENDERD_P.COL_UNIT_ID, "UNIT_ID")
            Call clsPipe.SetValue(LST_TENDERD_P.COL_UNIT_NAME, "UNIT_NAME")
            Call clsPipe.SetValue(LST_TENDERD_P.COL_ORDER_DETAIL, "ORDER_DETAIL")
            Call clsPipe.SetValue(LST_TENDERD_P.COL_ASSET_OFF_EQ_ID, "ASSET_OFF_EQ_ID")
            Call clsPipe.SetValue(LST_TENDERD_P.COL_ASSET_OFF_EQ_CODE, "ASSET_OFF_EQ_CODE")
            Call clsPipe.SetValue(LST_TENDERD_P.COL_ASSET_OFF_EQ_NAME, "ASSET_OFF_EQ_NAME")
            Call clsPipe.SetValue(LST_TENDERD_P.COL_OFF_EQ_TYPE_CODE, "OFF_EQ_TYPE_CODE")
            Call clsPipe.SetValue(LST_TENDERD_P.COL_OFF_EQ_TYPE_NAME, "OFF_EQ_TYPE_NAME")
            
         Case gAppType.App_Part_Type_S
            Call clsPipe.SetValue(LST_TENDERD_S.COL_F101_S_ID, "F101_S_ID")
            Call clsPipe.SetValue(LST_TENDERD_S.COL_UNIT, "UNIT")
            Call clsPipe.SetValue(LST_TENDERD_S.COL_OFF_EQ_ID, "OFF_EQ_ID")
            Call clsPipe.SetValue(LST_TENDERD_S.COL_SERVICE_DESC, "SERVICE_DESC")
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
         
      tender_data.SET_ARRAY_D = CARRAY
   End If
   
   LstTenderD = True
       
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Call gErrhandler.LogError(MODULE_NAME, "LstTenderD")
   Err.Raise gErrhandler.LastErrNo, "LstTenderD", gErrhandler.LastErrMsg
End Function

Public Function DelTender(tender_data As clsTender_DTO) As Boolean
On Error GoTo ErrHandle
    
   DelTender = False
   
   If tender_data Is Nothing Then GoTo BEFORE_EXIT
   
   Dim retMsg As String
   Dim sIn As Long
   Dim sOut As Long
   Dim retCode As Long

   serviceName = "E11_DelTender"
   
   sIn = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, sIn) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "TENDER_ID", tender_data.GET_TENDER_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "F101_ID", tender_data.GET_F101_ID) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, serviceName, sIn, sOut) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Delete(gSaSc, sOut, retCode, retMsg, True) Then GoTo BEFORE_EXIT
   
   DelTender = True
       
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Call gErrhandler.LogError(MODULE_NAME, "DelTender")
   Err.Raise gErrhandler.LastErrNo, "DelTender", gErrhandler.LastErrMsg
End Function

Public Function GetTender(tender_data As clsTender_DTO) As Boolean
On Error GoTo ErrHandle
    
   GetTender = False
   
   If tender_data Is Nothing Then GoTo BEFORE_EXIT
   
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

   serviceName = "E11_GetTender"
   
   sIn = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, sIn) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "TENDER_NO", tender_data.GET_TENDER_NO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "ORG_ID", gUser.org_id) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "PART_TYPE", gCurrAppPartType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, serviceName, sIn, sOut) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, sOut, retCode, retMsg, True) Then GoTo BEFORE_EXIT
   
   tender_data.SET_TENDER_ID = gSaSc.SASDGetValue(sOut, "TENDER_ID")
   tender_data.SET_TENDER_NO = gSaSc.SASDGetValue(sOut, "TENDER_NO")
   tender_data.SET_TENDER_NAME = gSaSc.SASDGetValue(sOut, "TENDER_NAME")
   tender_data.SET_TENDER_DATE = gSaSc.SASDGetValue(sOut, "TENDER_DATE")
   tender_data.SET_TENDER_TIME = gSaSc.SASDGetValue(sOut, "TENDER_TIME")
   tender_data.SET_TENDER_PLACE = gSaSc.SASDGetValue(sOut, "TENDER_PLACE")
   tender_data.SET_F101_ID = gSaSc.SASDGetValue(sOut, "F101_ID")
   tender_data.SET_F101_NO = gSaSc.SASDGetValue(sOut, "F101_NO")
   tender_data.SET_F101_DATE = gSaSc.SASDGetValue(sOut, "F101_DATE")
   tender_data.SET_REMARK = gSaSc.SASDGetValue(sOut, "REMARK")
   tender_data.SET_DOC_STATUS = gSaSc.SASDGetValue(sOut, "DOC_STATUS")
   tender_data.SET_DOC_STATUS_DESC = gSaSc.SASDGetValue(sOut, "DOC_STATUS_DESC")
   tender_data.SET_FLAG_QUALIFY = gSaSc.SASDGetValue(sOut, "FLAG_QUALIFY")
   tender_data.SET_CREATE_USER = gSaSc.SASDGetValue(sOut, "CREATE_USER")
   tender_data.SET_CREATE_DATETIME = gSaSc.SASDGetValue(sOut, "CREATE_DATETIME")
   tender_data.SET_UPDATE_USER = gSaSc.SASDGetValue(sOut, "UPDATE_USER")
   tender_data.SET_UPDATE_DATETIME = gSaSc.SASDGetValue(sOut, "UPDATE_DATETIME")
   
   Rowcount = gSaSc.SASDGetValue(sOut, "R_REC_COUNT")
   colCount = gSaSc.SASDGetValue(sOut, "COL_COUNT")
   
   If Not CheckColumnEqual(colCount, GET_TENDER.COL_COUNT) Then GoTo BEFORE_EXIT
   
   tender_data.SET_REC_R_COUNT = Rowcount
   
   Set clsPipe = New clsPipeData
   If Rowcount > 0 Then
         
      If Not clsPipe.init(gSaSc, ColumnPipe, Rowcount, colCount, sOut) Then
         GoTo BEFORE_EXIT
      End If
      
      Call clsPipe.SetValue(GET_TENDER.COL_TENDER_R_ID, "TENDER_R_ID ")
      Call clsPipe.SetValue(GET_TENDER.COL_SUPPLIER_ORDER_NO, "SUPPLIER_ORDER_NO")
      Call clsPipe.SetValue(GET_TENDER.COL_SUPPLIER_ID, "SUPPLIER_ID")
      Call clsPipe.SetValue(GET_TENDER.COL_SUPPLIER_CODE, "SUPPLIER_CODE")
      Call clsPipe.SetValue(GET_TENDER.COL_SUPPLIER_NAME, "SUPPLIER_NAME")
      Call clsPipe.SetValue(GET_TENDER.COL_SUPPLIER_ADDR, "SUPPLIER_ADDR")
      Call clsPipe.SetValue(GET_TENDER.COL_SUPPLIER_TAX_ID, "TAX_ID")
      Call clsPipe.SetValue(GET_TENDER.COL_FLAG_SELECT, "FLAG_SELECT")
      Call clsPipe.SetValue(GET_TENDER.COL_VAT_TYPE, "VAT_TYPE")
      Call clsPipe.SetValue(GET_TENDER.COL_VAT_RATE, "VAT_RATE")
      Call clsPipe.SetValue(GET_TENDER.COL_VAT_AMT, "VAT_AMT")
      Call clsPipe.SetValue(GET_TENDER.COL_FLAG_ARREAR, "FLAG_ARREAR")
      Call clsPipe.SetValue(GET_TENDER.COL_OFFER_AMT, "OFFER_AMT")
      Call clsPipe.SetValue(GET_TENDER.COL_OFFER_AMT_NOVAT, "OFFER_AMT_NOVAT")
      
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
         
      tender_data.SET_ARRAY_M = CARRAY
   End If
   
   GetTender = True
       
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Call gErrhandler.LogError(MODULE_NAME, "GetTender")
   Err.Raise gErrhandler.LastErrNo, "GetTender", gErrhandler.LastErrMsg
End Function

Public Function InsTender(tender_data As clsTender_DTO) As Boolean
On Error GoTo ErrHandle
    
   InsTender = False
   
   If tender_data Is Nothing Then GoTo BEFORE_EXIT
   
   Dim retMsg As String
   Dim sIn As Long
   Dim sOut As Long
   Dim retCode As Long

   serviceName = "E11_InsTender"
   
   sIn = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, sIn) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, sIn, "ORG_ID", gUser.org_id) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "F101_NO", tender_data.GET_F101_NO) Then GoTo BEFORE_EXIT
   
   If Not AddVarForInsUpd(sIn, tender_data) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, serviceName, sIn, sOut) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Insert(gSaSc, sOut, retCode, retMsg, True) Then GoTo BEFORE_EXIT
   
   tender_data.SET_TENDER_ID = gSaSc.SASDGetValue(sOut, "TENDER_ID")
   
   InsTender = True
       
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Call gErrhandler.LogError(MODULE_NAME, "InsTender")
   Err.Raise gErrhandler.LastErrNo, "InsTender", gErrhandler.LastErrMsg
End Function

Public Function UpdTender(tender_data As clsTender_DTO) As Boolean
On Error GoTo ErrHandle
    
   UpdTender = False
   
   If tender_data Is Nothing Then GoTo BEFORE_EXIT
   
   Dim retMsg As String
   Dim sIn As Long
   Dim sOut As Long
   Dim retCode As Long

   serviceName = "E11_UpdTender"
   
   sIn = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, sIn) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "TENDER_ID", tender_data.GET_TENDER_ID) Then GoTo BEFORE_EXIT
   
   If Not AddVarForInsUpd(sIn, tender_data) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, sIn, "TENDER_R_ID", tender_data.GET_TENDER_R_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "FLAG_ARREAR", tender_data.GET_FLAG_ARREAR) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "VAT_AMT", tender_data.GET_VAT_AMT) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "OFFER_AMT", tender_data.GET_OFFER_AMT) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "OFFER_AMT_NOVAT", tender_data.GET_OFFER_AMT_NOVAT) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, serviceName, sIn, sOut) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Update(gSaSc, sOut, retCode, retMsg, True) Then GoTo BEFORE_EXIT
   
   UpdTender = True
       
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Call gErrhandler.LogError(MODULE_NAME, "UpdTender")
   Err.Raise gErrhandler.LastErrNo, "UpdTender", gErrhandler.LastErrMsg
End Function

Public Function UpdTenderD(tender_data As clsTender_DTO) As Boolean
On Error GoTo ErrHandle
    
   UpdTenderD = False
   
   If tender_data Is Nothing Then GoTo BEFORE_EXIT
   
   Dim retMsg As String
   Dim sIn As Long
   Dim sOut As Long
   Dim retCode As Long

   serviceName = "E11_UpdTenderD"
   
   sIn = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, sIn) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "TENDER_ID", tender_data.GET_TENDER_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "TENDER_R_ID", tender_data.GET_TENDER_R_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "PART_TYPE", gCurrAppPartType) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, sIn, "REC_COUNT", tender_data.GET_REC_COUNT) Then GoTo BEFORE_EXIT
   
   Select Case gCurrAppPartType
      Case gAppType.App_Part_Type_E
         If Not SASDAddVar(gSaSc, sIn, "F101_D_ID", tender_data.GET_F101_D_ID) Then GoTo BEFORE_EXIT
      
      Case gAppType.App_Part_Type_P
         If Not SASDAddVar(gSaSc, sIn, "F101_P_ID", tender_data.GET_F101_D_ID) Then GoTo BEFORE_EXIT
      
      Case gAppType.App_Part_Type_S
         If Not SASDAddVar(gSaSc, sIn, "F101_S_ID", tender_data.GET_F101_D_ID) Then GoTo BEFORE_EXIT
   End Select
   
   If Not SASDAddVar(gSaSc, sIn, "OFFER_PRICE", tender_data.GET_OFFER_AMT) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "QUANTITY", tender_data.GET_QUANTITY) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, serviceName, sIn, sOut) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Update(gSaSc, sOut, retCode, retMsg, True) Then GoTo BEFORE_EXIT
   
   UpdTenderD = True
       
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Call gErrhandler.LogError(MODULE_NAME, "UpdTenderD")
   Err.Raise gErrhandler.LastErrNo, "UpdTenderD", gErrhandler.LastErrMsg
End Function

Private Function AddVarForInsUpd(ByRef sIn, tender_data As clsTender_DTO) As Boolean
On Error GoTo ErrHandle
    
   AddVarForInsUpd = False
   
   If Not SASDAddVar(gSaSc, sIn, "F101_ID", tender_data.GET_F101_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "PART_TYPE", gCurrAppPartType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "TENDER_NO", tender_data.GET_TENDER_NO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "TENDER_NAME", tender_data.GET_TENDER_NAME) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "TENDER_DATE", tender_data.GET_TENDER_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "TENDER_TIME", tender_data.GET_TENDER_TIME) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "TENDER_PLACE", tender_data.GET_TENDER_PLACE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "REMARK", tender_data.GET_REMARK) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "FLAG_QUALIFY", tender_data.GET_FLAG_QUALIFY) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "R_REC_COUNT", tender_data.GET_REC_R_COUNT) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, sIn, "SUPPLIER_ORDER_NO", tender_data.GET_SUPPLIER_ORDER_NO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "SUPPLIER_ID", tender_data.GET_SUPPLIER_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "FLAG_SELECT", tender_data.GET_FLAG_SELECT) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "VAT_TYPE", tender_data.GET_VAT_TYPE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "VAT_RATE", tender_data.GET_VAT_RATE) Then GoTo BEFORE_EXIT
   
   AddVarForInsUpd = True
    
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddVarForInsUpd")
   Err.Raise gErrhandler.LastErrNo, "AddVarForInsUpd", gErrhandler.LastErrMsg
End Function

Private Sub Class_Initialize()
On Error GoTo ErrHandle
    
   Set e6_service = New clsE6Service_DAO
   Set E6_Vat = New clsE6Service_DTO
   Set e6_supplier = New clsE6Service_DTO
   
   Set f101_service = New clsF101_DAO
   Set f101_data = New clsF101_DTO
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Class_Initialize")
   Err.Raise gErrhandler.LastErrNo, "Class_Initialize", gErrhandler.LastErrMsg
End Sub

Private Sub Class_Terminate()
On Error GoTo ErrHandle
    
   Set e6_service = Nothing
   Set E6_Vat = Nothing
   Set e6_supplier = Nothing
   
   Set f101_service = Nothing
   Set f101_data = Nothing
   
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


