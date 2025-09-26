VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsF122_DAO"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Private Const MODULE_NAME As String = "clsF122"

Private serviceName As String

Private e6_service As clsE6Service_DAO
Private E6_Vat As clsE6Service_DTO
Private e6_supplier As clsE6Service_DTO

Private f101_service As clsF101_DAO
Private f101_data As clsF101_DTO

Private Const DATA_FLAG_F = "F"        ' For Call LstF101
Private Const SERVICE_OPTION = "2"     ' For Call LstF101

Public Enum LST_F122
   COL_F122_ID = 0
   COL_F122_NO
   COL_F122_DATE
   COL_F101_NO
   COL_COUNT
End Enum

Public Enum LST_F122D
   COL_F122_ORDER_NO = 0
   COL_QUANTITY
   COL_ORDER_DETAIL
   COL_OFFER_PRICE
   COL_TOT_OFFER_PRICE
   COL_NEGO_PRICE
   COL_TOT_NEGO_PRICE
   COL_NEGO_PRICE_1
   COL_TOT_NEGO_PRICE_1
   COL_NEGO_PRICE_2
   COL_TOT_NEGO_PRICE_2
   COL_COUNT
End Enum

Public Enum LST_F122D_E
   COL_F101_D_ID = LST_F122D.COL_COUNT
   COL_UNIT_ID
   COL_UNIT_NAME
   COL_EQ_TYPE_CODE
   COL_EQ_TYPE_NAME
   COL_COUNT
End Enum

Public Enum LST_F122D_P
   COL_F101_P_ID = LST_F122D.COL_COUNT
   COL_UNIT_ID
   COL_UNIT_NAME
   COL_OFF_EQ_TYPE_CODE
   COL_OFF_EQ_TYPE_NAME
   COL_ASSET_OFF_EQ_ID
   COL_ASSET_OFF_EQ_CODE
   COL_ASSET_OFF_EQ_NAME
   COL_COUNT
End Enum

Public Enum LST_F122D_S
   COL_F101_S_ID = LST_F122D.COL_COUNT
   COL_UNIT
   COL_COUNT
End Enum

Public Enum GET_F122
   COL_F122_R_ID = 0
   COL_SUPPLIER_ORDER_NO
   COL_SUPPLIER_ID
   COL_SUPPLIER_CODE
   COL_SUPPLIER_NAME
   COL_SUPPLIER_ADDR
   COL_FLAG_SELECT
   COL_VAT_TYPE
   COL_VAT_RATE
   COL_VAT_AMT
   COL_FLAG_ARREAR
   COL_TOT_AMT_OFFER
   COL_TOT_AMT_NEGO
   COL_TOT_AMT_OFFER_NOVAT
   COL_TOT_AMT_NEGO_NOVAT
   COL_COUNT
End Enum

Public Enum REPEMSFB04_DETAIL
   COL_F122_ORDER_NO
   COL_QUANTITY
   COL_UNIT_NAME
   COL_ORDER_DETAIL
   COL_LAST_PRICE
   COL_SUPPLIER_CODE
   COL_SUPPLIER_NAME
   COL_OFFER_PRICE
   COL_NEGO_PRICE
   COL_NEGO_PRICE_1
   COL_NEGO_PRICE_2
   COL_VAT_TYPE
   COL_VAT_RATE
   COL_VAT_AMT
   COL_TOT_AMT_NEGO
   COL_TOT_AMT_NEGO_NOVAT
   COL_COUNT
End Enum

Public Function GetVat(vatDate As String, f122_data As clsF122_DTO) As Boolean
On Error GoTo ErrHandle
    
   GetVat = False
   
   If f122_data Is Nothing Then GoTo BEFORE_EXIT
   
   E6_Vat.SET_VAT_DATE = vatDate
   
   If Not e6_service.GetVat(E6_Vat) Then GoTo BEFORE_EXIT
   f122_data.SET_E6_VAT = E6_Vat
   
   GetVat = True
       
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetVat")
   Err.Raise gErrhandler.LastErrNo, "GetVat", gErrhandler.LastErrMsg
End Function

Public Function GetSupplier(supplierCode As String, f122_data As clsF122_DTO) As Boolean
On Error GoTo ErrHandle
    
   GetSupplier = False
   
   If f122_data Is Nothing Then GoTo BEFORE_EXIT
   
   e6_supplier.SET_SUPPLIER_CODE = supplierCode
   
   If Not e6_service.GetSupplier(e6_supplier) Then GoTo BEFORE_EXIT
   f122_data.SET_E6_SUPPLIER = e6_supplier
   
   GetSupplier = True
       
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetSupplier")
   Err.Raise gErrhandler.LastErrNo, "GetSupplier", gErrhandler.LastErrMsg
End Function

Public Function GetF101(ByVal f101_no As String, f122_data As clsF122_DTO) As Boolean
On Error GoTo ErrHandle
    
   GetF101 = False
   
   If f122_data Is Nothing Then GoTo BEFORE_EXIT
   
   f101_data.SET_SUBJECT = ""
   f101_data.SET_F101_NO = f101_no
   f101_data.SET_F101_DATE_FR = ""
   f101_data.SET_F101_DATE_TO = ""
   
   'Change From GetF101 -> LstF101
   If Not f101_service.LstF101(SERVICE_OPTION, f101_data, DATA_FLAG_F) Then GoTo BEFORE_EXIT
   f122_data.SET_F101_ID = f101_data.GET_CARRAY.data(1, LST_F101.COL_F101_ID)
   f122_data.SET_F101_NO = f101_data.GET_CARRAY.data(1, LST_F101.COL_F101_NO)
   f122_data.SET_F101_DATE = f101_data.GET_CARRAY.data(1, LST_F101.COL_F101_DATE)
   
   GetF101 = True
       
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetF101")
   Err.Raise gErrhandler.LastErrNo, "GetF101", gErrhandler.LastErrMsg
End Function

Public Function RepEMSFB04(f122_data As clsF122_DTO) As Boolean
On Error GoTo ErrHandle

   RepEMSFB04 = False

   If f101_data Is Nothing Then GoTo BEFORE_EXIT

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
   
   serviceName = "E11_RepEMSFB04"

   sIn = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, sIn) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "F122_ID", f122_data.GET_F122_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "PART_TYPE", gCurrAppPartType) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, serviceName, sIn, sOut) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, sOut, retCode, retMsg, True) Then GoTo BEFORE_EXIT
   
   f122_data.SET_F122_NO = gSaSc.SASDGetValue(sOut, "F122_NO")
   f122_data.SET_F122_DATE = gSaSc.SASDGetValue(sOut, "F122_DATE")
   f122_data.SET_BID_DATE = gSaSc.SASDGetValue(sOut, "BID_DATE")
   f122_data.SET_BID_TIME = gSaSc.SASDGetValue(sOut, "BID_TIME")
   
   Rowcount = val(gSaSc.SASDGetValue(sOut, "RECORD_COUNT"))
   colCount = val(gSaSc.SASDGetValue(sOut, "COL_COUNT"))
   
   If Not CheckColumnEqual(colCount, REPEMSFB04_DETAIL.COL_COUNT) Then GoTo BEFORE_EXIT
   
   Set clsPipe = New clsPipeData
   If Rowcount > 0 Then
   
      If Not clsPipe.init(gSaSc, ColumnPipe, Rowcount, colCount, sOut) Then
         GoTo BEFORE_EXIT
      End If

      Call clsPipe.SetValue(REPEMSFB04_DETAIL.COL_F122_ORDER_NO, "F122_ORDER_NO")
      Call clsPipe.SetValue(REPEMSFB04_DETAIL.COL_QUANTITY, "QUANTITY")
      Call clsPipe.SetValue(REPEMSFB04_DETAIL.COL_UNIT_NAME, "UNIT_NAME")
      Call clsPipe.SetValue(REPEMSFB04_DETAIL.COL_ORDER_DETAIL, "ORDER_DETAIL")
      Call clsPipe.SetValue(REPEMSFB04_DETAIL.COL_LAST_PRICE, "LAST_PRICE")
      Call clsPipe.SetValue(REPEMSFB04_DETAIL.COL_SUPPLIER_CODE, "SUPPLIER_CODE")
      Call clsPipe.SetValue(REPEMSFB04_DETAIL.COL_SUPPLIER_NAME, "SUPPLIER_NAME")
      Call clsPipe.SetValue(REPEMSFB04_DETAIL.COL_OFFER_PRICE, "OFFER_PRICE")
      Call clsPipe.SetValue(REPEMSFB04_DETAIL.COL_NEGO_PRICE, "NEGO_PRICE")
      Call clsPipe.SetValue(REPEMSFB04_DETAIL.COL_NEGO_PRICE_1, "NEGO_PRICE_1")
      Call clsPipe.SetValue(REPEMSFB04_DETAIL.COL_NEGO_PRICE_2, "NEGO_PRICE_2")
      Call clsPipe.SetValue(REPEMSFB04_DETAIL.COL_VAT_TYPE, "VAT_TYPE")
      Call clsPipe.SetValue(REPEMSFB04_DETAIL.COL_VAT_RATE, "VAT_RATE")
      Call clsPipe.SetValue(REPEMSFB04_DETAIL.COL_VAT_AMT, "VAT_AMT")
      Call clsPipe.SetValue(REPEMSFB04_DETAIL.COL_TOT_AMT_NEGO, "TOT_AMT_NEGO")
      Call clsPipe.SetValue(REPEMSFB04_DETAIL.COL_TOT_AMT_NEGO_NOVAT, "TOT_AMT_NEGO_NOVAT")
      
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
      
      f122_data.SET_F122_ARRAY_M = CARRAY
   End If

   RepEMSFB04 = True
       
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Call gErrhandler.LogError(MODULE_NAME, "RepEMSFB04")
   Err.Raise gErrhandler.LastErrNo, "RepEMSFB04", gErrhandler.LastErrMsg
End Function

Public Function LstF122(f122_data As clsF122_DTO) As Boolean
On Error GoTo ErrHandle
    
   LstF122 = False
   
   If f122_data Is Nothing Then GoTo BEFORE_EXIT
   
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
   
   serviceName = "E11_LstF122"
   
   sIn = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, sIn) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "ORG_ID", gUser.org_id) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "PART_TYPE", gCurrAppPartType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "FLAG_QUALIFY", f122_data.GET_FLAG_QUALIFY) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "F101_NO", f122_data.GET_F101_NO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "F122_NO", f122_data.GET_F122_NO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "F122_DATE_FR", f122_data.GET_F122_DATE_FR) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "F122_DATE_TO", f122_data.GET_F122_DATE_TO) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, serviceName, sIn, sOut) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, sOut, retCode, retMsg, True) Then GoTo BEFORE_EXIT
   
   Rowcount = gSaSc.SASDGetValue(sOut, "RECORD_COUNT")
   colCount = gSaSc.SASDGetValue(sOut, "COL_COUNT")
   
   If Not CheckColumnEqual(colCount, LST_F122.COL_COUNT) Then GoTo BEFORE_EXIT
   
   f122_data.SET_REC_COUNT = Rowcount
   
   Set clsPipe = New clsPipeData
   If Rowcount > 0 Then
           
      If Not clsPipe.init(gSaSc, ColumnPipe, Rowcount, colCount, sOut) Then
         GoTo BEFORE_EXIT
      End If
      
      Call clsPipe.SetValue(LST_F122.COL_F122_ID, "F122_ID")
      Call clsPipe.SetValue(LST_F122.COL_F122_NO, "F122_NO")
      Call clsPipe.SetValue(LST_F122.COL_F122_DATE, "F122_DATE")
      Call clsPipe.SetValue(LST_F122.COL_F101_NO, "F101_NO")
         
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
         
      f122_data.SET_F122_ARRAY_M = CARRAY
   End If
   
   LstF122 = True
       
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Call gErrhandler.LogError(MODULE_NAME, "LstF122")
   Err.Raise gErrhandler.LastErrNo, "LstF122", gErrhandler.LastErrMsg
End Function

Public Function LstF122D(f122_data As clsF122_DTO) As Boolean
On Error GoTo ErrHandle
    
   LstF122D = False
   
   If f122_data Is Nothing Then GoTo BEFORE_EXIT
   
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
   
   serviceName = "E11_LstF122D"
   
   sIn = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, sIn) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "F122_R_ID", f122_data.GET_F122_R_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "PART_TYPE", gCurrAppPartType) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, serviceName, sIn, sOut) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, sOut, retCode, retMsg, True) Then GoTo BEFORE_EXIT
   
   f122_data.SET_F122_NO = gSaSc.SASDGetValue(sOut, "F122_NO")
   f122_data.SET_F122_DATE = gSaSc.SASDGetValue(sOut, "F122_DATE")
   f122_data.SET_BID_DATE = gSaSc.SASDGetValue(sOut, "BID_DATE")
   f122_data.SET_BID_TIME = gSaSc.SASDGetValue(sOut, "BID_TIME")
   f122_data.SET_REMARK = gSaSc.SASDGetValue(sOut, "REMARK")
   f122_data.SET_SUPPLIER_CODE = gSaSc.SASDGetValue(sOut, "SUPPLIER_CODE")
   f122_data.SET_SUPPLIER_NAME = gSaSc.SASDGetValue(sOut, "SUPPLIER_NAME")
   f122_data.SET_F101_NO = gSaSc.SASDGetValue(sOut, "F101_NO")
   f122_data.SET_VAT_TYPE = gSaSc.SASDGetValue(sOut, "VAT_TYPE")
   f122_data.SET_VAT_RATE = gSaSc.SASDGetValue(sOut, "VAT_RATE")
   f122_data.SET_CREATE_USER = gSaSc.SASDGetValue(sOut, "CREATE_USER")
   f122_data.SET_CREATE_DATETIME = gSaSc.SASDGetValue(sOut, "CREATE_DATETIME")
   f122_data.SET_UPDATE_USER = gSaSc.SASDGetValue(sOut, "UPDATE_USER")
   f122_data.SET_UPDATE_DATETIME = gSaSc.SASDGetValue(sOut, "UPDATE_DATETIME")
   
   Rowcount = gSaSc.SASDGetValue(sOut, "REC_COUNT")
   colCount = gSaSc.SASDGetValue(sOut, "COL_COUNT")
   
   Dim vbCol As Integer
   
   Select Case gCurrAppPartType
      Case gAppType.App_Part_Type_E
         vbCol = LST_F122D_E.COL_COUNT
         
      Case gAppType.App_Part_Type_P
         vbCol = LST_F122D_P.COL_COUNT
         
      Case gAppType.App_Part_Type_S
         vbCol = LST_F122D_S.COL_COUNT
   End Select
   
   If Not CheckColumnEqual(colCount, vbCol) Then GoTo BEFORE_EXIT
   
   f122_data.SET_REC_COUNT = Rowcount
   
   Set clsPipe = New clsPipeData
   If Rowcount > 0 Then
      If Not clsPipe.init(gSaSc, ColumnPipe, Rowcount, colCount, sOut) Then
         GoTo BEFORE_EXIT
      End If
      
      Call clsPipe.SetValue(LST_F122D.COL_F122_ORDER_NO, "F122_ORDER_NO")
      Call clsPipe.SetValue(LST_F122D.COL_QUANTITY, "QUANTITY")
      Call clsPipe.SetValue(LST_F122D.COL_ORDER_DETAIL, "ORDER_DETAIL")
      Call clsPipe.SetValue(LST_F122D.COL_OFFER_PRICE, "OFFER_PRICE")
      Call clsPipe.SetValue(LST_F122D.COL_TOT_OFFER_PRICE, "TOT_OFFER_PRICE")
      Call clsPipe.SetValue(LST_F122D.COL_NEGO_PRICE, "NEGO_PRICE")
      Call clsPipe.SetValue(LST_F122D.COL_TOT_NEGO_PRICE, "TOT_NEGO_PRICE")
      Call clsPipe.SetValue(LST_F122D.COL_NEGO_PRICE_1, "NEGO_PRICE_1")
      Call clsPipe.SetValue(LST_F122D.COL_TOT_NEGO_PRICE_1, "TOT_NEGO_PRICE_1")
      Call clsPipe.SetValue(LST_F122D.COL_NEGO_PRICE_2, "NEGO_PRICE_2")
      Call clsPipe.SetValue(LST_F122D.COL_TOT_NEGO_PRICE_2, "TOT_NEGO_PRICE_2")
      
      Select Case gCurrAppPartType
         Case gAppType.App_Part_Type_E
            Call clsPipe.SetValue(LST_F122D_E.COL_F101_D_ID, "F101_D_ID")
            Call clsPipe.SetValue(LST_F122D_E.COL_UNIT_ID, "UNIT_ID")
            Call clsPipe.SetValue(LST_F122D_E.COL_UNIT_NAME, "UNIT_NAME")
            Call clsPipe.SetValue(LST_F122D_E.COL_EQ_TYPE_CODE, "EQ_TYPE_CODE")
            Call clsPipe.SetValue(LST_F122D_E.COL_EQ_TYPE_NAME, "EQ_TYPE_NAME")
         
         Case gAppType.App_Part_Type_P
            Call clsPipe.SetValue(LST_F122D_P.COL_F101_P_ID, "F101_P_ID")
            Call clsPipe.SetValue(LST_F122D_P.COL_UNIT_ID, "UNIT_ID")
            Call clsPipe.SetValue(LST_F122D_P.COL_UNIT_NAME, "UNIT_NAME")
            Call clsPipe.SetValue(LST_F122D_P.COL_OFF_EQ_TYPE_CODE, "OFF_EQ_TYPE_CODE")
            Call clsPipe.SetValue(LST_F122D_P.COL_OFF_EQ_TYPE_NAME, "OFF_EQ_TYPE_NAME")
            Call clsPipe.SetValue(LST_F122D_P.COL_ASSET_OFF_EQ_ID, "ASSET_OFF_EQ_ID")
            Call clsPipe.SetValue(LST_F122D_P.COL_ASSET_OFF_EQ_CODE, "ASSET_OFF_EQ_CODE")
            Call clsPipe.SetValue(LST_F122D_P.COL_ASSET_OFF_EQ_NAME, "ASSET_OFF_EQ_NAME")
         
         Case gAppType.App_Part_Type_S
            Call clsPipe.SetValue(LST_F122D_S.COL_F101_S_ID, "F101_S_ID")
            Call clsPipe.SetValue(LST_F122D_S.COL_UNIT, "UNIT")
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
         
      f122_data.SET_F122_ARRAY_D = CARRAY
   End If
   
   LstF122D = True
       
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Call gErrhandler.LogError(MODULE_NAME, "LstF122D")
   Err.Raise gErrhandler.LastErrNo, "LstF122D", gErrhandler.LastErrMsg
End Function

Public Function DelF122(f122_data As clsF122_DTO) As Boolean
On Error GoTo ErrHandle
    
   DelF122 = False
   
   If f122_data Is Nothing Then GoTo BEFORE_EXIT
   
   Dim retMsg As String
   Dim sIn As Long
   Dim sOut As Long
   Dim retCode As Long

   serviceName = "E11_DelF122"
   
   sIn = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, sIn) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "F122_ID", f122_data.GET_F122_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "F101_ID", f122_data.GET_F101_ID) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, serviceName, sIn, sOut) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Delete(gSaSc, sOut, retCode, retMsg, True) Then GoTo BEFORE_EXIT
   
   DelF122 = True
       
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Call gErrhandler.LogError(MODULE_NAME, "DelF122")
   Err.Raise gErrhandler.LastErrNo, "DelF122", gErrhandler.LastErrMsg
End Function

Public Function GetF122(f122_data As clsF122_DTO) As Boolean
On Error GoTo ErrHandle
    
   GetF122 = False
   
   If f122_data Is Nothing Then GoTo BEFORE_EXIT
   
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

   serviceName = "E11_GetF122"
   
   sIn = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, sIn) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "F122_NO", f122_data.GET_F122_NO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "ORG_ID", gUser.org_id) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "PART_TYPE", gCurrAppPartType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, serviceName, sIn, sOut) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, sOut, retCode, retMsg, True) Then GoTo BEFORE_EXIT
   
   f122_data.SET_F101_ID = gSaSc.SASDGetValue(sOut, "F101_ID")
   f122_data.SET_F101_NO = gSaSc.SASDGetValue(sOut, "F101_NO")
   f122_data.SET_F101_DATE = gSaSc.SASDGetValue(sOut, "F101_DATE")
   f122_data.SET_F122_ID = gSaSc.SASDGetValue(sOut, "F122_ID")
   f122_data.SET_F122_NO = gSaSc.SASDGetValue(sOut, "F122_NO")
   f122_data.SET_F122_DATE = gSaSc.SASDGetValue(sOut, "F122_DATE")
   f122_data.SET_BID_DATE = gSaSc.SASDGetValue(sOut, "BID_DATE")
   f122_data.SET_BID_TIME = gSaSc.SASDGetValue(sOut, "BID_TIME")
   f122_data.SET_REMARK = gSaSc.SASDGetValue(sOut, "REMARK")
   f122_data.SET_DOC_STATUS = gSaSc.SASDGetValue(sOut, "DOC_STATUS")
   f122_data.SET_DOC_STATUS_DESC = gSaSc.SASDGetValue(sOut, "DOC_STATUS_DESC")
   f122_data.SET_FLAG_QUALIFY = gSaSc.SASDGetValue(sOut, "FLAG_QUALIFY")
   f122_data.SET_CREATE_USER = gSaSc.SASDGetValue(sOut, "CREATE_USER")
   f122_data.SET_CREATE_DATETIME = gSaSc.SASDGetValue(sOut, "CREATE_DATETIME")
   f122_data.SET_UPDATE_USER = gSaSc.SASDGetValue(sOut, "UPDATE_USER")
   f122_data.SET_UPDATE_DATETIME = gSaSc.SASDGetValue(sOut, "UPDATE_DATETIME")
   
   Rowcount = gSaSc.SASDGetValue(sOut, "R_REC_COUNT")
   colCount = gSaSc.SASDGetValue(sOut, "COL_COUNT")
   
   If Not CheckColumnEqual(colCount, GET_F122.COL_COUNT) Then GoTo BEFORE_EXIT
   
   f122_data.SET_R_REC_COUNT = Rowcount
   
   Set clsPipe = New clsPipeData
   If Rowcount > 0 Then
           
      If Not clsPipe.init(gSaSc, ColumnPipe, Rowcount, colCount, sOut) Then
         GoTo BEFORE_EXIT
      End If
      
      Call clsPipe.SetValue(GET_F122.COL_F122_R_ID, "F122_R_ID")
      Call clsPipe.SetValue(GET_F122.COL_SUPPLIER_ORDER_NO, "SUPPLIER_ORDER_NO")
      Call clsPipe.SetValue(GET_F122.COL_SUPPLIER_ID, "SUPPLIER_ID")
      Call clsPipe.SetValue(GET_F122.COL_SUPPLIER_CODE, "SUPPLIER_CODE")
      Call clsPipe.SetValue(GET_F122.COL_SUPPLIER_NAME, "SUPPLIER_NAME")
      Call clsPipe.SetValue(GET_F122.COL_SUPPLIER_ADDR, "SUPPLIER_ADDRESS")
      Call clsPipe.SetValue(GET_F122.COL_FLAG_SELECT, "FLAG_SELECT")
      Call clsPipe.SetValue(GET_F122.COL_VAT_TYPE, "VAT_TYPE")
      Call clsPipe.SetValue(GET_F122.COL_VAT_RATE, "VAT_RATE")
      Call clsPipe.SetValue(GET_F122.COL_VAT_AMT, "VAT_AMT")
      Call clsPipe.SetValue(GET_F122.COL_FLAG_ARREAR, "FLAG_ARREAR")
      Call clsPipe.SetValue(GET_F122.COL_TOT_AMT_OFFER, "TOT_AMT_OFFER")
      Call clsPipe.SetValue(GET_F122.COL_TOT_AMT_NEGO, "TOT_AMT_NEGO")
      Call clsPipe.SetValue(GET_F122.COL_TOT_AMT_OFFER_NOVAT, "TOT_AMT_OFFER_NOVAT")
      Call clsPipe.SetValue(GET_F122.COL_TOT_AMT_NEGO_NOVAT, "TOT_AMT_NEGO_NOVAT")
      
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
         
      f122_data.SET_F122_ARRAY_M = CARRAY
   End If
   
   GetF122 = True
       
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Call gErrhandler.LogError(MODULE_NAME, "GetF122")
   Err.Raise gErrhandler.LastErrNo, "GetF122", gErrhandler.LastErrMsg
End Function

Public Function InsF122(f122_data As clsF122_DTO) As Boolean
On Error GoTo ErrHandle
    
   InsF122 = False
   
   If f122_data Is Nothing Then GoTo BEFORE_EXIT
   
   Dim retMsg As String
   Dim sIn As Long
   Dim sOut As Long
   Dim retCode As Long

   serviceName = "E11_InsF122"
   
   sIn = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, sIn) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, sIn, "ORG_ID", gUser.org_id) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "F101_ID", f122_data.GET_F101_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "F101_NO", f122_data.GET_F101_NO) Then GoTo BEFORE_EXIT
   
   If Not AddVarForInsUpd(sIn, f122_data) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, serviceName, sIn, sOut) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Insert(gSaSc, sOut, retCode, retMsg, True) Then GoTo BEFORE_EXIT
   
   f122_data.SET_F122_ID = gSaSc.SASDGetValue(sOut, "F122_ID")
   
   InsF122 = True
       
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Call gErrhandler.LogError(MODULE_NAME, "InsF122")
   Err.Raise gErrhandler.LastErrNo, "InsF122", gErrhandler.LastErrMsg
End Function

Public Function UpdF122(f122_data As clsF122_DTO) As Boolean
On Error GoTo ErrHandle
    
   UpdF122 = False
   
   If f122_data Is Nothing Then GoTo BEFORE_EXIT
   
   Dim retMsg As String
   Dim sIn As Long
   Dim sOut As Long
   Dim retCode As Long

   serviceName = "E11_UpdF122"
   
   sIn = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, sIn) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "F122_ID", f122_data.GET_F122_ID) Then GoTo BEFORE_EXIT
   
   If Not AddVarForInsUpd(sIn, f122_data) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, sIn, "F122_R_ID", f122_data.GET_F122_R_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "FLAG_ARREAR", f122_data.GET_FLAG_ARREAR) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, serviceName, sIn, sOut) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Update(gSaSc, sOut, retCode, retMsg, True) Then GoTo BEFORE_EXIT
   
   UpdF122 = True
       
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Call gErrhandler.LogError(MODULE_NAME, "UpdF122")
   Err.Raise gErrhandler.LastErrNo, "UpdF122", gErrhandler.LastErrMsg
End Function

Public Function UpdF122D(f122_data As clsF122_DTO) As Boolean
On Error GoTo ErrHandle
    
   UpdF122D = False
   
   If f122_data Is Nothing Then GoTo BEFORE_EXIT
   
   Dim f101Name As String
   
   Select Case gCurrAppPartType
      Case gAppType.App_Part_Type_E
         f101Name = "F101_D_ID"
         
      Case gAppType.App_Part_Type_P
         f101Name = "F101_P_ID"
         
      Case gAppType.App_Part_Type_S
         f101Name = "F101_S_ID"
   End Select
   
   Dim retMsg As String
   Dim sIn As Long
   Dim sOut As Long
   Dim retCode As Long

   serviceName = "E11_UpdF122D"
   
   sIn = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, sIn) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "F122_R_ID", f122_data.GET_F122_R_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "F122_ID", f122_data.GET_F122_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "PART_TYPE", gCurrAppPartType) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, sIn, "REC_COUNT", f122_data.GET_REC_COUNT) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, f101Name, f122_data.GET_F101_D_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "OFFER_PRICE", f122_data.GET_OFFER_PRICE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "NEGO_PRICE_1", f122_data.GET_NEGO_PRICE_1) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "NEGO_PRICE_2", f122_data.GET_NEGO_PRICE_2) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "QUANTITY", f122_data.GET_QUANTITY) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, serviceName, sIn, sOut) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Update(gSaSc, sOut, retCode, retMsg, True) Then GoTo BEFORE_EXIT
   
   UpdF122D = True
       
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Call gErrhandler.LogError(MODULE_NAME, "UpdF122D")
   Err.Raise gErrhandler.LastErrNo, "UpdF122D", gErrhandler.LastErrMsg
End Function

Private Function AddVarForInsUpd(ByRef sIn, f122_data As clsF122_DTO) As Boolean
On Error GoTo ErrHandle
    
   AddVarForInsUpd = False

   If Not SASDAddVar(gSaSc, sIn, "PART_TYPE", gCurrAppPartType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "F122_NO", f122_data.GET_F122_NO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "F122_DATE", f122_data.GET_F122_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "BID_DATE", f122_data.GET_BID_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "BID_TIME", f122_data.GET_BID_TIME) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "REMARK", f122_data.GET_REMARK) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "FLAG_QUALIFY", f122_data.GET_FLAG_QUALIFY) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "R_REC_COUNT", f122_data.GET_R_REC_COUNT) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, sIn, "SUPPLIER_ORDER_NO", f122_data.GET_SUPPLIER_ORDER_NO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "SUPPLIER_ID", f122_data.GET_SUPPLIER_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "FLAG_SELECT", f122_data.GET_FLAG_SELECT) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "VAT_TYPE", f122_data.GET_VAT_TYPE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "VAT_RATE", f122_data.GET_VAT_RATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "VAT_AMT", f122_data.GET_VAT_AMT) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "TOT_AMT_OFFER", f122_data.GET_TOT_AMT_OFFER) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "TOT_AMT_NEGO", f122_data.GET_TOT_AMT_NEGO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "TOT_AMT_OFFER_NOVAT", f122_data.GET_TOT_AMT_OFFER_NOVAT) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "TOT_AMT_NEGO_NOVAT", f122_data.GET_TOT_AMT_NEGO_NOVAT) Then GoTo BEFORE_EXIT
    
   AddVarForInsUpd = True
    
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddVarForInsUpd")
   Err.Raise gErrhandler.LastErrNo, "AddVarForInsUpd", gErrhandler.LastErrMsg
End Function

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
