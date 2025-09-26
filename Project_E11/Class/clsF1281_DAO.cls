VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsF1281_DAO"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Private Const MODULE_NAME As String = "clsF1281"

Private Const GET_TYPE As String = "1"
Private Const REF_TYPE As String = "2"

Private Const REF_TYPE_F109 As String = "1"
Private Const REF_TYPE_F128 As String = "2"

Private f140_141_service As clsF140_141_DAO
Private f140_141_data As clsF140_141_DTO

Private serviceName As String

Public Enum LST_REF_DETAIL
   COL_F109_D_ID = 0
   COL_F128_D_ID
   COL_ORDER_DETAIL
   COL_REF_QUANTITY
   COL_REF_PRICE
   COL_REMAIN_QTY
   COL_QUANTITY
   COL_UNIT_ID
   COL_UNIT_NAME
   COL_TOTAL_PRICE
   COL_TOT_REMAIN
   COL_COUNT
End Enum

Private Enum LST_F1281
   COL_F1281_ID = 0
   COL_F1281_NO
   COL_F1281_DATE
   COL_F109_NO
   COL_F128_NO
   COL_REQ_SEQ_NO
   COL_SUPPLIER_NAME
   COL_TOTAL_PAY_AMT
   COL_COUNT
End Enum

Public Enum GET_F1281
   COL_F1281_D_ID = 0
   COL_F109_D_ID
   COL_F128_D_ID
   COL_ORDER_DETAIL
   COL_REF_QUANTITY
   COL_REF_PRICE
   COL_REMAIN_QTY
   COL_QUANTITY
   COL_UNIT_ID
   COL_UNIT_NAME
   COL_TOTAL_PRICE
   COL_TOT_REMAIN
   COL_COUNT
End Enum

Private Enum APPROVE_SERVICE_OPTION
   REQ_APPROVE = 1
   CANCEL_APPROVE
End Enum

Private Enum DEBIT_SERVICE_OPTION
   REQ_DEBIT = 1
   CANCEL_DEBIT
End Enum

Public Enum REPEMSFB09_DETAIL
   COL_F20_NO = 0
   COL_F20_DATE
   COL_COUNT
End Enum

Public Function GetFine(f1281_data As clsF1281_DTO) As Boolean
On Error GoTo ErrHandle

   GetFine = False

   If f1281_data Is Nothing Then GoTo BEFORE_EXIT
   
   f140_141_data.SET_F1281_ID = f1281_data.GET_F1281_ID
   
   If Not f140_141_service.GetFine(f140_141_data) Then GoTo BEFORE_EXIT
   f1281_data.SET_F140_141 = f140_141_data
   
   GetFine = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetFine")
   Err.Raise gErrhandler.LastErrNo, "GetFine", gErrhandler.LastErrMsg
End Function

Public Function GetRefF109(f1281_data As clsF1281_DTO) As Boolean
On Error GoTo ErrHandle

   GetRefF109 = False

   If f1281_data Is Nothing Then GoTo BEFORE_EXIT
      
   Dim CARRAY As CgrdArray
   Dim clsPipe As clsPipeData
   Dim pdata() As String

   Dim retMsg As String
   Dim sIn As Long
   Dim sOut As Long
   Dim retCode As Long
   
   serviceName = "E11_GetRefF109"

   sIn = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, sIn) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "ORG_ID", gUser.org_id) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "PART_TYPE", gCurrAppPartType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "F109_NO", f1281_data.GET_F109_NO) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, serviceName, sIn, sOut) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, sOut, retCode, retMsg, True) Then GoTo BEFORE_EXIT
   
   f1281_data.SET_F109_ID = SASDGetValue(gSaSc, sOut, "F109_ID")
   f1281_data.SET_F109_NO = SASDGetValue(gSaSc, sOut, "F109_NO")
   f1281_data.SET_F109_DATE = SASDGetValue(gSaSc, sOut, "F109_DATE")
   f1281_data.SET_F101_NO = SASDGetValue(gSaSc, sOut, "F101_NO")
   f1281_data.SET_F101_DATE = SASDGetValue(gSaSc, sOut, "F101_DATE")
   f1281_data.SET_CONSIGN_LOC = SASDGetValue(gSaSc, sOut, "CONSIGN_LOC")
   f1281_data.SET_F109_PERIOD_ID = SASDGetValue(gSaSc, sOut, "F109_PERIOD_ID")
   f1281_data.SET_PERIOD_NO = SASDGetValue(gSaSc, sOut, "PERIOD_NO")
   f1281_data.SET_SUPPLIER_ID = SASDGetValue(gSaSc, sOut, "SUPPLIER_ID")
   f1281_data.SET_SUPPLIER_TYPE = SASDGetValue(gSaSc, sOut, "SUPPLIER_TYPE")
   f1281_data.SET_INSUR_PERCENT = SASDGetValue(gSaSc, sOut, "INSUR_PERCENT")
   f1281_data.SET_TOTAL_INSUR_AMT = SASDGetValue(gSaSc, sOut, "INSUR_AMT")
   f1281_data.SET_COMMITTEE1_NAME = SASDGetValue(gSaSc, sOut, "EXAMINE1_NAME")
   f1281_data.SET_COMMITTEE1_POS = SASDGetValue(gSaSc, sOut, "EXAMINE1_POS")
   f1281_data.SET_COMMITTEE1_RES = SASDGetValue(gSaSc, sOut, "EXAMINE1_RES")
   f1281_data.SET_COMMITTEE2_NAME = SASDGetValue(gSaSc, sOut, "EXAMINE2_NAME")
   f1281_data.SET_COMMITTEE2_POS = SASDGetValue(gSaSc, sOut, "EXAMINE2_POS")
   f1281_data.SET_COMMITTEE2_RES = SASDGetValue(gSaSc, sOut, "EXAMINE2_RES")
   f1281_data.SET_COMMITTEE3_NAME = SASDGetValue(gSaSc, sOut, "EXAMINE3_NAME")
   f1281_data.SET_COMMITTEE3_POS = SASDGetValue(gSaSc, sOut, "EXAMINE3_POS")
   f1281_data.SET_COMMITTEE3_RES = SASDGetValue(gSaSc, sOut, "EXAMINE3_RES")
   f1281_data.SET_COMMITTEE4_NAME = SASDGetValue(gSaSc, sOut, "EXAMINE4_NAME")
   f1281_data.SET_COMMITTEE4_POS = SASDGetValue(gSaSc, sOut, "EXAMINE4_POS")
   f1281_data.SET_COMMITTEE4_RES = SASDGetValue(gSaSc, sOut, "EXAMINE4_RES")
   f1281_data.SET_COMMITTEE5_NAME = SASDGetValue(gSaSc, sOut, "EXAMINE5_NAME")
   f1281_data.SET_COMMITTEE5_POS = SASDGetValue(gSaSc, sOut, "EXAMINE5_POS")
   f1281_data.SET_COMMITTEE5_RES = SASDGetValue(gSaSc, sOut, "EXAMINE5_RES")
   f1281_data.SET_PLAN_CODE = SASDGetValue(gSaSc, sOut, "PLAN_CODE")
   f1281_data.SET_FUND_CODE = SASDGetValue(gSaSc, sOut, "FUND_CODE")
   f1281_data.SET_MONEY_CODE = SASDGetValue(gSaSc, sOut, "MONEY_CODE")
   f1281_data.SET_ACT_CODE = SASDGetValue(gSaSc, sOut, "ACT_CODE")
   f1281_data.SET_ACT_NAME = SASDGetValue(gSaSc, sOut, "ACT_NAME")
   
   f1281_data.SET_PAY_TYPE = SASDGetValue(gSaSc, sOut, "PAY_TYPE")
   
   f1281_data.SET_VAT_TYPE = SASDGetValue(gSaSc, sOut, "VAT_TYPE")
   f1281_data.SET_VAT_RATE = SASDGetValue(gSaSc, sOut, "VAT_RATE")
   
   f1281_data.SET_SVC_TYPE = REF_TYPE
   
   GetRefF109 = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetRefF109")
   Err.Raise gErrhandler.LastErrNo, "GetRefF109", gErrhandler.LastErrMsg
End Function

Public Function GetRefF128(f1281_data As clsF1281_DTO) As Boolean
On Error GoTo ErrHandle

   GetRefF128 = False

   If f1281_data Is Nothing Then GoTo BEFORE_EXIT
      
   Dim CARRAY As CgrdArray
   Dim clsPipe As clsPipeData
   Dim pdata() As String

   Dim retMsg As String
   Dim sIn As Long
   Dim sOut As Long
   Dim retCode As Long
   
   serviceName = "E11_GetRefF128"

   sIn = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, sIn) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "ORG_ID", gUser.org_id) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "PART_TYPE", gCurrAppPartType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "BUDGET_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "F128_NO", f1281_data.GET_F128_NO) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, serviceName, sIn, sOut) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, sOut, retCode, retMsg, True) Then GoTo BEFORE_EXIT
   
   f1281_data.SET_F128_ID = SASDGetValue(gSaSc, sOut, "F128_ID")
   f1281_data.SET_F128_NO = SASDGetValue(gSaSc, sOut, "F128_NO")
   f1281_data.SET_F128_DATE = SASDGetValue(gSaSc, sOut, "F128_DATE")
   f1281_data.SET_F101_NO = SASDGetValue(gSaSc, sOut, "F101_NO")
   f1281_data.SET_F101_DATE = SASDGetValue(gSaSc, sOut, "F101_DATE")
   f1281_data.SET_CONSIGN_LOC = SASDGetValue(gSaSc, sOut, "CONSIGN_LOC")
   f1281_data.SET_SUPPLIER_ID = SASDGetValue(gSaSc, sOut, "SUPPLIER_ID")
   f1281_data.SET_SUPPLIER_TYPE = SASDGetValue(gSaSc, sOut, "SUPPLIER_TYPE")
   f1281_data.SET_COMMITTEE1_NAME = SASDGetValue(gSaSc, sOut, "EXAMINE1_NAME")
   f1281_data.SET_COMMITTEE1_POS = SASDGetValue(gSaSc, sOut, "EXAMINE1_POS")
   f1281_data.SET_COMMITTEE1_RES = SASDGetValue(gSaSc, sOut, "EXAMINE1_RES")
   f1281_data.SET_COMMITTEE2_NAME = SASDGetValue(gSaSc, sOut, "EXAMINE2_NAME")
   f1281_data.SET_COMMITTEE2_POS = SASDGetValue(gSaSc, sOut, "EXAMINE2_POS")
   f1281_data.SET_COMMITTEE2_RES = SASDGetValue(gSaSc, sOut, "EXAMINE2_RES")
   f1281_data.SET_COMMITTEE3_NAME = SASDGetValue(gSaSc, sOut, "EXAMINE3_NAME")
   f1281_data.SET_COMMITTEE3_POS = SASDGetValue(gSaSc, sOut, "EXAMINE3_POS")
   f1281_data.SET_COMMITTEE3_RES = SASDGetValue(gSaSc, sOut, "EXAMINE3_RES")
   f1281_data.SET_COMMITTEE4_NAME = SASDGetValue(gSaSc, sOut, "EXAMINE4_NAME")
   f1281_data.SET_COMMITTEE4_POS = SASDGetValue(gSaSc, sOut, "EXAMINE4_POS")
   f1281_data.SET_COMMITTEE4_RES = SASDGetValue(gSaSc, sOut, "EXAMINE4_RES")
   f1281_data.SET_COMMITTEE5_NAME = SASDGetValue(gSaSc, sOut, "EXAMINE5_NAME")
   f1281_data.SET_COMMITTEE5_POS = SASDGetValue(gSaSc, sOut, "EXAMINE5_POS")
   f1281_data.SET_COMMITTEE5_RES = SASDGetValue(gSaSc, sOut, "EXAMINE5_RES")
   f1281_data.SET_PLAN_CODE = SASDGetValue(gSaSc, sOut, "PLAN_CODE")
   f1281_data.SET_FUND_CODE = SASDGetValue(gSaSc, sOut, "FUND_CODE")
   f1281_data.SET_MONEY_CODE = SASDGetValue(gSaSc, sOut, "MONEY_CODE")
   f1281_data.SET_ACT_CODE = SASDGetValue(gSaSc, sOut, "ACT_CODE")
   f1281_data.SET_ACT_NAME = SASDGetValue(gSaSc, sOut, "ACT_NAME")
   
   f1281_data.SET_PAY_TYPE = SASDGetValue(gSaSc, sOut, "PAY_TYPE")
   
   f1281_data.SET_VAT_TYPE = SASDGetValue(gSaSc, sOut, "VAT_TYPE")
   f1281_data.SET_VAT_RATE = SASDGetValue(gSaSc, sOut, "VAT_RATE")

   f1281_data.SET_SVC_TYPE = REF_TYPE

   GetRefF128 = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetRefF128")
   Err.Raise gErrhandler.LastErrNo, "GetRefF128", gErrhandler.LastErrMsg
End Function

Public Function ApprF1281(ByVal serviceOption As String, f1281_data As clsF1281_DTO) As Boolean
On Error GoTo ErrHandle
    
   ApprF1281 = False
   
   If f1281_data Is Nothing Then GoTo BEFORE_EXIT
   
   Dim retMsg As String
   Dim sIn As Long
   Dim sOut As Long
   Dim retCode As Long
   
   serviceName = "E11_ApprF128_1"
   
   sIn = gSaSc.SASDAlloc
      
   If Not SASDClear(gSaSc, sIn) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "F128_1_ID", f1281_data.GET_F1281_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "SERVICE_OPTION", serviceOption) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "CONSIGNEE_NAME", f1281_data.GET_CONSIGNEE_NAME) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "CONSIGNEE_POS", f1281_data.GET_CONSIGNEE_POS) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "CONSIGNEE_DATE", f1281_data.GET_CONSIGNEE_DATE) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, serviceName, sIn, sOut) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Update(gSaSc, sOut, retCode, retMsg, True) Then GoTo BEFORE_EXIT
   
   Select Case serviceOption
      Case APPROVE_SERVICE_OPTION.REQ_APPROVE
         f1281_data.SET_DOC_STATUS = gSTATUS_OK
      
      Case APPROVE_SERVICE_OPTION.CANCEL_APPROVE
         f1281_data.SET_DOC_STATUS = gSTATUS_CANCEL
   End Select
   
   ApprF1281 = True
    
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Call gErrhandler.LogError(MODULE_NAME, "ApprF1281")
   Err.Raise gErrhandler.LastErrNo, "ApprF1281", gErrhandler.LastErrMsg
End Function

Public Function LstF1281(f1281_data As clsF1281_DTO) As Boolean
On Error GoTo ErrHandle

   LstF1281 = False

   If f1281_data Is Nothing Then GoTo BEFORE_EXIT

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

   serviceName = "E11_LstF128_1"

   sIn = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, sIn) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "ORG_ID", gUser.org_id) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "PART_TYPE", gCurrAppPartType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "BUDGET_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "F1281_NO", f1281_data.GET_F1281_NO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "F1281_DATE_FR", f1281_data.GET_F1281_DATE_FR) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "F1281_DATE_TO", f1281_data.GET_F1281_DATE_TO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "DOC_NO", f1281_data.GET_DOC_NO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "REC_SEQ_NO", f1281_data.GET_REC_SEQ_NO) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, serviceName, sIn, sOut) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, sOut, retCode, retMsg, True) Then GoTo BEFORE_EXIT

   Rowcount = gSaSc.SASDGetValue(sOut, "RECORD_COUNT")
   colCount = gSaSc.SASDGetValue(sOut, "COL_COUNT")
   
   If Not CheckColumnEqual(colCount, LST_F1281.COL_COUNT) Then GoTo BEFORE_EXIT
   
   f1281_data.SET_REC_COUNT = Rowcount

   Set clsPipe = New clsPipeData
   If Rowcount > 0 Then

      If Not clsPipe.init(gSaSc, ColumnPipe, Rowcount, colCount, sOut) Then
         GoTo BEFORE_EXIT
      End If

      Call clsPipe.SetValue(LST_F1281.COL_F1281_ID, "F128_1_ID")
      Call clsPipe.SetValue(LST_F1281.COL_F1281_NO, "F1281_NO")
      Call clsPipe.SetValue(LST_F1281.COL_F1281_DATE, "F1281_DATE")
      Call clsPipe.SetValue(LST_F1281.COL_F109_NO, "F109_NO")
      Call clsPipe.SetValue(LST_F1281.COL_F128_NO, "F128_NO")
      Call clsPipe.SetValue(LST_F1281.COL_REQ_SEQ_NO, "REC_SEQ_NO")
      Call clsPipe.SetValue(LST_F1281.COL_SUPPLIER_NAME, "SUPPLIER_NAME")
      Call clsPipe.SetValue(LST_F1281.COL_TOTAL_PAY_AMT, "TOTAL_PAY_AMT")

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

      f1281_data.SET_F1281_ARRAY_D = CARRAY
   End If

   LstF1281 = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Call gErrhandler.LogError(MODULE_NAME, "LstF1281")
   Err.Raise gErrhandler.LastErrNo, "LstF1281", gErrhandler.LastErrMsg
End Function

Public Function LstRefDetail(f1281_data As clsF1281_DTO) As Boolean
On Error GoTo ErrHandle

   LstRefDetail = False

   If f1281_data Is Nothing Then GoTo BEFORE_EXIT

   Dim CARRAY As CgrdArray
   Dim clsPipe As clsPipeData
   Dim pdata() As String
   Dim detailData As String
   Dim detailDelData As String
   
   Dim i As Integer
   Dim j As Integer
   Dim Rowcount As Integer
   Dim colCount As Integer

   Dim retMsg As String
   Dim sIn As Long
   Dim sOut As Long
   Dim retCode As Long

   serviceName = "E11_LstRefDetail"

   sIn = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, sIn) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "PART_TYPE", gCurrAppPartType) Then GoTo BEFORE_EXIT
   
   Select Case f1281_data.GET_REF_TYPE
      Case REF_TYPE_F109
         If Not SASDAddVar(gSaSc, sIn, "F109_ID", f1281_data.GET_F109_ID) Then GoTo BEFORE_EXIT
         detailData = f1281_data.GET_F109_D_ID
         
      Case REF_TYPE_F128
         If Not SASDAddVar(gSaSc, sIn, "F128_ID", f1281_data.GET_F128_ID) Then GoTo BEFORE_EXIT
         detailData = f1281_data.GET_F128_D_ID
   End Select
   
   If val(f1281_data.GET_REC_DEL_COUNT) > 0 Then
      detailDelData = f1281_data.GET_REF_DEL_ID
   End If
   
   If Not SASDAddVar(gSaSc, sIn, "F128_1_ID", f1281_data.GET_F1281_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "REC_COUNT", f1281_data.GET_REC_COUNT) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "REC_DEL_CNT", f1281_data.GET_REC_DEL_COUNT) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "REF_ID", detailData) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "DEL_REF_ID", detailDelData) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, serviceName, sIn, sOut) Then GoTo BEFORE_EXIT
   
   If val(SASDGetValue(gSaSc, sOut, "RET_CODE")) = RET_DATA_NOT_FOUND Then
      Call MsgBox("รายการสิ่งของได้ถูกเลือกไปตรวจรับหมดแล้ว", vbExclamation, MSG_TITLE_EXCLAMATION, , , True)
      GoTo BEFORE_EXIT
   Else
      If Not SASDShow_Return_Get(gSaSc, sOut, retCode, retMsg, False) Then GoTo BEFORE_EXIT
   End If
   
   Rowcount = gSaSc.SASDGetValue(sOut, "REC_COUNT")
   colCount = gSaSc.SASDGetValue(sOut, "COL_COUNT")
   
   If Not CheckColumnEqual(colCount, LST_REF_DETAIL.COL_COUNT) Then GoTo BEFORE_EXIT
   
   f1281_data.SET_REC_COUNT = Rowcount

   Set clsPipe = New clsPipeData
   If Rowcount > 0 Then

      If Not clsPipe.init(gSaSc, ColumnPipe, Rowcount, colCount, sOut) Then
         GoTo BEFORE_EXIT
      End If
      
      Dim colType As String
      
      Select Case gCurrAppPartType
         Case gAppType.App_Part_Type_E
            colType = "D"
            
         Case gAppType.App_Part_Type_P
            colType = "P"
            
         Case gAppType.App_Part_Type_S
            colType = "S"
      End Select

      Call clsPipe.SetValue(LST_REF_DETAIL.COL_F109_D_ID, "F109_" & colType & "_ID")
      Call clsPipe.SetValue(LST_REF_DETAIL.COL_F128_D_ID, "F128_" & colType & "_ID")
      Call clsPipe.SetValue(LST_REF_DETAIL.COL_ORDER_DETAIL, "ORDER_DETAIL")
      Call clsPipe.SetValue(LST_REF_DETAIL.COL_REF_QUANTITY, "REF_QUANTITY")
      Call clsPipe.SetValue(LST_REF_DETAIL.COL_REF_PRICE, "REF_PRICE")
      Call clsPipe.SetValue(LST_REF_DETAIL.COL_REMAIN_QTY, "REMAIN_QTY")
      Call clsPipe.SetValue(LST_REF_DETAIL.COL_QUANTITY, "QUANTITY")
      Call clsPipe.SetValue(LST_REF_DETAIL.COL_UNIT_ID, "UNIT_ID")
      Call clsPipe.SetValue(LST_REF_DETAIL.COL_UNIT_NAME, "UNIT_NAME")
      Call clsPipe.SetValue(LST_REF_DETAIL.COL_TOTAL_PRICE, "TOTAL_PRICE")
      Call clsPipe.SetValue(LST_REF_DETAIL.COL_TOT_REMAIN, "TOT_REMAIN")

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
      
      f1281_data.SET_F1281_ARRAY_LST = CARRAY
   End If
   
   LstRefDetail = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Call gErrhandler.LogError(MODULE_NAME, "LstRefDetail")
   Err.Raise gErrhandler.LastErrNo, "LstRefDetail", gErrhandler.LastErrMsg
End Function

Public Function SendF1281(ByVal serviceOption As String, f1281_data As clsF1281_DTO) As Boolean
On Error GoTo ErrHandle
    
   SendF1281 = False
   
   If f1281_data Is Nothing Then GoTo BEFORE_EXIT
   
   Dim retMsg As String
   Dim sIn As Long
   Dim sOut As Long
   Dim retCode As Long
   
   serviceName = "E11_SendF128_1"
   
   sIn = gSaSc.SASDAlloc
      
   If Not SASDClear(gSaSc, sIn) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "F128_1_ID", f1281_data.GET_F1281_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "SERVICE_OPTION", serviceOption) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, serviceName, sIn, sOut) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Update(gSaSc, sOut, retCode, retMsg, True) Then GoTo BEFORE_EXIT
   
   Select Case serviceOption
      Case DEBIT_SERVICE_OPTION.REQ_DEBIT
         f1281_data.SET_DEBIT_STATUS = DEBIT_STATUS_YES
      
      Case DEBIT_SERVICE_OPTION.CANCEL_DEBIT
         f1281_data.SET_DEBIT_STATUS = DEBIT_STATUS_NO
   End Select
   
   SendF1281 = True
    
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Call gErrhandler.LogError(MODULE_NAME, "SendF1281")
   Err.Raise gErrhandler.LastErrNo, "SendF1281", gErrhandler.LastErrMsg
End Function

Public Function DelF1281(f1281_data As clsF1281_DTO) As Boolean
On Error GoTo ErrHandle

   DelF1281 = False

   If f1281_data Is Nothing Then GoTo BEFORE_EXIT

   Dim retMsg As String
   Dim sIn As Long
   Dim sOut As Long
   Dim retCode As Long
   
   Dim refName As String
   Dim refVal As String
   
   serviceName = "E11_DelF128_1"
   
   sIn = gSaSc.SASDAlloc
   
   Select Case f1281_data.GET_REF_TYPE
      Case REF_TYPE_F109
         refName = "F109_ID"
         refVal = f1281_data.GET_F109_ID
         
      Case REF_TYPE_F128
         refName = "F128_ID"
         refVal = f1281_data.GET_F128_ID
   End Select
   
   If Not SASDClear(gSaSc, sIn) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "F128_1_ID", f1281_data.GET_F1281_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "PART_TYPE", gCurrAppPartType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, refName, refVal) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, serviceName, sIn, sOut) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Delete(gSaSc, sOut, retCode, retMsg, True) Then GoTo BEFORE_EXIT

   DelF1281 = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Call gErrhandler.LogError(MODULE_NAME, "DelF1281")
   Err.Raise gErrhandler.LastErrNo, "DelF1281", gErrhandler.LastErrMsg
End Function

Public Function GetF1281(f1281_data As clsF1281_DTO) As Boolean
On Error GoTo ErrHandle

   GetF1281 = False

   If f1281_data Is Nothing Then GoTo BEFORE_EXIT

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

   serviceName = "E11_GetF128_1"

   sIn = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, sIn) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "F1281_NO", f1281_data.GET_F1281_NO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "ORG_ID", gUser.org_id) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "PART_TYPE", gCurrAppPartType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "BUDGET_TYPE", gCurrBudgetType) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, serviceName, sIn, sOut) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, sOut, retCode, retMsg, True) Then GoTo BEFORE_EXIT

   f1281_data.SET_F1281_ID = SASDGetValue(gSaSc, sOut, "F128_1_ID")
   f1281_data.SET_F1281_NO = SASDGetValue(gSaSc, sOut, "F1281_NO")
   f1281_data.SET_F1281_DATE = SASDGetValue(gSaSc, sOut, "F1281_DATE")
   f1281_data.SET_F109_ID = SASDGetValue(gSaSc, sOut, "F109_ID")
   f1281_data.SET_F128_ID = SASDGetValue(gSaSc, sOut, "F128_ID")
   f1281_data.SET_REC_SEQ_NO = SASDGetValue(gSaSc, sOut, "REC_SEQ_NO")
   f1281_data.SET_REF_TYPE = SASDGetValue(gSaSc, sOut, "REF_TYPE")
   f1281_data.SET_REF_DOC_NO = SASDGetValue(gSaSc, sOut, "REF_DOC_NO")
   f1281_data.SET_REF_DOC_DATE = SASDGetValue(gSaSc, sOut, "REF_DOC_DATE")
   f1281_data.SET_TYPE_DESC = SASDGetValue(gSaSc, sOut, "TYPE_DESC")
   f1281_data.SET_PROCURE_METHOD_DESC = SASDGetValue(gSaSc, sOut, "PROCURE_METHOD_DESC")
   f1281_data.SET_F101_NO = SASDGetValue(gSaSc, sOut, "F101_NO")
   f1281_data.SET_F101_DATE = SASDGetValue(gSaSc, sOut, "F101_DATE")
   f1281_data.SET_CONSIGN_LOC = SASDGetValue(gSaSc, sOut, "CONSIGN_LOC")
   f1281_data.SET_COMMITTEE1_NAME = SASDGetValue(gSaSc, sOut, "EXAMINE1_NAME")
   f1281_data.SET_COMMITTEE1_POS = SASDGetValue(gSaSc, sOut, "EXAMINE1_POS")
   f1281_data.SET_COMMITTEE1_RES = SASDGetValue(gSaSc, sOut, "EXAMINE1_RES")
   f1281_data.SET_COMMITTEE2_NAME = SASDGetValue(gSaSc, sOut, "EXAMINE2_NAME")
   f1281_data.SET_COMMITTEE2_POS = SASDGetValue(gSaSc, sOut, "EXAMINE2_POS")
   f1281_data.SET_COMMITTEE2_RES = SASDGetValue(gSaSc, sOut, "EXAMINE2_RES")
   f1281_data.SET_COMMITTEE3_NAME = SASDGetValue(gSaSc, sOut, "EXAMINE3_NAME")
   f1281_data.SET_COMMITTEE3_POS = SASDGetValue(gSaSc, sOut, "EXAMINE3_POS")
   f1281_data.SET_COMMITTEE3_RES = SASDGetValue(gSaSc, sOut, "EXAMINE3_RES")
   f1281_data.SET_COMMITTEE4_NAME = SASDGetValue(gSaSc, sOut, "EXAMINE4_NAME")
   f1281_data.SET_COMMITTEE4_POS = SASDGetValue(gSaSc, sOut, "EXAMINE4_POS")
   f1281_data.SET_COMMITTEE4_RES = SASDGetValue(gSaSc, sOut, "EXAMINE4_RES")
   f1281_data.SET_COMMITTEE5_NAME = SASDGetValue(gSaSc, sOut, "EXAMINE5_NAME")
   f1281_data.SET_COMMITTEE5_POS = SASDGetValue(gSaSc, sOut, "EXAMINE5_POS")
   f1281_data.SET_COMMITTEE5_RES = SASDGetValue(gSaSc, sOut, "EXAMINE5_RES")
   f1281_data.SET_SUPPLIER_ID = SASDGetValue(gSaSc, sOut, "SUPPLIER_ID")
   f1281_data.SET_SUPPLIER_TYPE = SASDGetValue(gSaSc, sOut, "SUPPLIER_TYPE")
   f1281_data.SET_INSUR_PERCENT = SASDGetValue(gSaSc, sOut, "INSUR_PERCENT")
   f1281_data.SET_TOTAL_INSUR_AMT = SASDGetValue(gSaSc, sOut, "TOTAL_INSUR_AMT")
   f1281_data.SET_TOTAL_FINE_AMT = SASDGetValue(gSaSc, sOut, "TOTAL_FINE_AMT")
   f1281_data.SET_TOTAL_PAY_AMT = SASDGetValue(gSaSc, sOut, "TOTAL_PAY_AMT")
   f1281_data.SET_TOTAL_VAT_AMT = SASDGetValue(gSaSc, sOut, "TOTAL_VAT_AMT")
   f1281_data.SET_VAT_TYPE = SASDGetValue(gSaSc, sOut, "VAT_TYPE")
   f1281_data.SET_VAT_RATE = SASDGetValue(gSaSc, sOut, "VAT_RATE")
   f1281_data.SET_EXPIRE_DATE = SASDGetValue(gSaSc, sOut, "EXPIRE_DATE")
   f1281_data.SET_CONSIGNEE_NAME = SASDGetValue(gSaSc, sOut, "CONSIGNEE_NAME")
   f1281_data.SET_CONSIGNEE_POS = SASDGetValue(gSaSc, sOut, "CONSIGNEE_POS")
   f1281_data.SET_CONSIGNEE_DATE = SASDGetValue(gSaSc, sOut, "CONSIGNEE_DATE")
   f1281_data.SET_BUDGET_YEAR = SASDGetValue(gSaSc, sOut, "BUDGET_YEAR")
   f1281_data.SET_PLAN_CODE = SASDGetValue(gSaSc, sOut, "PLAN_CODE")
   f1281_data.SET_PLAN_NAME = SASDGetValue(gSaSc, sOut, "PLAN_NAME")
   f1281_data.SET_FUND_CODE = SASDGetValue(gSaSc, sOut, "FUND_CODE")
   f1281_data.SET_MONEY_CODE = SASDGetValue(gSaSc, sOut, "MONEY_CODE")
   f1281_data.SET_ACT_CODE = SASDGetValue(gSaSc, sOut, "ACT_CODE")
   f1281_data.SET_ACT_NAME = SASDGetValue(gSaSc, sOut, "ACT_NAME")
   
   f1281_data.SET_BUDGET_CODE = SASDGetValue(gSaSc, sOut, "BUDGET_CODE")
   f1281_data.SET_BUDGET_NAME = SASDGetValue(gSaSc, sOut, "BUDGET_NAME")
   f1281_data.SET_FUND_RESERVE_NO = SASDGetValue(gSaSc, sOut, "FUND_RESERVE_NO")
   f1281_data.SET_AMOUNT = SASDGetValue(gSaSc, sOut, "AMOUNT")
   f1281_data.SET_GF_NO = SASDGetValue(gSaSc, sOut, "GF_NO")
   f1281_data.SET_GF_DATE = SASDGetValue(gSaSc, sOut, "GF_DATE")
   f1281_data.SET_PO_NO = SASDGetValue(gSaSc, sOut, "PO_NO")
   f1281_data.SET_F109_PERIOD_ID = SASDGetValue(gSaSc, sOut, "F109_PERIOD_ID")
   f1281_data.SET_PERIOD_NO = SASDGetValue(gSaSc, sOut, "PERIOD_NO ")
   f1281_data.SET_DOC_STATUS = SASDGetValue(gSaSc, sOut, "DOC_STATUS")
   f1281_data.SET_REMARK = SASDGetValue(gSaSc, sOut, "REMARK")

   f1281_data.SET_MOF_DOC_DATE = SASDGetValue(gSaSc, sOut, "MOF_DOC_DATE")
   f1281_data.SET_MOF_DOC_NO = SASDGetValue(gSaSc, sOut, "MOF_DOC_NO")
   f1281_data.SET_JOURNAL_DATETIME = SASDGetValue(gSaSc, sOut, "JOURNAL_DATETIME")
   f1281_data.SET_FINE_FLAG = SASDGetValue(gSaSc, sOut, "FINE_FLAG")
   f1281_data.SET_FINE_AMOUNT = SASDGetValue(gSaSc, sOut, "FINE_AMOUNT")
   f1281_data.SET_FINE_REMARK = SASDGetValue(gSaSc, sOut, "FINE_REMARK")
   f1281_data.SET_FINE_STATUS = SASDGetValue(gSaSc, sOut, "FINE_STATUS")
   f1281_data.SET_DEBIT_STATUS = SASDGetValue(gSaSc, sOut, "DEBIT_STATUS")

   f1281_data.SET_CREATE_USER = SASDGetValue(gSaSc, sOut, "CREATE_USER")
   f1281_data.SET_CREATE_DATETIME = SASDGetValue(gSaSc, sOut, "CREATE_DATETIME")
   f1281_data.SET_UPDATE_USER = SASDGetValue(gSaSc, sOut, "UPDATE_USER")
   f1281_data.SET_UPDATE_DATETIME = SASDGetValue(gSaSc, sOut, "UPDATE_DATETIME")
   
   f1281_data.SET_PAY_TYPE = SASDGetValue(gSaSc, sOut, "PAY_TYPE")
   
   f1281_data.SET_EDIT_FLAG = SASDGetValue(gSaSc, sOut, "EDIT_DETAIL_FLAG")
   
   Rowcount = gSaSc.SASDGetValue(sOut, "REC_COUNT")
   colCount = gSaSc.SASDGetValue(sOut, "COL_COUNT")
   
   If Not CheckColumnEqual(colCount, GET_F1281.COL_COUNT) Then GoTo BEFORE_EXIT
   
   f1281_data.SET_REC_COUNT = Rowcount

   Set clsPipe = New clsPipeData
   If Rowcount > 0 Then

      If Not clsPipe.init(gSaSc, ColumnPipe, Rowcount, colCount, sOut) Then
         GoTo BEFORE_EXIT
      End If
      
      Dim colType As String
      
      Select Case gCurrAppPartType
         Case gAppType.App_Part_Type_E
            colType = "D"
            
         Case gAppType.App_Part_Type_P
            colType = "P"
            
         Case gAppType.App_Part_Type_S
            colType = "S"
      End Select
      
      Call clsPipe.SetValue(GET_F1281.COL_F1281_D_ID, "F1281_" & colType & "_ID")
      Call clsPipe.SetValue(GET_F1281.COL_F109_D_ID, "F109_" & colType & "_ID")
      Call clsPipe.SetValue(GET_F1281.COL_F128_D_ID, "F128_" & colType & "_ID")
      Call clsPipe.SetValue(GET_F1281.COL_ORDER_DETAIL, "ORDER_DETAIL")
      Call clsPipe.SetValue(GET_F1281.COL_REF_QUANTITY, "REF_QUANTITY")
      Call clsPipe.SetValue(GET_F1281.COL_REF_PRICE, "REF_PRICE")
      Call clsPipe.SetValue(GET_F1281.COL_REMAIN_QTY, "REMAIN_QTY")
      Call clsPipe.SetValue(GET_F1281.COL_QUANTITY, "QUANTITY")
      Call clsPipe.SetValue(GET_F1281.COL_UNIT_ID, "UNIT_ID")
      Call clsPipe.SetValue(GET_F1281.COL_UNIT_NAME, "UNIT_NAME")
      Call clsPipe.SetValue(GET_F1281.COL_TOTAL_PRICE, "TOTAL_PRICE")
      Call clsPipe.SetValue(GET_F1281.COL_TOT_REMAIN, "TOT_REMAIN")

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

      f1281_data.SET_F1281_ARRAY_D = CARRAY
   End If

   f1281_data.SET_SVC_TYPE = GET_TYPE

   Select Case f1281_data.GET_REF_TYPE
      Case REF_TYPE_F109
         f1281_data.SET_F109_NO = f1281_data.GET_REF_DOC_NO
         f1281_data.SET_F109_DATE = f1281_data.GET_REF_DOC_DATE
      
      Case REF_TYPE_F128
         f1281_data.SET_F128_NO = f1281_data.GET_REF_DOC_NO
         f1281_data.SET_F128_DATE = f1281_data.GET_REF_DOC_DATE
   End Select

   GetF1281 = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Call gErrhandler.LogError(MODULE_NAME, "GetF1281")
   Err.Raise gErrhandler.LastErrNo, "GetF1281", gErrhandler.LastErrMsg
End Function

Public Function InsF1281(f1281_data As clsF1281_DTO) As Boolean
On Error GoTo ErrHandle

   InsF1281 = False

   If f1281_data Is Nothing Then GoTo BEFORE_EXIT

   Dim retMsg As String
   Dim sIn As Long
   Dim sOut As Long
   Dim retCode As Long
   Dim partType As String

   serviceName = "E11_InsF128_1"

   sIn = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, sIn) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, sIn, "ORG_ID", gUser.org_id) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "BUDGET_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "SUPPLIER_ID", f1281_data.GET_SUPPLIER_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "SUPPLIER_TYPE", f1281_data.GET_SUPPLIER_TYPE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "F109_PERIOD_ID", f1281_data.GET_F109_PERIOD_ID) Then GoTo BEFORE_EXIT

   If Not AddVarForInsUpd(sIn, f1281_data) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, serviceName, sIn, sOut) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Insert(gSaSc, sOut, retCode, retMsg, True) Then GoTo BEFORE_EXIT
   
   f1281_data.SET_F1281_ID = SASDGetValue(gSaSc, sOut, "F1281_ID")
   
   InsF1281 = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Call gErrhandler.LogError(MODULE_NAME, "InsF1281")
   Err.Raise gErrhandler.LastErrNo, "InsF1281", gErrhandler.LastErrMsg
End Function

Public Function UpdF1281(f1281_data As clsF1281_DTO) As Boolean
On Error GoTo ErrHandle

   UpdF1281 = False

   If f1281_data Is Nothing Then GoTo BEFORE_EXIT

   Dim retMsg As String
   Dim sIn As Long
   Dim sOut As Long
   Dim retCode As Long

   serviceName = "E11_UpdF128_1"

   sIn = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, sIn) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "F128_1_ID", f1281_data.GET_F1281_ID) Then GoTo BEFORE_EXIT

   If Not AddVarForInsUpd(sIn, f1281_data) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, serviceName, sIn, sOut) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Update(gSaSc, sOut, retCode, retMsg, True) Then GoTo BEFORE_EXIT

   UpdF1281 = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Call gErrhandler.LogError(MODULE_NAME, "UpdF1281")
   Err.Raise gErrhandler.LastErrNo, "UpdF1281", gErrhandler.LastErrMsg
End Function

Public Function RepEMSFB09(f1281_data As clsF1281_DTO) As Boolean
On Error GoTo ErrHandle

   RepEMSFB09 = False

   If f1281_data Is Nothing Then GoTo BEFORE_EXIT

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
   
   serviceName = "E11_RepEMSFB09"

   sIn = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, sIn) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "F128_1_ID", f1281_data.GET_F1281_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "PART_TYPE", gCurrAppPartType) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, serviceName, sIn, sOut) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, sOut, retCode, retMsg, True) Then GoTo BEFORE_EXIT
   
   f1281_data.SET_REF_DOC_NO = SASDGetValue(gSaSc, sOut, "REF_DOC_NO")
   f1281_data.SET_REF_DOC_DATE = SASDGetValue(gSaSc, sOut, "REF_DOC_DATE")
   f1281_data.SET_PART_TYPE = SASDGetValue(gSaSc, sOut, "PART_TYPE")
   f1281_data.SET_TYPE_DESC = SASDGetValue(gSaSc, sOut, "TYPE_DESC")
   f1281_data.SET_PROCURE_METHOD_DESC = SASDGetValue(gSaSc, sOut, "PROCURE_METHOD")
   f1281_data.SET_SUPPLIER_TYPE = SASDGetValue(gSaSc, sOut, "SUPPLIER_TYPE")
   f1281_data.SET_SUPPLIER_NAME = SASDGetValue(gSaSc, sOut, "SUPPLIER_NAME")
   f1281_data.SET_CONSIGN_LOC = SASDGetValue(gSaSc, sOut, "CONSIGN_LOC")
   f1281_data.SET_EXPIRE_DATE = SASDGetValue(gSaSc, sOut, "EXPIRE_DATE")
   f1281_data.SET_FINE_FLAG = SASDGetValue(gSaSc, sOut, "FINE_FLAG")
   f1281_data.SET_FINE_AMOUNT = SASDGetValue(gSaSc, sOut, "FINE_AMOUNT")
   
   f1281_data.SET_COMMITTEE1_NAME = SASDGetValue(gSaSc, sOut, "EXAMINE1_NAME")
   f1281_data.SET_COMMITTEE1_POS = SASDGetValue(gSaSc, sOut, "EXAMINE1_POS")
   f1281_data.SET_COMMITTEE1_RES = SASDGetValue(gSaSc, sOut, "EXAMINE1_RES")
   f1281_data.SET_COMMITTEE2_NAME = SASDGetValue(gSaSc, sOut, "EXAMINE2_NAME")
   f1281_data.SET_COMMITTEE2_POS = SASDGetValue(gSaSc, sOut, "EXAMINE2_POS")
   f1281_data.SET_COMMITTEE2_RES = SASDGetValue(gSaSc, sOut, "EXAMINE2_RES")
   f1281_data.SET_COMMITTEE3_NAME = SASDGetValue(gSaSc, sOut, "EXAMINE3_NAME")
   f1281_data.SET_COMMITTEE3_POS = SASDGetValue(gSaSc, sOut, "EXAMINE3_POS")
   f1281_data.SET_COMMITTEE3_RES = SASDGetValue(gSaSc, sOut, "EXAMINE3_RES")
   f1281_data.SET_COMMITTEE4_NAME = SASDGetValue(gSaSc, sOut, "EXAMINE4_NAME")
   f1281_data.SET_COMMITTEE4_POS = SASDGetValue(gSaSc, sOut, "EXAMINE4_POS")
   f1281_data.SET_COMMITTEE4_RES = SASDGetValue(gSaSc, sOut, "EXAMINE4_RES")
   f1281_data.SET_COMMITTEE5_NAME = SASDGetValue(gSaSc, sOut, "EXAMINE5_NAME")
   f1281_data.SET_COMMITTEE5_POS = SASDGetValue(gSaSc, sOut, "EXAMINE5_POS")
   f1281_data.SET_COMMITTEE5_RES = SASDGetValue(gSaSc, sOut, "EXAMINE5_RES")
   f1281_data.SET_CONSIGNEE_NAME = SASDGetValue(gSaSc, sOut, "CONSIGNEE_NAME")
   f1281_data.SET_CONSIGNEE_POS = SASDGetValue(gSaSc, sOut, "CONSIGNEE_POS")
   f1281_data.SET_CONSIGNEE_DATE = SASDGetValue(gSaSc, sOut, "CONSIGNEE_DATE")
   
   f1281_data.SET_BUDGET_YEAR = SASDGetValue(gSaSc, sOut, "BUDGET_YEAR")
   f1281_data.SET_PLAN_CODE = SASDGetValue(gSaSc, sOut, "PLAN_CODE")
   f1281_data.SET_PLAN_NAME = SASDGetValue(gSaSc, sOut, "PLAN_NAME")
   f1281_data.SET_FUND_CODE = SASDGetValue(gSaSc, sOut, "FUND_CODE")
   f1281_data.SET_MONEY_CODE = SASDGetValue(gSaSc, sOut, "MONEY_CODE")
   f1281_data.SET_ACT_CODE = SASDGetValue(gSaSc, sOut, "ACT_CODE")
   f1281_data.SET_ACT_NAME = SASDGetValue(gSaSc, sOut, "ACT_NAME")
   f1281_data.SET_BUDGET_CODE = SASDGetValue(gSaSc, sOut, "BUDGET_CODE")
   f1281_data.SET_BUDGET_NAME = SASDGetValue(gSaSc, sOut, "BUDGET_NAME")
   f1281_data.SET_FUND_RESERVE_NO = SASDGetValue(gSaSc, sOut, "FUND_RESERVE_NO")
   f1281_data.SET_AMOUNT = SASDGetValue(gSaSc, sOut, "AMOUNT")
   f1281_data.SET_GF_NO = SASDGetValue(gSaSc, sOut, "GF_NO")
   f1281_data.SET_GF_DATE = SASDGetValue(gSaSc, sOut, "GF_DATE")
   f1281_data.SET_PO_NO = SASDGetValue(gSaSc, sOut, "PO_NO")
   
   Rowcount = val(gSaSc.SASDGetValue(sOut, "REC_COUNT"))
   colCount = val(gSaSc.SASDGetValue(sOut, "COL_COUNT"))
   
   If Not CheckColumnEqual(colCount, REPEMSFB09_DETAIL.COL_COUNT) Then GoTo BEFORE_EXIT
   
   Set clsPipe = New clsPipeData
   If Rowcount > 0 Then
   
      If Not clsPipe.init(gSaSc, ColumnPipe, Rowcount, colCount, sOut) Then
         GoTo BEFORE_EXIT
      End If
      
      Call clsPipe.SetValue(REPEMSFB09_DETAIL.COL_F20_NO, "F20_NO")
      Call clsPipe.SetValue(REPEMSFB09_DETAIL.COL_F20_DATE, "F20_DATE")
      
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
      
      f1281_data.SET_F1281_ARRAY_D = CARRAY
   End If

   RepEMSFB09 = True
       
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Call gErrhandler.LogError(MODULE_NAME, "RepEMSFB09")
   Err.Raise gErrhandler.LastErrNo, "RepEMSFB09", gErrhandler.LastErrMsg
End Function

Private Function AddVarForInsUpd(ByRef sIn, f1281_data As clsF1281_DTO) As Boolean
On Error GoTo ErrHandle

   AddVarForInsUpd = False

   Dim colType As String
   
   Select Case gCurrAppPartType
      Case gAppType.App_Part_Type_E
         colType = "D"
      
      Case gAppType.App_Part_Type_P
         colType = "P"
      
      Case gAppType.App_Part_Type_S
         colType = "S"
   End Select
   
   If Not SASDAddVar(gSaSc, sIn, "PART_TYPE", gCurrAppPartType) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, sIn, "F109_ID", f1281_data.GET_F109_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "F128_ID", f1281_data.GET_F128_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "F1281_NO", f1281_data.GET_F1281_NO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "F1281_DATE", f1281_data.GET_F1281_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "TYPE_DESC", f1281_data.GET_TYPE_DESC) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "REF_TYPE", f1281_data.GET_REF_TYPE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "TOTAL_INSUR_AMT", f1281_data.GET_TOTAL_INSUR_AMT) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "TOTAL_FINE_AMT", f1281_data.GET_TOTAL_FINE_AMT) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "TOTAL_PAY_AMT", f1281_data.GET_TOTAL_PAY_AMT) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "TOTAL_VAT_AMT", f1281_data.GET_TOTAL_VAT_AMT) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "EXPIRE_DATE", f1281_data.GET_EXPIRE_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "CONSIGNEE_NAME", f1281_data.GET_CONSIGNEE_NAME) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "CONSIGNEE_POS", f1281_data.GET_CONSIGNEE_POS) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "CONSIGNEE_DATE", f1281_data.GET_CONSIGNEE_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "BUDGET_YEAR", f1281_data.GET_BUDGET_YEAR) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "PLAN_CODE", f1281_data.GET_PLAN_CODE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "PLAN_NAME", f1281_data.GET_PLAN_NAME) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "FUND_CODE", f1281_data.GET_FUND_CODE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "MONEY_CODE", f1281_data.GET_MONEY_CODE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "ACT_CODE", f1281_data.GET_ACT_CODE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "ACT_NAME", f1281_data.GET_ACT_NAME) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "BUDGET_CODE", f1281_data.GET_BUDGET_CODE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "BUDGET_NAME", f1281_data.GET_BUDGET_NAME) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "FUND_RESERVE_NO", f1281_data.GET_FUND_RESERVE_NO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "AMOUNT", f1281_data.GET_AMOUNT) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "GF_NO", f1281_data.GET_GF_NO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "GF_DATE", f1281_data.GET_GF_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "PO_NO", f1281_data.GET_PO_NO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "REMARK", f1281_data.GET_REMARK) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "MOF_DOC_DATE", f1281_data.GET_MOF_DOC_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "MOF_DOC_NO", f1281_data.GET_MOF_DOC_NO) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, sIn, "RECORD_COUNT", f1281_data.GET_REC_COUNT) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "F109_" & colType & "_ID", f1281_data.GET_F109_D_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "F128_" & colType & "_ID", f1281_data.GET_F128_D_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "QUANTITY", f1281_data.GET_QUANTITY) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "UNIT_ID", f1281_data.GET_UNIT_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "UNIT", f1281_data.GET_UNIT_NAME) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "TOTAL_PRICE", f1281_data.GET_TOTAL_PRICE) Then GoTo BEFORE_EXIT
   
   AddVarForInsUpd = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddVarForInsUpd")
   Err.Raise gErrhandler.LastErrNo, "AddVarForInsUpd", gErrhandler.LastErrMsg
End Function

Private Sub Class_Initialize()
On Error GoTo ErrHandle
   
   Set f140_141_service = New clsF140_141_DAO
   Set f140_141_data = New clsF140_141_DTO
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Class_Initialize")
   Err.Raise gErrhandler.LastErrNo, "Class_Initialize", gErrhandler.LastErrMsg
End Sub

Private Sub Class_Terminate()
On Error GoTo ErrHandle
   
   Set f140_141_service = Nothing
   Set f140_141_data = Nothing
   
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
