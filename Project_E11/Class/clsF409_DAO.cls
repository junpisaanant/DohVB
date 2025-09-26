VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsF409_DAO"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Private Const MODULE_NAME As String = "clsF409"

Private serviceName As String

Public Enum GCOL_F409_D
   C_ORDER_NO_D = 0
   C_OFF_EQ_NO
   C_ASSET_OFF_EQ_NAME
   C_REPAIR_DESC_D
   C_QUANTITY
   C_REMARK_D
   C_REPAIR_QUANTITY
   
   'hide
   
   C_UNIT
   C_F409_D_ID
   C_OFF_EQ_ID
   C_RECEIVE_DATE
   C_COUNT
End Enum

Public Enum GCOL_F409_D2
   C_ORDER_NO_R = 0
   C_REPAIR_DESC_R
   C_COUNT
End Enum

Public Enum GCOL_F409_S
   C_ORDER_NO_S
   C_OFF_EQ_NO_S
   C_ASSET_OFF_EQ_NAME_S
   C_SERVICE_DESC_S
   C_QUANTITY_S
   C_UNIT_S
   C_PRICE_S
   'hide
   C_OFF_EQ_ID_S
   C_COUNT
End Enum

Public Enum GCOL_LST_F409
   C_F409_NO = 0
   C_F409_DATE
   C_DEPARTMENT
   C_SECTION
   C_DOC_STATUS
   C_REMARK
   'hide
   C_F409_ID
   C_CREATE_USER
   C_CREATE_DATETIME
   C_UPDATE_USER
   C_UPDATE_DATETIME
   C_COUNT
End Enum

Public Function GetF409(f409_data As clsF409_DTO) As Boolean
On Error GoTo ErrHandle

   GetF409 = False

   If f409_data Is Nothing Then GoTo BEFORE_EXIT

   Dim CARRAY As CgrdArray
   Dim CARRAY_D2() As CgrdArray
   Dim clsPipe As clsPipeData
   Dim pdata() As String

   Dim i As Integer
   Dim j As Integer
   Dim index_d2 As Integer
   Dim rowCount As Integer
   Dim colCount As Integer
   Dim strTmp As String

   Dim retMsg As String
   Dim sIn As Long
   Dim sOut As Long
   Dim retCode As Long

   serviceName = "E11_GetF409"
   sIn = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, sIn) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "ORG_ID", gUser.org_id) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "BUDGET_TYPE", gCurrBudgetType) Then GoTo BEFORE_EXIT
   
   If Len(f409_data.GET_F409_ID) > 0 Then
      If Not SASDAddVar(gSaSc, sIn, "F409_ID", f409_data.GET_F409_ID) Then GoTo BEFORE_EXIT
   ElseIf Len(f409_data.GET_F409_NO) > 0 Then
      If Not SASDAddVar(gSaSc, sIn, "F409_NO", f409_data.GET_F409_NO) Then GoTo BEFORE_EXIT
   Else
      Call MsgBox("Coding << BUG >> F409_NO && F409_ID are gone", vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If
'   If Len(f409_data.GET_DOC_STATUS) > 0 Then
'      If Not SASDAddVar(gSaSc, sIn, "DOC_STATUS", f409_data.GET_DOC_STATUS) Then GoTo BEFORE_EXIT
'   End If
   
   If Not CallService(gSaSc, serviceName, sIn, sOut) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, sOut, retCode, retMsg, True) Then GoTo BEFORE_EXIT

   f409_data.SET_F409_ID = SASDGetValue(gSaSc, sOut, "F409_ID")
   f409_data.SET_F409_NO = SASDGetValue(gSaSc, sOut, "F409_NO")
   f409_data.SET_F409_DATE = SASDGetValue(gSaSc, sOut, "F409_DATE")
   f409_data.SET_DEPARTMENT = SASDGetValue(gSaSc, sOut, "DEPARTMENT")
   f409_data.SET_SECTION = SASDGetValue(gSaSc, sOut, "SECTION")
   f409_data.SET_INFORM = SASDGetValue(gSaSc, sOut, "INFORM")
   f409_data.SET_EXPECT_DATE = SASDGetValue(gSaSc, sOut, "EXPECT_DATE")
   f409_data.SET_EXPECT_DATE_TYPE = SASDGetValue(gSaSc, sOut, "EXPECT_DATE_TYPE")
   f409_data.SET_CONSIGN_LOC = SASDGetValue(gSaSc, sOut, "CONSIGN_LOC")
   f409_data.SET_REPAIR_COST_DESC = SASDGetValue(gSaSc, sOut, "REPAIR_COST_DESC")
   f409_data.SET_CONSIGN_BY = SASDGetValue(gSaSc, sOut, "CONSIGN_BY")
   f409_data.SET_CONSIGN_DATE = SASDGetValue(gSaSc, sOut, "CONSIGN_DATE")
   f409_data.SET_INVOICE_NO = SASDGetValue(gSaSc, sOut, "INVOICE_NO")
   f409_data.SET_INVOICE_DATE = SASDGetValue(gSaSc, sOut, "INVOICE_DATE")
   f409_data.SET_REQUEST_NAME = SASDGetValue(gSaSc, sOut, "REQUEST_NAME")
   f409_data.SET_REQUEST_POSITION = SASDGetValue(gSaSc, sOut, "REQUEST_POSITION")
   f409_data.SET_REQUEST_DATE = SASDGetValue(gSaSc, sOut, "REQUEST_DATE")
   f409_data.SET_REASON_NAME = SASDGetValue(gSaSc, sOut, "REASON_NAME")
   f409_data.SET_REASON_POSITION = SASDGetValue(gSaSc, sOut, "REASON_POSITION")
   f409_data.SET_REASON_DATE = SASDGetValue(gSaSc, sOut, "REASON_DATE")
   f409_data.SET_FLAG_APPROVE = SASDGetValue(gSaSc, sOut, "FLAG_APPROVE")
   f409_data.SET_APPROVE_NAME = SASDGetValue(gSaSc, sOut, "APPROVE_NAME")
   f409_data.SET_APPROVE_POSITION = SASDGetValue(gSaSc, sOut, "APPROVE_POSITION")
   f409_data.SET_APPROVE_DATE = SASDGetValue(gSaSc, sOut, "APPROVE_DATE")
   f409_data.SET_REMARK = SASDGetValue(gSaSc, sOut, "REMARK")
   f409_data.SET_DOC_STATUS = SASDGetValue(gSaSc, sOut, "DOC_STATUS")
   
   f409_data.SET_CREATE_USER = SASDGetValue(gSaSc, sOut, "CREATE_USER")
   f409_data.SET_CREATE_DATETIME = SASDGetValue(gSaSc, sOut, "CREATE_DATETIME")
   f409_data.SET_UPDATE_USER = SASDGetValue(gSaSc, sOut, "UPDATE_USER")
   f409_data.SET_UPDATE_DATETIME = SASDGetValue(gSaSc, sOut, "UPDATE_DATETIME")

   f409_data.SET_SUPPLIER_ID = SASDGetValue(gSaSc, sOut, "SUPPLIER_ID")
   f409_data.SET_SUPPLIER_CODE = SASDGetValue(gSaSc, sOut, "SUPPLIER_CODE")
   f409_data.SET_SUPPLIER_NAME = SASDGetValue(gSaSc, sOut, "SUPPLIER_NAME")
   f409_data.SET_ADDRESS = SASDGetValue(gSaSc, sOut, "ADDRESS")
   f409_data.SET_PHONE = SASDGetValue(gSaSc, sOut, "PHONE")
   f409_data.SET_FAX = SASDGetValue(gSaSc, sOut, "FAX")
   
   rowCount = gSaSc.SASDGetValue(sOut, "ROW_COUNT_D")

   Set clsPipe = New clsPipeData
   If rowCount > 0 Then

      If Not clsPipe.init(gSaSc, ColumnPipe, rowCount, GCOL_F409_D.C_COUNT, sOut) Then
         GoTo BEFORE_EXIT
      End If
      
      
      Call clsPipe.SetValue(GCOL_F409_D.C_ORDER_NO_D, "ORDER_NO_D")
      Call clsPipe.SetValue(GCOL_F409_D.C_OFF_EQ_NO, "OFF_EQ_NO")
      Call clsPipe.SetValue(GCOL_F409_D.C_ASSET_OFF_EQ_NAME, "ASSET_OFF_EQ_NAME")
      Call clsPipe.SetValue(GCOL_F409_D.C_REPAIR_DESC_D, "REPAIR_DESC_D")
      Call clsPipe.SetValue(GCOL_F409_D.C_QUANTITY, "QUANTITY")
      Call clsPipe.SetValue(GCOL_F409_D.C_UNIT, "UNIT")
      Call clsPipe.SetValue(GCOL_F409_D.C_REMARK_D, "REMARK_D")
      Call clsPipe.SetValue(GCOL_F409_D.C_REPAIR_QUANTITY, "REPAIR_QUANTITY")
      Call clsPipe.SetValue(GCOL_F409_D.C_F409_D_ID, "F409_D_ID")
      Call clsPipe.SetValue(GCOL_F409_D.C_OFF_EQ_ID, "OFF_EQ_ID")
      Call clsPipe.SetValue(GCOL_F409_D.C_RECEIVE_DATE, "RECEIVE_DATE")

      Set CARRAY = New CgrdArray
      Call CARRAY.init(GCOL_F409_D.C_COUNT)
      ReDim pdata(GCOL_F409_D.C_COUNT) As String

      For i = 0 To rowCount - 1
         For j = 0 To GCOL_F409_D.C_COUNT - 1
            If j = GCOL_F409_D.C_RECEIVE_DATE Then
               pdata(j) = ThaiDate(clsPipe.GetValue(j))
            Else
               pdata(j) = clsPipe.GetValue(j)
            End If
         Next

         If Not CARRAY.Add(pdata) Then
            GoTo BEFORE_EXIT
         End If
      Next

      f409_data.SET_F409_ARRAY_D = CARRAY
   End If
   
   If rowCount > 0 Then
      ReDim CARRAY_D2(rowCount) As CgrdArray
      For index_d2 = 0 To rowCount - 1
         Dim rowCountD As Long
         rowCountD = f409_data.GET_F409_ARRAY_D(index_d2 + 1, GCOL_F409_D.C_REPAIR_QUANTITY)
         Set clsPipe = New clsPipeData
         If Not clsPipe.init(gSaSc, ColumnPipe, rowCountD, GCOL_F409_D2.C_COUNT, sOut) Then
            GoTo BEFORE_EXIT
         End If
         
         Call clsPipe.SetValue(GCOL_F409_D2.C_REPAIR_DESC_R, "REPAIR_DESC_R[" & index_d2 & "]")
         Call clsPipe.SetValue(GCOL_F409_D2.C_ORDER_NO_R, "ORDER_NO_R[" & index_d2 & "]")
         
         Set CARRAY = New CgrdArray
         Call CARRAY.init(GCOL_F409_D2.C_COUNT)
         ReDim pdata(GCOL_F409_D2.C_COUNT) As String
   
         For i = 0 To rowCountD - 1
            For j = 0 To GCOL_F409_D2.C_COUNT - 1
               pdata(j) = clsPipe.GetValue(j)
            Next
   
            If Not CARRAY.Add(pdata) Then
               GoTo BEFORE_EXIT
            End If
         Next
         Set CARRAY_D2(index_d2) = CARRAY
      Next

      f409_data.SET_F409_ARRAY_D2 = CARRAY_D2
      For i = 0 To rowCount - 1
         Set CARRAY_D2(i) = Nothing
      Next
   End If

   rowCount = gSaSc.SASDGetValue(sOut, "ROW_COUNT_S")
   Set clsPipe = New clsPipeData
   If rowCount > 0 Then

      If Not clsPipe.init(gSaSc, ColumnPipe, rowCount, GCOL_F409_S.C_COUNT, sOut) Then
         GoTo BEFORE_EXIT
      End If
      
      Call clsPipe.SetValue(GCOL_F409_S.C_ORDER_NO_S, "ORDER_NO_S")
      Call clsPipe.SetValue(GCOL_F409_S.C_OFF_EQ_NO_S, "OFF_EQ_NO_S")
      Call clsPipe.SetValue(GCOL_F409_S.C_ASSET_OFF_EQ_NAME_S, "ASSET_OFF_EQ_NAME_S")
      Call clsPipe.SetValue(GCOL_F409_S.C_SERVICE_DESC_S, "SERVICE_DESC_S")
      Call clsPipe.SetValue(GCOL_F409_S.C_QUANTITY_S, "QUANTITY_S")
      Call clsPipe.SetValue(GCOL_F409_S.C_UNIT_S, "UNIT_S")
      Call clsPipe.SetValue(GCOL_F409_S.C_PRICE_S, "PRICE_S")
      Call clsPipe.SetValue(GCOL_F409_S.C_OFF_EQ_ID_S, "OFF_EQ_ID_S")
      
      Set CARRAY = New CgrdArray
      Call CARRAY.init(GCOL_F409_S.C_COUNT)
      ReDim pdata(GCOL_F409_S.C_COUNT) As String

      For i = 0 To rowCount - 1
         For j = 0 To GCOL_F409_S.C_COUNT - 1
            If j = GCOL_F409_S.C_ORDER_NO_S Then
               pdata(j) = FormatNumber(i + 1, 0)
            ElseIf j = GCOL_F409_S.C_PRICE_S Then
               strTmp = clsPipe.GetValue(j)
               If strTmp <> "" Then
                  pdata(j) = Format_Money(strTmp)
               Else
                  pdata(j) = strTmp
               End If
            ElseIf j = GCOL_F409_S.C_QUANTITY_S Then
               strTmp = clsPipe.GetValue(j)
               If strTmp <> "" Then
                  pdata(j) = Format_Number(strTmp, 0)
               Else
                  pdata(j) = strTmp
               End If
            Else
               pdata(j) = clsPipe.GetValue(j)
            End If
         Next

         If Not CARRAY.Add(pdata) Then
            GoTo BEFORE_EXIT
         End If
      Next

      f409_data.SET_F409_ARRAY_S = CARRAY
   Else
            
      Set CARRAY = New CgrdArray
      Call CARRAY.init(GCOL_F409_S.C_COUNT)
      f409_data.SET_F409_ARRAY_S = CARRAY
   End If

   GetF409 = True

BEFORE_EXIT:
   Set CARRAY = Nothing
   Call CallSASDFree(gSaSc, sIn, sOut)
   Exit Function
ErrHandle:
   Set CARRAY = Nothing
   Call CallSASDFree(gSaSc, sIn, sOut)
   Call gErrhandler.LogError(MODULE_NAME, "GetF1281")
   Err.Raise gErrhandler.LastErrNo, "GetF1281", gErrhandler.LastErrMsg
End Function

Public Function InsF409(f409_data As clsF409_DTO) As Boolean
On Error GoTo ErrHandle

   InsF409 = False

   If f409_data Is Nothing Then GoTo BEFORE_EXIT

   Dim retMsg As String
   Dim sIn As Long
   Dim sOut As Long
   Dim retCode As Long
   Dim partType As String

   serviceName = "E11_InsF409"

   sIn = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, sIn) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, sIn, "ORG_ID", gUser.org_id) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "BUDGET_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
      
   If Not AddVarForInsUpd(sIn, f409_data) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, serviceName, sIn, sOut) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_None(gSaSc, sOut, retCode, retMsg, True) Then GoTo BEFORE_EXIT
   
   f409_data.SET_F409_ID = SASDGetValue(gSaSc, sOut, "F409_ID")
   
   InsF409 = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Call gErrhandler.LogError(MODULE_NAME, "InsF409")
   Err.Raise gErrhandler.LastErrNo, "InsF409", gErrhandler.LastErrMsg
End Function


Public Function UpdF409(f409_data As clsF409_DTO) As Boolean
On Error GoTo ErrHandle

   UpdF409 = False

   If f409_data Is Nothing Then GoTo BEFORE_EXIT

   Dim retMsg As String
   Dim sIn As Long
   Dim sOut As Long
   Dim retCode As Long

   serviceName = "E11_UpdF409"

   sIn = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, sIn) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "ORG_ID", gUser.org_id) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "BUDGET_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "F409_ID", f409_data.GET_F409_ID) Then GoTo BEFORE_EXIT
      
   If Not AddVarForInsUpd(sIn, f409_data) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, serviceName, sIn, sOut) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_None(gSaSc, sOut, retCode, retMsg, True) Then GoTo BEFORE_EXIT

   UpdF409 = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Call gErrhandler.LogError(MODULE_NAME, "UpdF409")
   Err.Raise gErrhandler.LastErrNo, "UpdF409", gErrhandler.LastErrMsg
End Function



Private Function AddVarForInsUpd(ByRef sIn, f409_data As clsF409_DTO) As Boolean
On Error GoTo ErrHandle

   Dim strRec As String
   Dim mCArrayTmp As CgrdArray
   Set mCArrayTmp = New CgrdArray
   AddVarForInsUpd = False

   If Not SASDAddVar(gSaSc, sIn, "F409_NO", f409_data.GET_F409_NO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "F409_DATE", f409_data.GET_F409_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "DEPARTMENT", f409_data.GET_DEPARTMENT) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "SECTION", f409_data.GET_SECTION) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "INFORM", f409_data.GET_INFORM) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "EXPECT_DATE", f409_data.GET_EXPECT_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "EXPECT_DATE_TYPE", f409_data.GET_EXPECT_DATE_TYPE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "CONSIGN_LOC", f409_data.GET_CONSIGN_LOC) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "REPAIR_COST_DESC", f409_data.GET_REPAIR_COST_DESC) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "CONSIGN_BY", f409_data.GET_CONSIGN_BY) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "CONSIGN_DATE", f409_data.GET_CONSIGN_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "INVOICE_NO", f409_data.GET_INVOICE_NO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "INVOICE_DATE", f409_data.GET_INVOICE_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "REQUEST_NAME", f409_data.GET_REQUEST_NAME) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "REQUEST_POSITION", f409_data.GET_REQUEST_POSITION) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "REQUEST_DATE", f409_data.GET_REQUEST_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "REASON_NAME", f409_data.GET_REASON_NAME) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "REASON_POSITION", f409_data.GET_REASON_POSITION) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "REASON_DATE", f409_data.GET_REASON_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "FLAG_APPROVE", f409_data.GET_FLAG_APPROVE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "APPROVE_NAME", f409_data.GET_APPROVE_NAME) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "APPROVE_POSITION", f409_data.GET_APPROVE_POSITION) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "APPROVE_DATE", f409_data.GET_APPROVE_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "REMARK", f409_data.GET_REMARK) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT
   
   
   If Not modUtil.SASDAddVarPipe(gSaSc, sIn, "F409_D_ID", f409_data.GET_F409_ARRAY_D, GCOL_F409_D.C_F409_D_ID) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVarPipe(gSaSc, sIn, "OFF_EQ_ID", f409_data.GET_F409_ARRAY_D, GCOL_F409_D.C_OFF_EQ_ID) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVarPipe(gSaSc, sIn, "ORDER_NO_D", f409_data.GET_F409_ARRAY_D, GCOL_F409_D.C_ORDER_NO_D) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVarPipe(gSaSc, sIn, "REPAIR_DESC_D", f409_data.GET_F409_ARRAY_D, GCOL_F409_D.C_REPAIR_DESC_D) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVarPipe(gSaSc, sIn, "QUANTITY", f409_data.GET_F409_ARRAY_D, GCOL_F409_D.C_QUANTITY) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVarPipe(gSaSc, sIn, "UNIT", f409_data.GET_F409_ARRAY_D, GCOL_F409_D.C_UNIT) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVarPipe(gSaSc, sIn, "REMARK_D", f409_data.GET_F409_ARRAY_D, GCOL_F409_D.C_REMARK_D) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVarPipe(gSaSc, sIn, "REPAIR_QUANTITY", f409_data.GET_F409_ARRAY_D, GCOL_F409_D.C_REPAIR_QUANTITY) Then GoTo BEFORE_EXIT
   
   If Not modUtil.SASDAddVar(gSaSc, sIn, "REC_COUNT_D", CStr(f409_data.GET_F409_ARRAY_D.ItemCount)) Then GoTo BEFORE_EXIT
   
   For i = 0 To CInt(f409_data.GET_F409_ARRAY_D.ItemCount) - 1
      If Not f409_data.GetDataDetailD2(mCArrayTmp, i) Then GoTo BEFORE_EXIT
      strRec = strRec & CStr(mCArrayTmp.ItemCount) & "|"
      If Not modUtil.SASDAddVarPipe(gSaSc, sIn, "REPAIR_DESC_R[" & i & "]", mCArrayTmp, GCOL_F409_D2.C_REPAIR_DESC_R) Then GoTo BEFORE_EXIT
      If Not modUtil.SASDAddVarPipe(gSaSc, sIn, "ORDER_NO_R[" & i & "]", mCArrayTmp, GCOL_F409_D2.C_ORDER_NO_R) Then GoTo BEFORE_EXIT
   Next
    If Not modUtil.SASDAddVar(gSaSc, sIn, "REPAIR_QUANTITY", strRec) Then GoTo BEFORE_EXIT
      
   AddVarForInsUpd = True

BEFORE_EXIT:
   Set mCArrayTmp = Nothing
   Exit Function
ErrHandle:
   Set mCArrayTmp = Nothing
   Call gErrhandler.LogError(MODULE_NAME, "AddVarForInsUpd")
   Err.Raise gErrhandler.LastErrNo, "AddVarForInsUpd", gErrhandler.LastErrMsg
End Function


Public Function DelF409(f409_data As clsF409_DTO) As Boolean
On Error GoTo ErrHandle

   DelF409 = False

   If f409_data Is Nothing Then GoTo BEFORE_EXIT

   Dim retMsg As String
   Dim sIn As Long
   Dim sOut As Long
   Dim retCode As Long
   
   Dim refName As String
   Dim refVal As String
   
   serviceName = "E11_DelF409"
   
   sIn = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, sIn) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, sIn, "F409_ID", f409_data.GET_F409_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "ORG_ID", gUser.org_id) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "BUDGET_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, serviceName, sIn, sOut) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Delete(gSaSc, sOut, retCode, retMsg, True) Then GoTo BEFORE_EXIT

   DelF409 = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Call gErrhandler.LogError(MODULE_NAME, "DelF409")
   Err.Raise gErrhandler.LastErrNo, "DelF409", gErrhandler.LastErrMsg
End Function


Public Function LstF409(f409_data As clsF409_DTO) As Boolean
On Error GoTo ErrHandle

   LstF409 = False

   If f409_data Is Nothing Then GoTo BEFORE_EXIT

   Dim CARRAY As CgrdArray
   Dim clsPipe As clsPipeData
   Dim pdata() As String

   Dim i As Integer
   Dim j As Integer
   Dim rowCount As Integer
   Dim colCount As Integer

   Dim retMsg As String
   Dim sIn As Long
   Dim sOut As Long
   Dim retCode As Long

   serviceName = "E11_LstF409"

   sIn = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, sIn) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "ORG_ID", gUser.org_id) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "BUDGET_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, sIn, "F409_NO", f409_data.GET_F409_NO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "OFF_EQ_NO", f409_data.GET_OFF_EQ_NO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "F409_DATE_FR", f409_data.GET_DATE_F409_FR) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "F409_DATE_TO", f409_data.GET_DATE_F409_TO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "DOC_STATUS", f409_data.GET_DOC_STATUS) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, serviceName, sIn, sOut) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, sOut, retCode, retMsg, True) Then GoTo BEFORE_EXIT

   rowCount = gSaSc.SASDGetValue(sOut, "ROW_COUNT")
   
   Set clsPipe = New clsPipeData
   If rowCount > 0 Then

      If Not clsPipe.init(gSaSc, ColumnPipe, rowCount, GCOL_LST_F409.C_COUNT, sOut) Then
         GoTo BEFORE_EXIT
      End If
      
      
      Call clsPipe.SetValue(GCOL_LST_F409.C_F409_ID, "F409_ID")
      Call clsPipe.SetValue(GCOL_LST_F409.C_F409_NO, "F409_NO")
      Call clsPipe.SetValue(GCOL_LST_F409.C_F409_DATE, "F409_DATE")
      Call clsPipe.SetValue(GCOL_LST_F409.C_DEPARTMENT, "DEPARTMENT")
      Call clsPipe.SetValue(GCOL_LST_F409.C_SECTION, "SECTION")
      Call clsPipe.SetValue(GCOL_LST_F409.C_REMARK, "REMARK")
      Call clsPipe.SetValue(GCOL_LST_F409.C_DOC_STATUS, "DOC_STATUS")
      Call clsPipe.SetValue(GCOL_LST_F409.C_CREATE_USER, "CREATE_USER")
      Call clsPipe.SetValue(GCOL_LST_F409.C_CREATE_DATETIME, "CREATE_DATETIME")
      Call clsPipe.SetValue(GCOL_LST_F409.C_UPDATE_USER, "UPDATE_USER")
      Call clsPipe.SetValue(GCOL_LST_F409.C_UPDATE_DATETIME, "UPDATE_DATETIME")

      Set CARRAY = New CgrdArray
      Call CARRAY.init(GCOL_LST_F409.C_COUNT)
      ReDim pdata(GCOL_LST_F409.C_COUNT) As String

      For i = 0 To rowCount - 1
         For j = 0 To GCOL_LST_F409.C_COUNT - 1
            If j = GCOL_LST_F409.C_DOC_STATUS Then
               pdata(j) = GetDocStatusName(clsPipe.GetValue(j))
            ElseIf j = GCOL_LST_F409.C_F409_DATE Then
               pdata(j) = ThaiDate(clsPipe.GetValue(j))
            ElseIf j = GCOL_LST_F409.C_CREATE_DATETIME Then
               pdata(j) = ThaiDate(clsPipe.GetValue(j))
            ElseIf j = GCOL_LST_F409.C_UPDATE_DATETIME Then
               pdata(j) = ThaiDate(clsPipe.GetValue(j))
            Else
               pdata(j) = clsPipe.GetValue(j)
            End If
            
         Next

         If Not CARRAY.Add(pdata) Then
            GoTo BEFORE_EXIT
         End If
      Next

      f409_data.SET_F409_ARRAY_LST = CARRAY
   Else
      Call MsgBox(GetMsg(No_Data_Found, "") _
                        , vbExclamation _
                        , MSG_TITLE_EXCLAMATION)
      Set CARRAY = New CgrdArray
      Call CARRAY.init(GCOL_LST_F409.C_COUNT)
      f409_data.SET_F409_ARRAY_LST = CARRAY
   End If
   


   LstF409 = True

BEFORE_EXIT:
   Set CARRAY = Nothing
   Call CallSASDFree(gSaSc, sIn, sOut)
   Exit Function
ErrHandle:
   Set CARRAY = Nothing
   Call CallSASDFree(gSaSc, sIn, sOut)
   Call gErrhandler.LogError(MODULE_NAME, "LstF409")
   Err.Raise gErrhandler.LastErrNo, "LstF409", gErrhandler.LastErrMsg
End Function

Public Function GetDocStatusName(docstatus As String) As String
On Error GoTo ErrHandle
   Select Case docstatus
      Case "O"
         GetDocStatusName = "สร้างเอกสาร"
      Case "A"
         GetDocStatusName = "อนุมัติ"
      Case "P"
         GetDocStatusName = "อยู่ระหว่างการจัดจ้าง"
      Case "C"
         GetDocStatusName = "ปิดงาน"
      Case Else
         GetDocStatusName = "ทั้งหมด"
   End Select

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetDocStatus")
   Err.Raise gErrhandler.LastErrNo, "HaveData", gErrhandler.LastErrMsg
End Function

