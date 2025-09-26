Attribute VB_Name = "modCombo_acc"
Option Explicit
Private Const MODULE_NAME = "modCombo"

Public Type BuildingType
   id As String
   TypeCode As String
   name As String
   USE_FLAG As String
End Type

Public Type CreditorType
   id As String
   name As String
   ADdress As String
   BookNo As String
   BankId As String
End Type

Public Const CONST_TEXT_ALL As String = "ทั้งหมด"

Public Type OffEqType
   id As String
   code As String
   name As String
   Remark As String
   useFlag As String
   CreateDateTime As String
   CreateUser As String
   UpdateUser As String
   UpdateDatetime As String
End Type

Public Enum COL_BOOK_BANK
   BOOK_BANK_ID = 0
   BOOK_BANK_DESCRIPTION
   BOOK_BANK_NAME
   BOOK_BANK_TYPE
   BOOK_BANK_NO
   BANK_ID
   BANK_NAME
   branch_name
   DEPOSIT_EXCQ_ID
   BALANCE_AMT
   USABLE_AMT
   acc_code
   count
End Enum

Private Enum BUILDING_TYPE
   C_ID = 0
   C_CODE
   C_NAME
   C_USE_FLAG
   C_COUNT
End Enum

Public Enum COL_ACC_GENUS
   ACC_GENUS_ID = 0
   ACC_GENUS_NAME
   count
End Enum

Public Enum COL_BANK
   C_BANK_ID
   C_BANK_NAME_TH
   C_BOOK_BANK_NO_MAX_UNIT
   C_COUNT
End Enum

Public Enum COL_EMPLOYEE_BAIL
   C_EMP_BB_ID
   C_CARD_ID
   C_EMP_NAME
   C_EMP_POS
   C_COUNT
End Enum

Public Enum COL_DEBTOR
   C_CARD_ID
   C_DEBTOR_NAME
   C_DEBTOR_ID
   C_COUNT
End Enum

Public Enum COL_EXPENSE_GROUP
   C_EXP_GROUP_ID
   C_EXP_GROUP_NAME
   C_BUDGET_TYPE
   C_BUDGET_TYPE_NAME
   C_ORDER_NO
   C_STATUS
   C_CREATE_USER
   C_CREATE_DATETIME
   C_UPDATE_USER
   C_UPDATE_DATETIME
   C_COUNT
End Enum

Public Enum COL_PRINT_CQ_SETTING
   C_NO = 0
   C_PRINTER_MODEL
   C_TRAY_FEED_CENTER
   C_CHEQUE_SIZE
   C_STUB_SIZE
   C_STATUS
   C_CHEQUE_W
   C_CHEQUE_H
   C_CHEQUE_STUB_W
   C_STUB_DETAIL_X
   C_STUB_DETAIL_Y
   C_STUB_BALANCE_X
   C_STUB_BALANCE_Y
   C_STUB_LINE_H
   C_CHEQUE_DATE_X
   C_CHEQUE_DATE_Y
   C_CHEQUE_DATE_BOX_W
   C_CHEQUE_PAYEE_X
   C_CHEQUE_PAYEE_Y
   C_CHEQUE_PAYEE_MARK_X
   C_CHEQUE_PAYEE_MARK_Y
   C_CHEQUE_AMT_TH_X
   C_CHEQUE_AMT_TH_Y
   C_CHEQUE_AMT_X
   C_CHEQUE_AMT_Y
   C_ORG_ID
   C_PRINT_SETTING_ID
   C_CREATE_USER
   C_CREATE_DATETIME
   C_UPDATE_USER
   C_UPDATE_DATETIME
   C_COUNT
End Enum


Public Function LoadComboCategory(cbo As ComboBox, Optional hasSpace As Boolean = False) As Boolean
On Error GoTo ErrHandle
LoadComboCategory = True
   If hasSpace Then
      cbo.AddItem ""
   End If
   Call cbo.AddItem(CATEGORY_NAME_1)
   Call cbo.AddItem(CATEGORY_NAME_2)
   Call cbo.AddItem(CATEGORY_NAME_3)
   Call cbo.AddItem(CATEGORY_NAME_4)
   Call cbo.AddItem(CATEGORY_NAME_5)
LoadComboCategory = False
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadComboCategory")
   Err.Raise gErrhandler.LastErrNo, "LoadComboCategory", gErrhandler.LastErrMsg
End Function

Public Function LoadComboStepFlag(cbo As ComboBox, Optional bHavlAllFlag As Boolean = True) As Boolean
On Error GoTo ErrHandle

   cbo.Clear
   If bHavlAllFlag Then cbo.AddItem STEP_FLAG_ALL_DESC
   cbo.AddItem STEP_FLAG_M_DESC
   cbo.AddItem STEP_FLAG_A_DESC

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadComboStepFlag")
   Err.Raise gErrhandler.LastErrNo, "LoadComboStepFlag", gErrhandler.LastErrMsg
End Function

Public Function GetStepFlagName(txt As String) As String
On Error GoTo ErrHandle
   Select Case txt
      Case STEP_FLAG_A: GetStepFlagName = STEP_FLAG_A_DESC
      Case STEP_FLAG_ALL: GetStepFlagName = STEP_FLAG_ALL_DESC
      Case STEP_FLAG_M: GetStepFlagName = STEP_FLAG_M_DESC
   End Select
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetStepFlagName")
   Err.Raise gErrhandler.LastErrNo, "GetStepFlagName", gErrhandler.LastErrMsg
End Function

Public Function GetStepFlag(txt As String) As String
On Error GoTo ErrHandle

  Select Case txt
      Case STEP_FLAG_A_DESC: GetStepFlag = STEP_FLAG_A
      Case STEP_FLAG_ALL_DESC: GetStepFlag = STEP_FLAG_ALL
      Case STEP_FLAG_M_DESC: GetStepFlag = STEP_FLAG_M
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetStepFlag")
   Err.Raise gErrhandler.LastErrNo, "GetStepFlag", gErrhandler.LastErrMsg
End Function

Public Function GetCategoryName(txt As String) As String
On Error GoTo ErrHandle
   
   Select Case txt
      Case CATEGORY_ID_1: GetCategoryName = CATEGORY_NAME_1
      Case CATEGORY_ID_2: GetCategoryName = CATEGORY_NAME_2
      Case CATEGORY_ID_3: GetCategoryName = CATEGORY_NAME_3
      Case CATEGORY_ID_4: GetCategoryName = CATEGORY_NAME_4
      Case CATEGORY_ID_5: GetCategoryName = CATEGORY_NAME_5
      Case Else: GetCategoryName = ""
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetCategoryName")
   Err.Raise gErrhandler.LastErrNo, "GetCategoryName", gErrhandler.LastErrMsg
End Function

Public Function GetCategoryId(cbo As ComboBox) As String
On Error GoTo ErrHandle
   
   Select Case cbo.Text
      Case CATEGORY_NAME_1: GetCategoryId = CATEGORY_ID_1
      Case CATEGORY_NAME_2: GetCategoryId = CATEGORY_ID_2
      Case CATEGORY_NAME_3: GetCategoryId = CATEGORY_ID_3
      Case CATEGORY_NAME_4: GetCategoryId = CATEGORY_ID_4
      Case CATEGORY_NAME_5: GetCategoryId = CATEGORY_ID_5
      Case Else: GetCategoryId = ""
   End Select

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetCategoryId")
   Err.Raise gErrhandler.LastErrNo, "GetCategoryId", gErrhandler.LastErrMsg
End Function

Public Function LoadCboBookBank(cbo As ComboBox, ByRef outArray As CgrdArray, OPTION_TYPE As String, _
                                                                        Optional sOrgID As String = "", Optional bHaveBlankRecord As Boolean = True, _
                                                                        Optional ByVal isShowMsg As Boolean = True, Optional sShowAll As String = "", _
                                                                        Optional sTbMonth As String = "", Optional sTbYear As String = "", Optional sBookBankType As String = "") As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   Dim cls As clsPipeData
   Dim i As Long
   Dim mArray As CgrdArray
   Dim pdata() As String
   Set mArray = New CgrdArray
   Call mArray.Init(COL_BOOK_BANK.count)
   Call cbo.Clear
   
   Set outArray = New CgrdArray
   Call outArray.Init(COL_BOOK_BANK.count)
   outArray.Clear
   
   If sOrgID = "" Then sOrgID = gUser.ORG_ID
   LoadCboBookBank = False
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
        
   
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", sOrgID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SHOW_ALL", sShowAll) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TB_MM_MONTH", sTbMonth) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TB_MM_YYYY", sTbYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SRH_OPTION", OPTION_TYPE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BOOK_BANK_TYPE", sBookBankType) Then GoTo BEFORE_EXIT
   If Not modUtil.CallService(gSaSc, "A5_LstBookBankCbo", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode, , , isShowMsg, "บัญชีธนาคาร") Then GoTo BEFORE_EXIT
   
   RowCount = val(SASDGetValue(gSaSc, rcode, row_count))
   
   Set cls = New clsPipeData
   Call cls.Init(gSaSc, ColumnPipe, RowCount, COL_BOOK_BANK.count, rcode)
   Call cls.SetValue(COL_BOOK_BANK.BOOK_BANK_ID, "BOOK_BANK_ID")
   Call cls.SetValue(COL_BOOK_BANK.BOOK_BANK_NAME, "BOOK_BANK_NAME")
   Call cls.SetValue(COL_BOOK_BANK.BOOK_BANK_TYPE, "BOOK_BANK_TYPE")
   Call cls.SetValue(COL_BOOK_BANK.BOOK_BANK_NO, "BOOK_BANK_NO")
   Call cls.SetValue(COL_BOOK_BANK.BANK_ID, "BANK_ID")
   Call cls.SetValue(COL_BOOK_BANK.BANK_NAME, "BANK_NAME")
   Call cls.SetValue(COL_BOOK_BANK.branch_name, "BRANCH_NAME")
   Call cls.SetValue(COL_BOOK_BANK.DEPOSIT_EXCQ_ID, "DEPOSIT_EXCQ_ID")
   Call cls.SetValue(COL_BOOK_BANK.BALANCE_AMT, "BALANCE_AMT")
   Call cls.SetValue(COL_BOOK_BANK.USABLE_AMT, "USABLE_AMT")
   Call cls.SetValue(COL_BOOK_BANK.acc_code, "ACC_CODE")
   
   If bHaveBlankRecord Then
      ReDim pdata(COL_BOOK_BANK.count) As String
      cbo.AddItem pdata(COL_BOOK_BANK.BOOK_BANK_DESCRIPTION)
      mArray.Add pdata
   End If
   
   
   For i = 0 To RowCount - 1
      ReDim pdata(COL_BOOK_BANK.count) As String
      pdata(COL_BOOK_BANK.BOOK_BANK_ID) = cls.GetValue(COL_BOOK_BANK.BOOK_BANK_ID)
      pdata(COL_BOOK_BANK.BOOK_BANK_NO) = cls.GetValue(COL_BOOK_BANK.BOOK_BANK_NO)
      pdata(COL_BOOK_BANK.DEPOSIT_EXCQ_ID) = cls.GetValue(COL_BOOK_BANK.DEPOSIT_EXCQ_ID)
      pdata(COL_BOOK_BANK.BOOK_BANK_NAME) = cls.GetValue(COL_BOOK_BANK.BOOK_BANK_NAME)
      pdata(BOOK_BANK_DESCRIPTION) = pdata(COL_BOOK_BANK.BOOK_BANK_NAME) & " " & "(" & Format_BookBankNo(IIf(pdata(COL_BOOK_BANK.BOOK_BANK_NO) = "", pdata(COL_BOOK_BANK.DEPOSIT_EXCQ_ID), pdata(COL_BOOK_BANK.BOOK_BANK_NO))) & ")"
      pdata(COL_BOOK_BANK.BOOK_BANK_TYPE) = cls.GetValue(COL_BOOK_BANK.BOOK_BANK_TYPE)
      pdata(COL_BOOK_BANK.BANK_ID) = cls.GetValue(COL_BOOK_BANK.BANK_ID)
      pdata(COL_BOOK_BANK.BANK_NAME) = cls.GetValue(COL_BOOK_BANK.BANK_NAME)
      pdata(COL_BOOK_BANK.branch_name) = cls.GetValue(COL_BOOK_BANK.branch_name)
      pdata(COL_BOOK_BANK.BALANCE_AMT) = Format_Number(cls.GetValue(COL_BOOK_BANK.BALANCE_AMT))
      pdata(COL_BOOK_BANK.USABLE_AMT) = Format_Number(cls.GetValue(COL_BOOK_BANK.USABLE_AMT))
      pdata(COL_BOOK_BANK.acc_code) = cls.GetValue(COL_BOOK_BANK.acc_code)

      cbo.AddItem pdata(COL_BOOK_BANK.BOOK_BANK_DESCRIPTION)
      mArray.Add pdata
   Next i

   Call CloneMarray(mArray, outArray)
   LoadCboBookBank = True
   
BEFORE_EXIT:
   Set cls = Nothing
   Exit Function
ErrHandle:
   Set cls = Nothing
   Call gErrhandler.LogError(MODULE_NAME, "LoadCboBookBank")
   Err.Raise gErrhandler.LastErrNo, "LoadCboBookBank", gErrhandler.LastErrMsg
End Function

Public Function LoadCboOffEqType(cbo As ComboBox, ByRef pDataOffEq() As OffEqType, Optional ByVal isAll As Boolean, Optional ShowDataNotFoundMsg As Boolean = True) As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   Dim cls As clsPipeData
   Dim i As Long
   Dim count As Long
   
   LoadCboOffEqType = False
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "USE_FLAG", "Y") Then GoTo BEFORE_EXIT
   If Not modUtil.CallService(gSaSc, "A4_LstOffEqType", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode, , , ShowDataNotFoundMsg) Then GoTo BEFORE_EXIT
   
   RowCount = val(SASDGetValue(gSaSc, rcode, row_count))
      
   Set cls = New clsPipeData
   Call cls.Init(gSaSc, ColumnPipe, RowCount, 9, rcode)

   Call cls.SetValue(0, "OFF_EQ_TYPE_ID")
   Call cls.SetValue(1, "OFF_EQ_TYPE_CODE")
   Call cls.SetValue(2, "OFF_EQ_TYPE_NAME")
   Call cls.SetValue(3, "REMARK")
   Call cls.SetValue(4, "USE_FLAG")
   Call cls.SetValue(5, "CREATE_USER")
   Call cls.SetValue(6, "CREATE_DATETIME")
   Call cls.SetValue(7, "UPDATE_USER")
   Call cls.SetValue(8, "UPDATE_DATETIME")
   count = 0
   cbo.Clear
   For i = 0 To RowCount - 1
      ReDim Preserve pDataOffEq(count + 1) As OffEqType
      
      pDataOffEq(count).id = cls.GetValue(0)
      pDataOffEq(count).code = cls.GetValue(1)
      pDataOffEq(count).name = cls.GetValue(2)
      pDataOffEq(count).Remark = cls.GetValue(3)
      pDataOffEq(count).useFlag = cls.GetValue(4)
      pDataOffEq(count).CreateUser = cls.GetValue(5)
      pDataOffEq(count).CreateDateTime = cls.GetValue(6)
      pDataOffEq(count).UpdateUser = cls.GetValue(7)
      pDataOffEq(count).UpdateDatetime = cls.GetValue(8)
      
      cbo.AddItem pDataOffEq(count).name
      count = count + 1
'      If pDataOffEq(count).UseFlag = "Y" Then
'      End If
      
   Next i
   
   If isAll Then
      cbo.AddItem CONST_TEXT_ALL
   End If

If cbo.ListCount > 0 Then
   LoadCboOffEqType = True
End If

BEFORE_EXIT:
   Set cls = Nothing
   Exit Function
ErrHandle:
   Set cls = Nothing
   Call gErrhandler.LogError(MODULE_NAME, "LoadCboOffEqType")
   Err.Raise gErrhandler.LastErrNo, "LoadCboOffEqType", gErrhandler.LastErrMsg
End Function

Public Function LoadCboSurveyType(cbo As ComboBox, ByRef pDataSurvey() As OffEqType, Optional ByVal isAll As Boolean, Optional ShowDataNotFoundMsg As Boolean = True) As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   Dim cls As clsPipeData
   Dim i As Long
   Dim count As Long
   
   LoadCboSurveyType = False
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "USE_FLAG", "Y") Then GoTo BEFORE_EXIT
   If Not modUtil.CallService(gSaSc, "A4_LstSurveyType", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode, , , ShowDataNotFoundMsg) Then GoTo BEFORE_EXIT
   
   RowCount = val(SASDGetValue(gSaSc, rcode, row_count))
      
   Set cls = New clsPipeData
   Call cls.Init(gSaSc, ColumnPipe, RowCount, 9, rcode)

   Call cls.SetValue(0, "SURVEY_TYPE_ID")
   Call cls.SetValue(1, "SURVEY_TYPE_CODE")
   Call cls.SetValue(2, "SURVEY_TYPE_NAME")
   Call cls.SetValue(3, "REMARK")
   Call cls.SetValue(4, "USE_FLAG")
   Call cls.SetValue(5, "CREATE_USER")
   Call cls.SetValue(6, "CREATE_DATETIME")
   Call cls.SetValue(7, "UPDATE_USER")
   Call cls.SetValue(8, "UPDATE_DATETIME")
   count = 0
   cbo.Clear
   For i = 0 To RowCount - 1
      ReDim Preserve pDataSurvey(count + 1) As OffEqType
      
      pDataSurvey(count).id = cls.GetValue(0)
      pDataSurvey(count).code = cls.GetValue(1)
      pDataSurvey(count).name = cls.GetValue(2)
      pDataSurvey(count).Remark = cls.GetValue(3)
      pDataSurvey(count).useFlag = cls.GetValue(4)
      pDataSurvey(count).CreateUser = cls.GetValue(5)
      pDataSurvey(count).CreateDateTime = cls.GetValue(6)
      pDataSurvey(count).UpdateUser = cls.GetValue(7)
      pDataSurvey(count).UpdateDatetime = cls.GetValue(8)
      
      cbo.AddItem pDataSurvey(count).name
      count = count + 1
      
   Next i
   
   If isAll Then
      cbo.AddItem CONST_TEXT_ALL
   End If

If cbo.ListCount > 0 Then
   LoadCboSurveyType = True
End If

BEFORE_EXIT:
   Set cls = Nothing
   Exit Function
ErrHandle:
   Set cls = Nothing
   Call gErrhandler.LogError(MODULE_NAME, "LoadCboSurveyType")
   Err.Raise gErrhandler.LastErrNo, "LoadCboSurveyType", gErrhandler.LastErrMsg
End Function

Public Function LoadCboAccGenus(cbo As ComboBox, budgetYear As String, ByRef outArray As CgrdArray) As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   Dim cls As clsPipeData
   Dim i As Long
   Dim mArray As CgrdArray
   Dim pdata(COL_ACC_GENUS.count) As String
   Set mArray = New CgrdArray
   Call mArray.Init(COL_ACC_GENUS.count)
   Call cbo.Clear
   
   Set outArray = New CgrdArray
   Call outArray.Init(COL_ACC_GENUS.count)
   outArray.Clear
   
   LoadCboAccGenus = False
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
        
   
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", budgetYear) Then GoTo BEFORE_EXIT
   If Not modUtil.CallService(gSaSc, "A5_LstAccGenusCbo", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode, , , False) Then GoTo BEFORE_EXIT
   
   RowCount = val(SASDGetValue(gSaSc, rcode, row_count))
   
   Set cls = New clsPipeData
   Call cls.Init(gSaSc, ColumnPipe, RowCount, COL_ACC_GENUS.count, rcode)
   Call cls.SetValue(COL_ACC_GENUS.ACC_GENUS_ID, "ACC_GENUS_ID")
   Call cls.SetValue(COL_ACC_GENUS.ACC_GENUS_NAME, "ACC_GENUS_NAME")
   
   cbo.AddItem pdata(COL_ACC_GENUS.ACC_GENUS_NAME)
   mArray.Add pdata
   
   For i = 0 To RowCount - 1
      pdata(COL_ACC_GENUS.ACC_GENUS_ID) = cls.GetValue(COL_ACC_GENUS.ACC_GENUS_ID)
      pdata(COL_ACC_GENUS.ACC_GENUS_NAME) = cls.GetValue(COL_ACC_GENUS.ACC_GENUS_NAME)

      cbo.AddItem pdata(COL_ACC_GENUS.ACC_GENUS_NAME)
      mArray.Add pdata
   Next i

   Call CloneMarray(mArray, outArray)
   LoadCboAccGenus = True
   
BEFORE_EXIT:
   Set cls = Nothing
   Exit Function
ErrHandle:
   Set cls = Nothing
   Call gErrhandler.LogError(MODULE_NAME, "LoadCboAccGenus")
   Err.Raise gErrhandler.LastErrNo, "LoadCboAccGenus", gErrhandler.LastErrMsg
End Function


Public Sub InitComboRenterType(ByRef cboRenterType As ComboBox)
On Error GoTo ErrHandle

   cboRenterType.Clear
   cboRenterType.AddItem RENTER_TYPE_DESC_A
   cboRenterType.AddItem RENTER_TYPE_DESC_B
   cboRenterType.AddItem RENTER_TYPE_DESC_C
   cboRenterType.AddItem RENTER_TYPE_DESC_D
   cboRenterType.listindex = 0
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "initCombo")
   Err.Raise gErrhandler.LastErrNo, "initCombo", gErrhandler.LastErrMsg
End Sub
   
Public Function LoadCboBuildingType(ByRef cboBuildingType As ComboBox, ByRef pBuildingType() As BuildingType, Optional ByVal isAll As Boolean, Optional ByVal pUseFlag As String, Optional isShowDataNotFoundMsg As Boolean = True) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sServiceName As String
Dim i As Integer
Dim RowCount As Integer
Dim pdata() As String
Dim cls As clsPipeData
Dim count As Long
LoadCboBuildingType = False

   cboBuildingType.Clear
      
   sServiceName = "A4_LstBuildingType"
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not pUseFlag = "" Then
      If Not SASDAddVar(gSaSc, pSASD, "USE_FLAG", pUseFlag) Then GoTo BEFORE_EXIT
   End If
   
   If Not modUtil.CallService(gSaSc, sServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode, , , isShowDataNotFoundMsg) Then GoTo BEFORE_EXIT
   
   RowCount = val(SASDGetValue(gSaSc, rcode, "ROW_COUNT"))
   

   Set cls = New clsPipeData
   
   With cls
   
      Call .Init(gSaSc, ColumnPipe, RowCount, BUILDING_TYPE.C_COUNT, rcode)
      Call .SetValue(BUILDING_TYPE.C_ID, "BUILD_TYPE_ID")
      Call .SetValue(BUILDING_TYPE.C_CODE, "BUILD_TYPE_CODE")
      Call .SetValue(BUILDING_TYPE.C_NAME, "BUILD_TYPE_NAME")
      Call .SetValue(BUILDING_TYPE.C_USE_FLAG, "USE_FLAG")
      
   count = 0
   cboBuildingType.Clear
   For i = 0 To RowCount - 1
      ReDim Preserve pBuildingType(count + 1) As BuildingType
      
         pBuildingType(count).id = .GetValue(BUILDING_TYPE.C_ID)
         pBuildingType(count).TypeCode = .GetValue(BUILDING_TYPE.C_CODE)
         pBuildingType(count).name = .GetValue(BUILDING_TYPE.C_NAME)
         pBuildingType(count).USE_FLAG = .GetValue(BUILDING_TYPE.C_USE_FLAG)
      
       If pBuildingType(count).USE_FLAG = "Y" Then
               cboBuildingType.AddItem pBuildingType(count).name
               count = count + 1
         End If
      
   Next i
   
   
      
      If isAll Then
         
         ReDim Preserve pBuildingType(count) As BuildingType
         pBuildingType(count).id = ""
         pBuildingType(count).TypeCode = ""
         pBuildingType(count).name = ""
         cboBuildingType.AddItem CONST_TEXT_ALL
         
      End If
   
   End With

   cboBuildingType.listindex = -1

LoadCboBuildingType = True
BEFORE_EXIT:
   Set cls = Nothing
   Exit Function
ErrHandle:
   Set cls = Nothing
   Call gErrhandler.LogError(MODULE_NAME, "LoadBuildingType")
   Err.Raise gErrhandler.LastErrNo, "LoadBuildingType", gErrhandler.LastErrMsg
End Function

Public Function LoadCboCreditorName(ByRef cboCreditorName As ComboBox, ByRef mCreaditor() As CreditorType, Optional sOrgID As String = "", Optional bRequire As Boolean = True, Optional bHasBlankRecord As Boolean = False) As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   Dim sData As String
   Dim i As Long
   Dim pCode As String
   Dim cls As clsPipeData
   Dim pdata() As String
   Dim indexBlank As Long
   
   pSASD = gSaSc.SASDAlloc
  
   If sOrgID = "" Then sOrgID = gUser.ORG_ID
     
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", sOrgID) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A2_LstCreditorCbo", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   If Not SASDShow_Return_Get(gSaSc, rcode, , , bRequire) Then GoTo BEFORE_EXIT
      
   RowCount = val(gSaSc.SASDGetValue(rcode, "ROW_COUNT"))
   
   Set cls = New clsPipeData
   Call cls.Init(gSaSc, ColumnPipe, RowCount, 5, rcode)
      
   Call cls.SetValue(0, "CREDITOR_ID")
   Call cls.SetValue(1, "CREDITOR_NAME")
   Call cls.SetValue(2, "CREDITOR_ADDR")
   Call cls.SetValue(3, "BOOK_NO")
   Call cls.SetValue(4, "BANK_ID")

   cboCreditorName.Clear
   If bHasBlankRecord Then
      ReDim mCreaditor(0 To RowCount + 1) As CreditorType
      cboCreditorName.AddItem mCreaditor(0).name
      indexBlank = 1
   Else
      ReDim mCreaditor(0 To RowCount) As CreditorType
      indexBlank = 0
   End If
   
   For i = 0 To RowCount - 1
      mCreaditor(i + indexBlank).id = cls.GetValue(0)
      mCreaditor(i + indexBlank).name = cls.GetValue(1)
      mCreaditor(i + indexBlank).ADdress = cls.GetValue(2)
      mCreaditor(i + indexBlank).BookNo = cls.GetValue(3)
      mCreaditor(i + indexBlank).BankId = cls.GetValue(4)

      cboCreditorName.AddItem mCreaditor(i + indexBlank).name
   Next i
   
   LoadCboCreditorName = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Set cls = Nothing
   Exit Function
ErrHandle:
   Set cls = Nothing
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadCboCreditorName")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Public Function LoadCboSelectCreditorName(ByRef cboCreditorName As ComboSelect, ByRef mCreaditor() As CreditorType, Optional sOrgID As String = "", Optional bRequire As Boolean = True, Optional bHasBlankRecord As Boolean = False) As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   Dim sData As String
   Dim i As Long
   Dim pCode As String
   Dim cls As clsPipeData
   Dim pdata() As String
   Dim indexBlank As Long
   
   pSASD = gSaSc.SASDAlloc
  
   If sOrgID = "" Then sOrgID = gUser.ORG_ID
     
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", sOrgID) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A2_LstCreditorCbo", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   If Not SASDShow_Return_Get(gSaSc, rcode, , , bRequire) Then GoTo BEFORE_EXIT
      
   RowCount = val(gSaSc.SASDGetValue(rcode, "ROW_COUNT"))
   
   Set cls = New clsPipeData
   Call cls.Init(gSaSc, ColumnPipe, RowCount, 5, rcode)
      
   Call cls.SetValue(0, "CREDITOR_ID")
   Call cls.SetValue(1, "CREDITOR_NAME")
   Call cls.SetValue(2, "CREDITOR_ADDR")
   Call cls.SetValue(3, "BOOK_NO")
   Call cls.SetValue(4, "BANK_ID")

   cboCreditorName.Clear
   If bHasBlankRecord Then
      ReDim mCreaditor(0 To RowCount + 1) As CreditorType
      cboCreditorName.AddItemData mCreaditor(0).name
      indexBlank = 1
   Else
      ReDim mCreaditor(0 To RowCount) As CreditorType
      indexBlank = 0
   End If
   
   For i = 0 To RowCount - 1
      mCreaditor(i + indexBlank).id = cls.GetValue(0)
      mCreaditor(i + indexBlank).name = cls.GetValue(1)
      mCreaditor(i + indexBlank).ADdress = cls.GetValue(2)
      mCreaditor(i + indexBlank).BookNo = cls.GetValue(3)
      mCreaditor(i + indexBlank).BankId = cls.GetValue(4)

      cboCreditorName.AddItemData mCreaditor(i + indexBlank).name
   Next i
   
   LoadCboSelectCreditorName = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Set cls = Nothing
   Exit Function
ErrHandle:
   Set cls = Nothing
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadCboSelectCreditorName")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Public Function LoadCboBank(cbo As ComboBox, ByRef outArray As CgrdArray, Optional bHaveBlankRecord As Boolean = True, Optional ByVal isShowMsg As Boolean = True) As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   Dim cls As clsPipeData
   Dim i As Long
   Dim mArray As CgrdArray
   Dim pdata() As String
   Set mArray = New CgrdArray
   Call mArray.Init(COL_BANK.C_COUNT)
   Call cbo.Clear
   
   Set outArray = New CgrdArray
   Call outArray.Init(COL_BANK.C_COUNT)
   outArray.Clear
   
   LoadCboBank = False
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not modUtil.CallService(gSaSc, "A5_LstBankCbo", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode, , , isShowMsg, "ธนาคาร") Then GoTo BEFORE_EXIT
   
   RowCount = val(SASDGetValue(gSaSc, rcode, row_count))
   
   Set cls = New clsPipeData
   Call cls.Init(gSaSc, ColumnPipe, RowCount, COL_BANK.C_COUNT, rcode)
   Call cls.SetValue(COL_BANK.C_BANK_ID, "BANK_ID")
   Call cls.SetValue(COL_BANK.C_BANK_NAME_TH, "BANK_NAME_TH")
   Call cls.SetValue(COL_BANK.C_BOOK_BANK_NO_MAX_UNIT, "BOOK_BANK_NO_MAX_UNIT")
   
   If bHaveBlankRecord Then
      ReDim pdata(COL_BANK.C_COUNT) As String
      cbo.AddItem ""
      mArray.Add pdata
   End If

   For i = 0 To RowCount - 1
      ReDim pdata(COL_BANK.C_COUNT) As String
      pdata(COL_BANK.C_BANK_ID) = cls.GetValue(COL_BANK.C_BANK_ID)
      pdata(COL_BANK.C_BANK_NAME_TH) = cls.GetValue(COL_BANK.C_BANK_NAME_TH)
      pdata(COL_BANK.C_BOOK_BANK_NO_MAX_UNIT) = cls.GetValue(COL_BANK.C_BOOK_BANK_NO_MAX_UNIT)

      cbo.AddItem pdata(COL_BANK.C_BANK_NAME_TH)
      mArray.Add pdata
   Next i

   Call CloneMarray(mArray, outArray)
   LoadCboBank = True
   
BEFORE_EXIT:
   Set cls = Nothing
   Exit Function
ErrHandle:
   Set cls = Nothing
   Call gErrhandler.LogError(MODULE_NAME, "LoadCboBank")
   Err.Raise gErrhandler.LastErrNo, "LoadCboBank", gErrhandler.LastErrMsg
End Function

Public Function LoadCboPrintChequeSetting(cbo As ComboBox, ByRef outArray As CgrdArray, Optional sOrgID As String = "", Optional bHaveBlankRecord As Boolean = True, Optional ByVal isShowMsg As Boolean = True) As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   Dim cls As clsPipeData
   Dim i As Long
   Dim mArray As CgrdArray
   Dim pdata() As String
   Set mArray = New CgrdArray
   Call mArray.Init(COL_PRINT_CQ_SETTING.C_COUNT)
   Call cbo.Clear
   
   Set outArray = New CgrdArray
   Call outArray.Init(COL_PRINT_CQ_SETTING.C_COUNT)
   outArray.Clear
   
   LoadCboPrintChequeSetting = False
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
        
   
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", sOrgID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "STATUS", ACTIVE_CODE) Then GoTo BEFORE_EXIT
   If Not modUtil.CallService(gSaSc, "A3_LstPrintChequeSetting", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   RowCount = val(SASDGetValue(gSaSc, rcode, row_count))
   
   Set cls = New clsPipeData
   
   If Not cls.Init(gSaSc, ColumnPipe, RowCount, COL_PRINT_CQ_SETTING.C_COUNT, rcode) Then
      GoTo BEFORE_EXIT
   End If
   
   Call cls.SetValue(COL_PRINT_CQ_SETTING.C_PRINT_SETTING_ID, "PRINT_SETTING_ID")
   Call cls.SetValue(COL_PRINT_CQ_SETTING.C_PRINTER_MODEL, "PRINTER_MODEL")
   
   If bHaveBlankRecord Then
      ReDim pdata(COL_PRINT_CQ_SETTING.C_COUNT) As String
      cbo.AddItem ""
      mArray.Add pdata
   End If
   
   For i = 0 To RowCount - 1
      ReDim pdata(COL_PRINT_CQ_SETTING.C_COUNT) As String
      pdata(COL_PRINT_CQ_SETTING.C_PRINT_SETTING_ID) = cls.GetValue(COL_PRINT_CQ_SETTING.C_PRINT_SETTING_ID)
      pdata(COL_PRINT_CQ_SETTING.C_PRINTER_MODEL) = cls.GetValue(COL_PRINT_CQ_SETTING.C_PRINTER_MODEL)

      cbo.AddItem pdata(COL_PRINT_CQ_SETTING.C_PRINTER_MODEL)
      mArray.Add pdata
   Next i

   Call CloneMarray(mArray, outArray)
   LoadCboPrintChequeSetting = True
   
BEFORE_EXIT:
   Set cls = Nothing
   Exit Function
ErrHandle:
   Set cls = Nothing
   Call gErrhandler.LogError(MODULE_NAME, "LoadCboPrintChequeSetting")
   Err.Raise gErrhandler.LastErrNo, "LoadCboPrintChequeSetting", gErrhandler.LastErrMsg
End Function

Public Function LoadCboEmployeeBail(cbo As ComboBox, pOrgID As String, ByRef outArray As CgrdArray, Optional bHaveBlankRecord As Boolean = True, Optional ByVal isShowMsg As Boolean = True) As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   Dim cls As clsPipeData
   Dim i As Long
   Dim mArray As CgrdArray
   Dim pdata() As String
   Set mArray = New CgrdArray
   Call mArray.Init(COL_EMPLOYEE_BAIL.C_COUNT)
   Call cbo.Clear
   
   Set outArray = New CgrdArray
   Call outArray.Init(COL_EMPLOYEE_BAIL.C_COUNT)
   outArray.Clear
   
   LoadCboEmployeeBail = False
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", pOrgID) Then GoTo BEFORE_EXIT
   If Not modUtil.CallService(gSaSc, "A2_LstEmployeeBailCbo", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode, , , isShowMsg) Then GoTo BEFORE_EXIT
   
   RowCount = val(SASDGetValue(gSaSc, rcode, row_count))
   
   Set cls = New clsPipeData
   Call cls.Init(gSaSc, ColumnPipe, RowCount, COL_EMPLOYEE_BAIL.C_COUNT, rcode)
   Call cls.SetValue(COL_EMPLOYEE_BAIL.C_EMP_BB_ID, "EMP_BB_ID")
   Call cls.SetValue(COL_EMPLOYEE_BAIL.C_CARD_ID, "CARD_ID")
   Call cls.SetValue(COL_EMPLOYEE_BAIL.C_EMP_NAME, "EMP_NAME")
   Call cls.SetValue(COL_EMPLOYEE_BAIL.C_EMP_POS, "EMP_POS")
 
   If bHaveBlankRecord Then
      ReDim pdata(COL_EMPLOYEE_BAIL.C_COUNT) As String
      cbo.AddItem ""
      mArray.Add pdata
   End If
   
   
   For i = 0 To RowCount - 1
      ReDim pdata(COL_EMPLOYEE_BAIL.C_COUNT) As String
      pdata(COL_EMPLOYEE_BAIL.C_EMP_BB_ID) = cls.GetValue(COL_EMPLOYEE_BAIL.C_EMP_BB_ID)
      pdata(COL_EMPLOYEE_BAIL.C_CARD_ID) = cls.GetValue(COL_EMPLOYEE_BAIL.C_CARD_ID)
      pdata(COL_EMPLOYEE_BAIL.C_EMP_NAME) = cls.GetValue(COL_EMPLOYEE_BAIL.C_EMP_NAME)
      pdata(COL_EMPLOYEE_BAIL.C_EMP_POS) = cls.GetValue(COL_EMPLOYEE_BAIL.C_EMP_POS)

      cbo.AddItem pdata(COL_EMPLOYEE_BAIL.C_EMP_NAME)
      mArray.Add pdata
   Next i

   Call CloneMarray(mArray, outArray)
   LoadCboEmployeeBail = True
   
BEFORE_EXIT:
   Set cls = Nothing
   Exit Function
ErrHandle:
   Set cls = Nothing
   Call gErrhandler.LogError(MODULE_NAME, "LoadCboEmployeeBail")
   Err.Raise gErrhandler.LastErrNo, "LoadCboEmployeeBail", gErrhandler.LastErrMsg
End Function

Public Function LoadCboSelectEmployeeBail(cbo As ComboSelect, pOrgID As String, ByRef outArray As CgrdArray, Optional bHaveBlankRecord As Boolean = True, Optional ByVal isShowMsg As Boolean = True) As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   Dim cls As clsPipeData
   Dim i As Long
   Dim mArray As CgrdArray
   Dim pdata() As String
   Set mArray = New CgrdArray
   Call mArray.Init(COL_EMPLOYEE_BAIL.C_COUNT)
   Call cbo.Clear
   
   Set outArray = New CgrdArray
   Call outArray.Init(COL_EMPLOYEE_BAIL.C_COUNT)
   outArray.Clear
   
   LoadCboSelectEmployeeBail = False
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", pOrgID) Then GoTo BEFORE_EXIT
   If Not modUtil.CallService(gSaSc, "A2_LstEmployeeBailCbo", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode, , , isShowMsg) Then GoTo BEFORE_EXIT
   
   RowCount = val(SASDGetValue(gSaSc, rcode, row_count))
   
   Set cls = New clsPipeData
   Call cls.Init(gSaSc, ColumnPipe, RowCount, COL_EMPLOYEE_BAIL.C_COUNT, rcode)
   Call cls.SetValue(COL_EMPLOYEE_BAIL.C_EMP_BB_ID, "EMP_BB_ID")
   Call cls.SetValue(COL_EMPLOYEE_BAIL.C_CARD_ID, "CARD_ID")
   Call cls.SetValue(COL_EMPLOYEE_BAIL.C_EMP_NAME, "EMP_NAME")
   Call cls.SetValue(COL_EMPLOYEE_BAIL.C_EMP_POS, "EMP_POS")
 
   If bHaveBlankRecord Then
      ReDim pdata(COL_EMPLOYEE_BAIL.C_COUNT) As String
      cbo.AddItemData ""
      mArray.Add pdata
   End If
   
   
   For i = 0 To RowCount - 1
      ReDim pdata(COL_EMPLOYEE_BAIL.C_COUNT) As String
      pdata(COL_EMPLOYEE_BAIL.C_EMP_BB_ID) = cls.GetValue(COL_EMPLOYEE_BAIL.C_EMP_BB_ID)
      pdata(COL_EMPLOYEE_BAIL.C_CARD_ID) = cls.GetValue(COL_EMPLOYEE_BAIL.C_CARD_ID)
      pdata(COL_EMPLOYEE_BAIL.C_EMP_NAME) = cls.GetValue(COL_EMPLOYEE_BAIL.C_EMP_NAME)
      pdata(COL_EMPLOYEE_BAIL.C_EMP_POS) = cls.GetValue(COL_EMPLOYEE_BAIL.C_EMP_POS)

      cbo.AddItemData pdata(COL_EMPLOYEE_BAIL.C_EMP_NAME)
      mArray.Add pdata
   Next i

   Call CloneMarray(mArray, outArray)
   LoadCboSelectEmployeeBail = True
   
BEFORE_EXIT:
   Set cls = Nothing
   Exit Function
ErrHandle:
   Set cls = Nothing
   Call gErrhandler.LogError(MODULE_NAME, "LoadCboSelectEmployeeBail")
   Err.Raise gErrhandler.LastErrNo, "LoadCboSelectEmployeeBail", gErrhandler.LastErrMsg
End Function

Public Function LoadCboDebtor(cbo As ComboBox, pDebtorType As String, ByRef outArray As CgrdArray, pOrgCodeFrom As String, Optional pOrgCodeTo As String = "", Optional bHaveBlankRecord As Boolean = True, Optional ByVal isShowMsg As Boolean = True) As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   Dim cls As clsPipeData
   Dim i As Long
   Dim mArray As CgrdArray
   Dim pdata() As String
   Set mArray = New CgrdArray
   Call mArray.Init(COL_DEBTOR.C_COUNT)
   Call cbo.Clear
   
   Set outArray = New CgrdArray
   Call outArray.Init(COL_DEBTOR.C_COUNT)
   outArray.Clear
   
   LoadCboDebtor = False
   
   If pOrgCodeTo = "" Then
      pOrgCodeTo = pOrgCodeFrom
   End If
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE_FROM", pOrgCodeFrom) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE_TO", pOrgCodeTo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DEBTOR_TYPE", pDebtorType) Then GoTo BEFORE_EXIT
   If Not modUtil.CallService(gSaSc, "A2_LstFatalityCbo", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode, , , isShowMsg) Then GoTo BEFORE_EXIT
   
   RowCount = val(SASDGetValue(gSaSc, rcode, row_count))
   
   Set cls = New clsPipeData
   Call cls.Init(gSaSc, ColumnPipe, RowCount, COL_DEBTOR.C_COUNT, rcode)
   Call cls.SetValue(COL_DEBTOR.C_CARD_ID, "CARD_ID")
   Call cls.SetValue(COL_DEBTOR.C_DEBTOR_NAME, "DEBTOR_NAME")
   Call cls.SetValue(COL_DEBTOR.C_DEBTOR_ID, "DEBTOR_ID")
 
   If bHaveBlankRecord Then
      ReDim pdata(COL_DEBTOR.C_COUNT) As String
      cbo.AddItem ""
      mArray.Add pdata
   End If
   
   
   For i = 0 To RowCount - 1
      ReDim pdata(COL_DEBTOR.C_COUNT) As String
      pdata(COL_DEBTOR.C_DEBTOR_NAME) = cls.GetValue(COL_DEBTOR.C_DEBTOR_NAME)
      pdata(COL_DEBTOR.C_CARD_ID) = cls.GetValue(COL_DEBTOR.C_CARD_ID)
      pdata(COL_DEBTOR.C_DEBTOR_ID) = cls.GetValue(COL_DEBTOR.C_DEBTOR_ID)
      
      cbo.AddItem pdata(COL_DEBTOR.C_DEBTOR_NAME)
      mArray.Add pdata
   Next i

   Call CloneMarray(mArray, outArray)
   LoadCboDebtor = True
   
BEFORE_EXIT:
   Set cls = Nothing
   Exit Function
ErrHandle:
   Set cls = Nothing
   Call gErrhandler.LogError(MODULE_NAME, "LoadCboDebtor")
   Err.Raise gErrhandler.LastErrNo, "LoadCboDebtor", gErrhandler.LastErrMsg
End Function

Public Function LoadCboExpenseType(ByRef cbo As ComboSelect, _
                                                                     Optional pBudgetType As String = "", Optional pStatus As String = "Y", _
                                                                     Optional isShowMsg As Boolean = False, Optional bHasBlank As Boolean = False) As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   Dim cls As clsPipeData
   Dim i As Long
   Dim pdata(COL_EXPENSE_GROUP.C_COUNT) As String
   
   LoadCboExpenseType = False
   
   Call cbo.Clear
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_TYPE", pBudgetType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "STATUS", pStatus) Then GoTo BEFORE_EXIT
   If Not modUtil.CallService(gSaSc, "A1_LstExpenseGroup", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode, , , isShowMsg) Then GoTo BEFORE_EXIT
   
   RowCount = val(SASDGetValue(gSaSc, rcode, row_count))
   
   Set cls = New clsPipeData
   Call cls.Init(gSaSc, ColumnPipe, RowCount, COL_EXPENSE_GROUP.C_COUNT, rcode)
   
   Call cls.SetValue(COL_EXPENSE_GROUP.C_EXP_GROUP_ID, "EXP_GROUP_ID")
   Call cls.SetValue(COL_EXPENSE_GROUP.C_EXP_GROUP_NAME, "EXP_GROUP_NAME")
   Call cls.SetValue(COL_EXPENSE_GROUP.C_BUDGET_TYPE, "BUDGET_TYPE")
   Call cls.SetValue(COL_EXPENSE_GROUP.C_ORDER_NO, "ORDER_NO")
   Call cls.SetValue(COL_EXPENSE_GROUP.C_STATUS, "STATUS")
   Call cls.SetValue(COL_EXPENSE_GROUP.C_CREATE_USER, "CREATE_USER")
   Call cls.SetValue(COL_EXPENSE_GROUP.C_CREATE_DATETIME, "CREATE_DATETIME")
   Call cls.SetValue(COL_EXPENSE_GROUP.C_UPDATE_USER, "UPDATE_USER")
   Call cls.SetValue(COL_EXPENSE_GROUP.C_UPDATE_DATETIME, "UPDATE_DATETIME")
   
   For i = 1 To RowCount
      pdata(COL_EXPENSE_GROUP.C_EXP_GROUP_ID) = cls.GetValue(COL_EXPENSE_GROUP.C_EXP_GROUP_ID)
      pdata(COL_EXPENSE_GROUP.C_EXP_GROUP_NAME) = cls.GetValue(COL_EXPENSE_GROUP.C_EXP_GROUP_NAME)
      pdata(COL_EXPENSE_GROUP.C_BUDGET_TYPE) = cls.GetValue(COL_EXPENSE_GROUP.C_BUDGET_TYPE)
      pdata(COL_EXPENSE_GROUP.C_ORDER_NO) = cls.GetValue(COL_EXPENSE_GROUP.C_ORDER_NO)
      pdata(COL_EXPENSE_GROUP.C_STATUS) = cls.GetValue(COL_EXPENSE_GROUP.C_STATUS)
      pdata(COL_EXPENSE_GROUP.C_CREATE_USER) = cls.GetValue(COL_EXPENSE_GROUP.C_CREATE_USER)
      pdata(COL_EXPENSE_GROUP.C_CREATE_DATETIME) = ThaiDate(cls.GetValue(COL_EXPENSE_GROUP.C_CREATE_DATETIME))
      pdata(COL_EXPENSE_GROUP.C_UPDATE_USER) = cls.GetValue(COL_EXPENSE_GROUP.C_UPDATE_USER)
      pdata(COL_EXPENSE_GROUP.C_UPDATE_DATETIME) = ThaiDate(cls.GetValue(COL_EXPENSE_GROUP.C_UPDATE_DATETIME))
      
      Select Case pdata(COL_EXPENSE_GROUP.C_BUDGET_TYPE)
         Case "P"
            pdata(COL_EXPENSE_GROUP.C_BUDGET_TYPE_NAME) = CONST_TEXT_BUDGET_TYPE_P
         Case "O"
            pdata(COL_EXPENSE_GROUP.C_BUDGET_TYPE_NAME) = CONST_TEXT_BUDGET_TYPE_O
         Case "I"
            pdata(COL_EXPENSE_GROUP.C_BUDGET_TYPE_NAME) = CONST_TEXT_BUDGET_TYPE_I
         Case "E"
            pdata(COL_EXPENSE_GROUP.C_BUDGET_TYPE_NAME) = CONST_TEXT_BUDGET_TYPE_E
      End Select
      
      Call cbo.AddItemData(pdata(COL_EXPENSE_GROUP.C_EXP_GROUP_NAME), _
                                                pdata(COL_EXPENSE_GROUP.C_EXP_GROUP_ID), _
                                                pdata(COL_EXPENSE_GROUP.C_BUDGET_TYPE), , _
                                                pdata(COL_EXPENSE_GROUP.C_ORDER_NO), _
                                                pdata(COL_EXPENSE_GROUP.C_STATUS))
   Next i
      
   LoadCboExpenseType = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadCboExpenseType")
   Err.Raise gErrhandler.LastErrNo, "LoadCboExpenseType", gErrhandler.LastErrMsg
End Function

'ประเภทบัญชี
Public Sub LoadCboBankType(ByRef cboBankType As ComboBox, ByVal orgCenter As String)
   On Error GoTo ErrHandle

      cboBankType.Clear
      cboBankType.AddItem ("")
      cboBankType.AddItem (BOOK_BANK_TYPE_C_NAME)
      cboBankType.AddItem (BOOK_BANK_TYPE_K_NAME)
      cboBankType.AddItem (BOOK_BANK_TYPE_M_NAME)
      cboBankType.AddItem (BOOK_BANK_TYPE_S_NAME)
      cboBankType.AddItem (BOOK_BANK_TYPE_O_NAME)
      If orgCenter = "Y" Then
         cboBankType.AddItem (BOOK_BANK_TYPE_E_NAME)
      Else
         cboBankType.AddItem (BOOK_BANK_TYPE_T_NAME)
      End If
      cboBankType.listindex = 0

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadCboBankType")
   Err.Raise gErrhandler.LastErrNo, "LoadCboBankType", gErrhandler.LastErrMsg
End Sub

'ประเภทบัญชี
Public Function GetBankTypeCode(cbo As ComboBox) As String
On Error GoTo ErrHandle
   GetBankTypeCode = ""

      Select Case cbo.Text
         Case BOOK_BANK_TYPE_C_NAME: GetBankTypeCode = BOOK_BANK_TYPE_C
         Case BOOK_BANK_TYPE_K_NAME: GetBankTypeCode = BOOK_BANK_TYPE_K
         Case BOOK_BANK_TYPE_M_NAME: GetBankTypeCode = BOOK_BANK_TYPE_M
         Case BOOK_BANK_TYPE_S_NAME: GetBankTypeCode = BOOK_BANK_TYPE_S
         Case BOOK_BANK_TYPE_O_NAME: GetBankTypeCode = BOOK_BANK_TYPE_O
         Case BOOK_BANK_TYPE_E_NAME: GetBankTypeCode = BOOK_BANK_TYPE_E
         Case BOOK_BANK_TYPE_T_NAME: GetBankTypeCode = BOOK_BANK_TYPE_T
         Case Else: GetBankTypeCode = ""
      End Select

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetCboBankTypeCode")
   Err.Raise gErrhandler.LastErrNo, "GetEQStatusCode", gErrhandler.LastErrMsg
End Function

