VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsExpense"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "clsExpense"

Private Type ExpenseData
   EXP_ID As String
   EXP_CODE As String
   EXP_NAME As String
   EXP_AVAIL_AMT As String
   
   EXP_BUDGET_TYPE As String
   EXP_BUDGET_YEAR As String
   EXP_EXP_NAME_ABBR As String
   EXP_STATUS As String
   EXP_FROM_MIS_FLAG As String
   EXP_USE_FLAG As String
   EXP_GROUP_ID As String
   EXP_GROUP_NAME As String
End Type

Private Type ExpenseGroupData
   EXP_GROUP_ID As String
   EXP_GROUP_NAME As String
   EXP_BUDGET_TYPE As String
   EXP_BUDGET_TYPE_NAME As String
   EXP_ORDER_NO As String
   EXP_STATUS As String
End Type

Private mOrgID As String
Private mBudgetYear As String
Private mWhereStatus As String
Private mExpStatus As String
Private mBranchBudgetFlag As String

Private mData() As ExpenseData
Private mExpGroupData() As ExpenseGroupData

Private bHasData As Boolean

Private mCboHasFreeItem() As Boolean
Private mLoadedCombo As Integer

Private mDataCount As Long
Private mDatIndex As Integer

Public Enum Enum_ExpenseStatus
   Exp_Use = 0
   Exp_Unuse
   Exp_All
   Exp_Group
End Enum

Public Function Init(ByVal sOrgID As String, ByVal sBudgetYear As String, Optional ByVal useFlag As Enum_ExpenseStatus = Exp_Use, Optional ByVal sBranchBudgetFlag As String = "") As Boolean
   On Error GoTo ErrHandle
   Init = False

   mOrgID = sOrgID
   mBudgetYear = sBudgetYear
   mBranchBudgetFlag = sBranchBudgetFlag
   mLoadedCombo = 0
   bHasData = False
   
   Select Case useFlag
      Case Exp_Use
         mWhereStatus = "Y"
         mExpStatus = "Y"
      Case Exp_Unuse
         mWhereStatus = "Y"
         mExpStatus = "N"
      Case Exp_All
         mWhereStatus = "N"
         mExpStatus = ""
      Case Exp_Group
         mWhereStatus = "N"
         mExpStatus = ""
   End Select
   
   If useFlag <> Exp_Group Then
      If mOrgID = "" Then
         If Not LoadData_ExpenseItem_WithOut_OrgID Then GoTo BEFORE_EXIT
      Else
         If Not LoadData_ExpenseItem Then GoTo BEFORE_EXIT
      End If
   Else
      If Not LoadData_ExpenseGroupItem Then GoTo BEFORE_EXIT
   End If
   bHasData = True

   Init = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "init")
   Err.Raise gErrhandler.LastErrNo, "init", gErrhandler.LastErrMsg
End Function

Private Function LoadData_ExpenseItem_WithOut_OrgID() As Boolean
   On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   Dim clsExp As clsPipeData
   Dim sServiceName As String

   Dim i As Integer

   LoadData_ExpenseItem_WithOut_OrgID = False
   
   sServiceName = "A1_LstExpense" 'List ข้อมูล ประเภทค่าใช้จ่ายของข้อมูลหลัก

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   mBudgetYear = IIf(mBudgetYear = "", gUser.Default_Budget_Year, mBudgetYear)
   
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BRANCH_BUDGET_FLAG", mBranchBudgetFlag) Then GoTo BEFORE_EXIT
   If mExpStatus <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "STATUS", mExpStatus) Then GoTo BEFORE_EXIT
   End If
   If Not modUtil.CallService(gSaSc, sServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_List(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   RowCount = Val(SASDGetValue(gSaSc, rcode, row_count))
   If RowCount <= 0 Then GoTo BEFORE_EXIT
   
   Set clsExp = New clsPipeData
   Call clsExp.Init(gSaSc, columnpipe, RowCount, EXPENSE_DAT.C_COUNT, rcode)

   Call clsExp.SetValue(EXPENSE_DAT.C_ID, "EXP_ID")
   Call clsExp.SetValue(EXPENSE_DAT.C_CODE, "EXP_CODE")
   Call clsExp.SetValue(EXPENSE_DAT.C_NAME, "EXP_NAME")
   Call clsExp.SetValue(EXPENSE_DAT.C_AVAILABLE_AMT, "AVAILABLE_AMT")
   
   Call clsExp.SetValue(EXPENSE_DAT.C_BUDGET_TYPE, "BUDGET_TYPE")
   Call clsExp.SetValue(EXPENSE_DAT.C_BUDGET_YEAR, "BUDGET_YEAR")
   Call clsExp.SetValue(EXPENSE_DAT.C_EXP_NAME_ABBR, "EXP_NAME_ABBR")
   Call clsExp.SetValue(EXPENSE_DAT.C_STATUS, "STATUS")
   Call clsExp.SetValue(EXPENSE_DAT.C_FROM_MIS_FLAG, "FROM_MIS_FLAG")
   Call clsExp.SetValue(EXPENSE_DAT.C_USE_FLAG, "USE_FLAG")
   Call clsExp.SetValue(EXPENSE_DAT.C_EXP_GROUP_ID, "EXP_GROUP_ID")
   Call clsExp.SetValue(EXPENSE_DAT.C_EXP_GROUP_NAME, "EXP_GROUP_NAME")
      
   ReDim mData(RowCount) As ExpenseData

   For i = 0 To RowCount - 1
   
      mData(i).EXP_ID = clsExp.GetValue(EXPENSE_DAT.C_ID)
      mData(i).EXP_CODE = clsExp.GetValue(EXPENSE_DAT.C_CODE)
      mData(i).EXP_NAME = clsExp.GetValue(EXPENSE_DAT.C_NAME)
      mData(i).EXP_AVAIL_AMT = clsExp.GetValue(EXPENSE_DAT.C_AVAILABLE_AMT)
      
      mData(i).EXP_BUDGET_TYPE = clsExp.GetValue(EXPENSE_DAT.C_BUDGET_TYPE)
      mData(i).EXP_BUDGET_YEAR = clsExp.GetValue(EXPENSE_DAT.C_BUDGET_YEAR)
      mData(i).EXP_EXP_NAME_ABBR = clsExp.GetValue(EXPENSE_DAT.C_EXP_NAME_ABBR)
      mData(i).EXP_STATUS = clsExp.GetValue(EXPENSE_DAT.C_STATUS)
      mData(i).EXP_FROM_MIS_FLAG = clsExp.GetValue(EXPENSE_DAT.C_FROM_MIS_FLAG)
      mData(i).EXP_USE_FLAG = clsExp.GetValue(EXPENSE_DAT.C_USE_FLAG)
      mData(i).EXP_GROUP_ID = clsExp.GetValue(EXPENSE_DAT.C_EXP_GROUP_ID)
      mData(i).EXP_GROUP_NAME = clsExp.GetValue(EXPENSE_DAT.C_EXP_GROUP_NAME)

   Next i
   
   mDataCount = RowCount
   LoadData_ExpenseItem_WithOut_OrgID = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData_ExpenseItem_WithOut_OrgID")
   Err.Raise gErrhandler.LastErrNo, "LoadData_ExpenseItem_WithOut_OrgID", gErrhandler.LastErrMsg
End Function

Private Function LoadData_ExpenseItem() As Boolean
   On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long

   Dim sServiceName As String
   Dim sServiceOptions As String
   Dim i As Integer

   Dim pData() As String

   Dim clsExp As clsPipeData

   LoadData_ExpenseItem = False

   sServiceName = "A1_LstExpenseMoney"
   sServiceOptions = "C" 'lst ไอเทม รายชื่อ Expense
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   mBudgetYear = IIf(mBudgetYear = "", gUser.Default_Budget_Year, mBudgetYear)
   
   If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTIONS", sServiceOptions) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mOrgID) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "WHERE_STATUS", mWhereStatus) Then GoTo BEFORE_EXIT
   
   If Not mExpStatus = "" Then
      If Not SASDAddVar(gSaSc, pSASD, "STATUS", mExpStatus) Then GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSaSc, pSASD, "BRANCH_BUDGET_FLAG", mBranchBudgetFlag) Then GoTo BEFORE_EXIT

   If Not modUtil.CallService(gSaSc, sServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_List(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   RowCount = Val(SASDGetValue(gSaSc, rcode, row_count))
   If RowCount <= 0 Then GoTo BEFORE_EXIT
   
   Set clsExp = New clsPipeData
   Call clsExp.Init(gSaSc, columnpipe, RowCount, EXPENSE_DAT.C_COUNT, rcode)

   Call clsExp.SetValue(EXPENSE_DAT.C_ID, "EXP_ID")
   Call clsExp.SetValue(EXPENSE_DAT.C_CODE, "EXP_CODE")
   Call clsExp.SetValue(EXPENSE_DAT.C_NAME, "EXP_NAME")
   Call clsExp.SetValue(EXPENSE_DAT.C_AVAILABLE_AMT, "AVAILABLE_AMT")
   
   Call clsExp.SetValue(EXPENSE_DAT.C_BUDGET_TYPE, "BUDGET_TYPE")
   Call clsExp.SetValue(EXPENSE_DAT.C_BUDGET_YEAR, "BUDGET_YEAR")
   Call clsExp.SetValue(EXPENSE_DAT.C_EXP_NAME_ABBR, "EXP_NAME_ABBR")
   Call clsExp.SetValue(EXPENSE_DAT.C_STATUS, "STATUS")
   Call clsExp.SetValue(EXPENSE_DAT.C_FROM_MIS_FLAG, "FROM_MIS_FLAG")
   Call clsExp.SetValue(EXPENSE_DAT.C_USE_FLAG, "USE_FLAG")
   Call clsExp.SetValue(EXPENSE_DAT.C_EXP_GROUP_ID, "EXP_GROUP_ID")
   Call clsExp.SetValue(EXPENSE_DAT.C_EXP_GROUP_NAME, "EXP_GROUP_NAME")
   
   ReDim mData(RowCount) As ExpenseData

   For i = 0 To RowCount - 1
      mData(i).EXP_ID = clsExp.GetValue(EXPENSE_DAT.C_ID)
      mData(i).EXP_CODE = clsExp.GetValue(EXPENSE_DAT.C_CODE)
      mData(i).EXP_NAME = clsExp.GetValue(EXPENSE_DAT.C_NAME)
      mData(i).EXP_AVAIL_AMT = clsExp.GetValue(EXPENSE_DAT.C_AVAILABLE_AMT)
      
      mData(i).EXP_BUDGET_TYPE = clsExp.GetValue(EXPENSE_DAT.C_BUDGET_TYPE)
      mData(i).EXP_BUDGET_YEAR = clsExp.GetValue(EXPENSE_DAT.C_BUDGET_YEAR)
      mData(i).EXP_EXP_NAME_ABBR = clsExp.GetValue(EXPENSE_DAT.C_EXP_NAME_ABBR)
      mData(i).EXP_STATUS = clsExp.GetValue(EXPENSE_DAT.C_STATUS)
      mData(i).EXP_FROM_MIS_FLAG = clsExp.GetValue(EXPENSE_DAT.C_FROM_MIS_FLAG)
      mData(i).EXP_USE_FLAG = clsExp.GetValue(EXPENSE_DAT.C_USE_FLAG)
      mData(i).EXP_GROUP_ID = clsExp.GetValue(EXPENSE_DAT.C_EXP_GROUP_ID)
      mData(i).EXP_GROUP_NAME = clsExp.GetValue(EXPENSE_DAT.C_EXP_GROUP_NAME)
   Next i
   
   mDataCount = RowCount
   LoadData_ExpenseItem = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataCbo_ExpenseItem")
   Err.Raise gErrhandler.LastErrNo, "LoadDataCbo_ExpenseItem", gErrhandler.LastErrMsg
End Function

Private Function LoadData_ExpenseGroupItem() As Boolean
   On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long

   Dim sServiceName As String
   Dim sServiceOptions As String
   Dim i As Integer

   Dim pData() As String

   Dim clsExp As clsPipeData

   LoadData_ExpenseGroupItem = False

   sServiceName = "A1_LstExpenseGroup"
   sServiceOptions = "C" 'lst ไอเทม รายชื่อ Expense
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   mBudgetYear = IIf(mBudgetYear = "", gUser.Default_Budget_Year, mBudgetYear)
      
   If Not SASDAddVar(gSaSc, pSASD, "STATUS", "Y") Then GoTo BEFORE_EXIT

   If Not modUtil.CallService(gSaSc, sServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_List(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   RowCount = Val(SASDGetValue(gSaSc, rcode, row_count))
   If RowCount <= 0 Then GoTo BEFORE_EXIT
   
   Set clsExp = New clsPipeData
   Call clsExp.Init(gSaSc, columnpipe, RowCount, EXPENSE_DAT.C_COUNT, rcode)
   Call clsExp.SetValue(EXPENSE_GROUP_DAT.C_EXP_GROUP_ID, "EXP_GROUP_ID")
   Call clsExp.SetValue(EXPENSE_GROUP_DAT.C_EXP_GROUP_NAME, "EXP_GROUP_NAME")
   Call clsExp.SetValue(EXPENSE_GROUP_DAT.C_BUDGET_TYPE, "BUDGET_TYPE")
   Call clsExp.SetValue(EXPENSE_GROUP_DAT.C_BUDGET_TYPE_NAME, "BUDGET_TYPE_NAME")
   Call clsExp.SetValue(EXPENSE_GROUP_DAT.C_ORDER_NO, "ORDER")
   Call clsExp.SetValue(EXPENSE_GROUP_DAT.C_STATUS, "STATUS")
   
   ReDim mExpGroupData(RowCount) As ExpenseGroupData

   For i = 0 To RowCount - 1
      mExpGroupData(i).EXP_GROUP_ID = clsExp.GetValue(EXPENSE_GROUP_DAT.C_EXP_GROUP_ID)
      mExpGroupData(i).EXP_GROUP_NAME = clsExp.GetValue(EXPENSE_GROUP_DAT.C_EXP_GROUP_NAME)
      mExpGroupData(i).EXP_BUDGET_TYPE = clsExp.GetValue(EXPENSE_GROUP_DAT.C_BUDGET_TYPE)
      mExpGroupData(i).EXP_BUDGET_TYPE_NAME = clsExp.GetValue(EXPENSE_GROUP_DAT.C_BUDGET_TYPE_NAME)
      mExpGroupData(i).EXP_ORDER_NO = clsExp.GetValue(EXPENSE_GROUP_DAT.C_ORDER_NO)
      mExpGroupData(i).EXP_STATUS = clsExp.GetValue(EXPENSE_GROUP_DAT.C_STATUS)
   Next i
   
   mDataCount = RowCount
   LoadData_ExpenseGroupItem = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataCbo_ExpenseItem")
   Err.Raise gErrhandler.LastErrNo, "LoadDataCbo_ExpenseItem", gErrhandler.LastErrMsg
End Function

Private Function CloneData(ByRef des_ExpData() As ExpenseData, ByRef src_ExpData() As ExpenseData) As Boolean
   On Error GoTo ErrHandle
   Dim ArrItemCount As Integer
   Dim i As Integer

   CloneData = False
   If Not bHasData Then GoTo BEFORE_EXIT

   ArrItemCount = UBound(src_ExpData)
   
   For i = 0 To ArrItemCount - 1
      des_ExpData(i).EXP_ID = src_ExpData(i).EXP_ID
      des_ExpData(i).EXP_CODE = src_ExpData(i).EXP_CODE
      des_ExpData(i).EXP_NAME = src_ExpData(i).EXP_NAME
      des_ExpData(i).EXP_AVAIL_AMT = src_ExpData(i).EXP_AVAIL_AMT
      
      des_ExpData(i).EXP_BUDGET_TYPE = src_ExpData(i).EXP_BUDGET_TYPE
      des_ExpData(i).EXP_BUDGET_YEAR = src_ExpData(i).EXP_BUDGET_YEAR
      des_ExpData(i).EXP_EXP_NAME_ABBR = src_ExpData(i).EXP_EXP_NAME_ABBR
      des_ExpData(i).EXP_FROM_MIS_FLAG = src_ExpData(i).EXP_FROM_MIS_FLAG
      des_ExpData(i).EXP_STATUS = src_ExpData(i).EXP_STATUS
      des_ExpData(i).EXP_USE_FLAG = src_ExpData(i).EXP_USE_FLAG
   Next i

   CloneData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CloneData")
   Err.Raise gErrhandler.LastErrNo, "CloneData", gErrhandler.LastErrMsg
End Function

Public Function LoadData_ExpenseData(ByRef out_ExpData As clsExpenseData) As Boolean
   On Error GoTo ErrHandle
   Dim i As Integer

   LoadData_ExpenseData = False

   Set out_ExpData = New clsExpenseData
   Call out_ExpData.Initialize
   
   If Not bHasData Then GoTo BEFORE_EXIT
   
   For i = 0 To DataCount - 1
      Call out_ExpData.Add(mData(i).EXP_ID, mData(i).EXP_CODE, mData(i).EXP_NAME, mData(i).EXP_AVAIL_AMT, _
         mData(i).EXP_BUDGET_TYPE, mData(i).EXP_BUDGET_YEAR, mData(i).EXP_EXP_NAME_ABBR, _
         mData(i).EXP_FROM_MIS_FLAG, mData(i).EXP_USE_FLAG, mData(i).EXP_GROUP_ID, mData(i).EXP_GROUP_NAME)
   Next i

   LoadData_ExpenseData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadData_ExpenseData")
   Err.Raise gErrhandler.LastErrNo, "LoadData_ExpenseData", gErrhandler.LastErrMsg
End Function

Public Function LoadData_CboExpenseName(ByRef cboExpName As ComboSelect, InsertFree As Boolean) As Boolean
   On Error GoTo ErrHandle
   Dim i As Integer

   LoadData_CboExpenseName = False
   If Not bHasData Then GoTo BEFORE_EXIT
  
   cboExpName.LockLevel = cbsFull
   Call cboExpName.Clear
      
   ReDim Preserve mCboHasFreeItem(mLoadedCombo) As Boolean
   
   If InsertFree Then
      Call cboExpName.AddItemData("")
      mCboHasFreeItem(mLoadedCombo) = True
   Else
      mCboHasFreeItem(mLoadedCombo) = False
   End If

   For i = 0 To mDataCount - 1
      Call cboExpName.AddItemData(mData(i).EXP_NAME, , , IIf(InsertFree, i + 1, i))
   Next i
   
   cboExpName.listindex = -1
   
   mLoadedCombo = mLoadedCombo + 1
   LoadData_CboExpenseName = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadData_CboExpenseName")
   Err.Raise gErrhandler.LastErrNo, "LoadData_CboExpenseName", gErrhandler.LastErrMsg
End Function

Public Function LoadData_CboExpenseGroupName(ByRef cboExpName As ComboSelect, InsertFree As Boolean) As Boolean
   On Error GoTo ErrHandle
   Dim i As Integer

   LoadData_CboExpenseGroupName = False
   If Not bHasData Then GoTo BEFORE_EXIT
  
   cboExpName.LockLevel = cbsFull
   Call cboExpName.Clear
      
   ReDim Preserve mCboHasFreeItem(mLoadedCombo) As Boolean
   
   If InsertFree Then
      Call cboExpName.AddItemData("")
      mCboHasFreeItem(mLoadedCombo) = True
   Else
      mCboHasFreeItem(mLoadedCombo) = False
   End If

   For i = 0 To mDataCount - 1
      Call cboExpName.AddItemData(mExpGroupData(i).EXP_GROUP_NAME, , , IIf(InsertFree, i + 1, i))
   Next i

   cboExpName.listindex = -1
   
   mLoadedCombo = mLoadedCombo + 1
   LoadData_CboExpenseGroupName = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadData_CboExpenseName")
   Err.Raise gErrhandler.LastErrNo, "LoadData_CboExpenseName", gErrhandler.LastErrMsg
End Function

Public Function Clear() As Boolean
   On Error GoTo ErrHandle

   Clear = False

   ReDim mData(1) As ExpenseData
  
   mDataCount = 1
   mDatIndex = 0
   
   Clear = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Clear")
   Err.Raise gErrhandler.LastErrNo, "Clear", gErrhandler.LastErrMsg
End Function

Public Property Get DataCount()
   DataCount = mDataCount
End Property

Public Function Add(pData() As String) As Boolean
   On Error GoTo ErrHandle
  
   Add = False
   
   If mDatIndex > mDataCount - 1 Then GoTo BEFORE_EXIT
   
   mData(mDatIndex).EXP_ID = pData(EXPENSE_DAT.C_ID)
   mData(mDatIndex).EXP_CODE = pData(EXPENSE_DAT.C_CODE)
   mData(mDatIndex).EXP_NAME = pData(EXPENSE_DAT.C_NAME)
   mData(mDatIndex).EXP_AVAIL_AMT = pData(EXPENSE_DAT.C_AVAILABLE_AMT)
   
   mDatIndex = mDatIndex + 1
    
   Add = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Add")
   Err.Raise gErrhandler.LastErrNo, "Add", gErrhandler.LastErrMsg
End Function

Public Property Get orgId()
   On Error GoTo ErrHandle
   
   If Not bHasData Then GoTo BEFORE_EXIT

   orgId = mOrgID

BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_OrgID")
   Err.Raise gErrhandler.LastErrNo, "PropGet_OrgID", gErrhandler.LastErrMsg
End Property

Public Property Get EXP_ID(ByVal iRow As Integer, Optional ByVal CboIndex As Integer = 0)
   On Error GoTo ErrHandle
   
   If iRow = -1 Then GoTo BEFORE_EXIT
   
   If Not bHasData Then GoTo BEFORE_EXIT

   If mCboHasFreeItem(CboIndex) = True And Not iRow < 1 Then
      EXP_ID = mData(iRow - 1).EXP_ID
   ElseIf mCboHasFreeItem(CboIndex) = False And Not iRow < 0 Then
      EXP_ID = mData(iRow).EXP_ID
   Else
      EXP_ID = mData(iRow).EXP_ID
   End If
   
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_EXP_ID")
   Err.Raise gErrhandler.LastErrNo, "PropGet_EXP_ID", gErrhandler.LastErrMsg
End Property

Private Property Let Set_EXP_ID(ByVal iRow As Integer, ByVal sEXP_ID As String)
   On Error GoTo ErrHandle
   
   mData(iRow).EXP_ID = sEXP_ID

BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropLet_EXP_ID")
   Err.Raise gErrhandler.LastErrNo, "PropLet_EXP_ID", gErrhandler.LastErrMsg
End Property

Public Property Get EXP_CODE(ByVal iRow As Integer, Optional ByVal CboIndex As Integer = 0)
   On Error GoTo ErrHandle
   If Not bHasData Then GoTo BEFORE_EXIT

   If iRow = -1 Then GoTo BEFORE_EXIT

   If mCboHasFreeItem(CboIndex) = True And Not iRow < 1 Then
      EXP_CODE = mData(iRow - 1).EXP_CODE
   ElseIf mCboHasFreeItem(CboIndex) = False And Not iRow < 0 Then
      EXP_CODE = mData(iRow).EXP_CODE
   Else
      EXP_CODE = mData(iRow).EXP_CODE
   End If

BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_EXP_CODE")
   Err.Raise gErrhandler.LastErrNo, "PropGet_EXP_CODE", gErrhandler.LastErrMsg
End Property

Private Property Let Set_EXP_CODE(ByVal iRow As Integer, ByVal sEXP_CODE As String)
   On Error GoTo ErrHandle
   
   mData(iRow).EXP_CODE = sEXP_CODE

BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropLet_EXP_CODE")
   Err.Raise gErrhandler.LastErrNo, "PropLet_EXP_CODE", gErrhandler.LastErrMsg
End Property

Public Property Get EXP_NAME(ByVal iRow As Integer, Optional ByVal CboIndex As Integer = 0)
   On Error GoTo ErrHandle
   If Not bHasData Then GoTo BEFORE_EXIT

   If iRow = -1 Then GoTo BEFORE_EXIT

   If mCboHasFreeItem(CboIndex) = True And Not iRow < 1 Then
      EXP_NAME = mData(iRow - 1).EXP_NAME
   ElseIf mCboHasFreeItem(CboIndex) = False And Not iRow < 0 Then
      EXP_NAME = mData(iRow).EXP_NAME
   Else
      EXP_NAME = mData(iRow).EXP_NAME
   End If
   
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_EXP_NAME")
   Err.Raise gErrhandler.LastErrNo, "PropGet_EXP_NAME", gErrhandler.LastErrMsg
End Property

Private Property Let Set_EXP_NAME(ByVal iRow As Integer, ByVal sEXP_NAME As String)
   On Error GoTo ErrHandle

   mData(iRow).EXP_NAME = sEXP_NAME

BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropLet_EXP_NAME")
   Err.Raise gErrhandler.LastErrNo, "PropLet_EXP_NAME", gErrhandler.LastErrMsg
End Property

Public Property Get EXP_AVAIL_AMT(ByVal iRow As Integer, _
   Optional ByVal DocStage As Boolean = False, _
   Optional ByVal CboIndex As Integer = 0)
   On Error GoTo ErrHandle
   Dim iiRow As Integer

   If iRow = -1 Then EXP_AVAIL_AMT = 0#: GoTo BEFORE_EXIT
   
   If mCboHasFreeItem(CboIndex) = True And Not iRow < 1 Then
      EXP_AVAIL_AMT = GetAvailableAmtFromExpenseCard(mData(iRow - 1).EXP_ID)
   ElseIf mCboHasFreeItem(CboIndex) = False And Not iRow < 0 Then
      EXP_AVAIL_AMT = GetAvailableAmtFromExpenseCard(mData(iRow).EXP_ID)
   Else
      EXP_AVAIL_AMT = 0#
   End If
      
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_EXP_AVAIL_AMT")
   Err.Raise gErrhandler.LastErrNo, "PropGet_EXP_AVAIL_AMT", gErrhandler.LastErrMsg
End Property

Private Property Let Set_EXP_AVAIL_AMT(ByVal iRow As Integer, ByVal sEXP_AVAIL_AMT As String)
   On Error GoTo ErrHandle

   mData(iRow).EXP_AVAIL_AMT = sEXP_AVAIL_AMT

BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropLet_EXP_AVAIL_AMT")
   Err.Raise gErrhandler.LastErrNo, "PropLet_EXP_AVAIL_AMT", gErrhandler.LastErrMsg
End Property

Public Property Get EXP_USE_BUDGET_TYPE(ByVal iRow As Integer, Optional ByVal CboIndex As Integer = 0) As String
   On Error GoTo ErrHandle

   If iRow = -1 Then GoTo BEFORE_EXIT
   
   If mCboHasFreeItem(CboIndex) = True And Not iRow < 1 Then
      EXP_USE_BUDGET_TYPE = mData(iRow - 1).EXP_BUDGET_TYPE
   ElseIf mCboHasFreeItem(CboIndex) = False And Not iRow < 0 Then
      EXP_USE_BUDGET_TYPE = mData(iRow).EXP_BUDGET_TYPE
   Else
      EXP_USE_BUDGET_TYPE = mData(iRow).EXP_BUDGET_TYPE
   End If

BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_EXP_USE_BUDGET_TYPE")
   Err.Raise gErrhandler.LastErrNo, "PropGet_EXP_USE_BUDGET_TYPE", gErrhandler.LastErrMsg
End Property

Private Function GetAvailableAmtFromExpenseCard(sEXP_ID As String) As Double
   On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   Dim sData As String
   Dim pData() As String
   Dim sServiceName As String
   Dim sServiceOptions As String

   Dim sVal As clsPipeData
   Dim TmpVal As String
   Dim lngTemp As Long
   Dim bEOF As Boolean

   GetAvailableAmtFromExpenseCard = 0#

   sServiceName = "A1_LstExpenseMoney"
   sServiceOptions = "C"

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", Trim$(mBudgetYear)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTIONS", sServiceOptions) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mOrgID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EXP_ID", sEXP_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BRANCH_BUDGET_FLAG", mBranchBudgetFlag) Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSaSc, sServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   RowCount = Val(SASDGetValue(gSaSc, rcode, row_count))
   
   lngTemp = 1 'reset
   bEOF = False
   GetAvailableAmtFromExpenseCard = Val(GetParam(SASDGetValue(gSaSc, rcode, "AVAILABLE_AMT"), lngTemp, bEOF)) ' ออกมา Record เดียวแน่นอน
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetAvailableAmt")
   Err.Raise gErrhandler.LastErrNo, "GetAvailableAmt", gErrhandler.LastErrMsg
End Function

Public Property Get EXP_GROUP_ID(ByVal iRow As Integer)
   On Error GoTo ErrHandle
   If Not bHasData Then GoTo BEFORE_EXIT
   If iRow = -1 Then GoTo BEFORE_EXIT
   EXP_GROUP_ID = mExpGroupData(iRow).EXP_GROUP_ID
   
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_EXP_NAME")
   Err.Raise gErrhandler.LastErrNo, "PropGet_EXP_NAME", gErrhandler.LastErrMsg
End Property

Public Property Get EXP_GROUP_NAME(ByVal iRow As Integer)
   On Error GoTo ErrHandle
   If Not bHasData Then GoTo BEFORE_EXIT
   If iRow = -1 Then GoTo BEFORE_EXIT
   EXP_GROUP_NAME = mExpGroupData(iRow).EXP_GROUP_NAME
   
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_EXP_NAME")
   Err.Raise gErrhandler.LastErrNo, "PropGet_EXP_NAME", gErrhandler.LastErrMsg
End Property

Public Property Get EXP_BUDGET_TYPE(ByVal iRow As Integer)
   On Error GoTo ErrHandle
   If Not bHasData Then GoTo BEFORE_EXIT
   If iRow = -1 Then GoTo BEFORE_EXIT
   EXP_BUDGET_TYPE = mExpGroupData(iRow).EXP_BUDGET_TYPE
   
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_EXP_NAME")
   Err.Raise gErrhandler.LastErrNo, "PropGet_EXP_NAME", gErrhandler.LastErrMsg
End Property

Public Property Get EXP_BUDGET_TYPE_NAME(ByVal iRow As Integer)
   On Error GoTo ErrHandle
   If Not bHasData Then GoTo BEFORE_EXIT
   If iRow = -1 Then GoTo BEFORE_EXIT
   EXP_BUDGET_TYPE_NAME = mExpGroupData(iRow).EXP_BUDGET_TYPE_NAME
   
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_EXP_NAME")
   Err.Raise gErrhandler.LastErrNo, "PropGet_EXP_NAME", gErrhandler.LastErrMsg
End Property
