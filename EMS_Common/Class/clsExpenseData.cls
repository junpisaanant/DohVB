VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsExpenseData"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "clsExpenseData"

Private mDataCount As Long

Private mEXP_ID As Collection
Private mEXP_CODE As Collection
Private mEXP_NAME As Collection
Private mEXP_AVAIL_AMT As Collection

Private mEXP_BUDGET_YEAR As Collection
Private mEXP_EXP_NAME_ABBR As Collection
Private mEXP_BUDGET_TYPE As Collection
Private mEXP_Status As Collection
Private mEXP_FROM_MIS_FLAG As Collection
Private mEXP_USE_FLAG As Collection
Private mEXP_GROUP_ID As Collection
Private mEXP_GROUP_NAME As Collection

Private bInitialized As Boolean

Public Function Initialize()
On Error GoTo ErrHandle

   Set mEXP_ID = New Collection
   Set mEXP_CODE = New Collection
   Set mEXP_NAME = New Collection
   Set mEXP_AVAIL_AMT = New Collection
   
   Set mEXP_BUDGET_YEAR = New Collection
   Set mEXP_EXP_NAME_ABBR = New Collection
   Set mEXP_BUDGET_TYPE = New Collection
   Set mEXP_Status = New Collection
   Set mEXP_FROM_MIS_FLAG = New Collection
   Set mEXP_USE_FLAG = New Collection
   Set mEXP_GROUP_ID = New Collection
   Set mEXP_GROUP_NAME = New Collection
   
   mDataCount = 0
   bInitialized = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Initialize")
   Err.Raise gErrhandler.LastErrNo, "Initialize", gErrhandler.LastErrMsg
End Function

Public Function Add(sEXP_ID As String, sEXP_CODE As String, sEXP_NAME As String, sEXP_AVAIL_AMT As String, _
                    sBUDGET_TYPE As String, sBUDGET_YEAR As String, sNameAbbr As String, _
                    sFromMisFlag As String, sUseFlag As String, sEXP_GROUP_ID As String, sEXP_GROUP_NAME As String)
On Error GoTo ErrHandle

   If Not bInitialized Then
      Call GetResMsg(ERR_CODE_ADD_FAIL, , "clsExpenseData ยังไม่ถูก Initialize", vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If

   Call mEXP_ID.Add(sEXP_ID)
   Call mEXP_CODE.Add(sEXP_CODE)
   Call mEXP_NAME.Add(sEXP_NAME)
   Call mEXP_AVAIL_AMT.Add(sEXP_AVAIL_AMT)
   
   Call mEXP_BUDGET_TYPE.Add(sBUDGET_TYPE)
   Call mEXP_BUDGET_YEAR.Add(sBUDGET_YEAR)
   Call mEXP_EXP_NAME_ABBR.Add(sNameAbbr)
   Call mEXP_FROM_MIS_FLAG.Add(sFromMisFlag)
   Call mEXP_USE_FLAG.Add(sUseFlag)
   Call mEXP_GROUP_ID.Add(sEXP_GROUP_ID)
   Call mEXP_GROUP_NAME.Add(sEXP_GROUP_NAME)

   mDataCount = mDataCount + 1
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Add")
   Err.Raise gErrhandler.LastErrNo, "Add", gErrhandler.LastErrMsg
End Function

Property Get DataCount()
   DataCount = mEXP_ID.count
End Property

Property Get EXP_ID(Index As Integer)
   EXP_ID = mEXP_ID(Index + 1)
End Property

Property Get EXP_CODE(Index As Integer)
   EXP_CODE = mEXP_CODE(Index + 1)
End Property

Property Get EXP_NAME(Index As Integer)
   EXP_NAME = mEXP_NAME(Index + 1)
End Property

Property Get EXP_AVAIL_AMT(Index As Integer)
   EXP_AVAIL_AMT = mEXP_AVAIL_AMT(Index + 1)
End Property

Property Get EXP_BUDGET_TYPE(Index As Integer)
   EXP_BUDGET_TYPE = mEXP_BUDGET_TYPE(Index + 1)
End Property

Property Get EXP_BUDGET_YEAR(Index As Integer)
   EXP_BUDGET_YEAR = mEXP_BUDGET_YEAR(Index + 1)
End Property

Property Get EXP_NAME_ABBR(Index As Integer)
   EXP_NAME_ABBR = mEXP_EXP_NAME_ABBR(Index + 1)
End Property

Property Get EXP_FROM_MIS_FLAG(Index As Integer)
   EXP_FROM_MIS_FLAG = mEXP_FROM_MIS_FLAG(Index + 1)
End Property

Property Get EXP_USE_FLAG(Index As Integer)
   EXP_USE_FLAG = mEXP_USE_FLAG(Index + 1)
End Property

Property Get EXP_GROUP_ID(Index As Integer)
   EXP_GROUP_ID = mEXP_GROUP_ID(Index + 1)
End Property

Property Get EXP_GROUP_NAME(Index As Integer)
   EXP_GROUP_NAME = mEXP_GROUP_NAME(Index + 1)
End Property


