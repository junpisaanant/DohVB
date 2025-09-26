VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS508 
   BackColor       =   &H80000014&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Form1"
   ClientHeight    =   6285
   ClientLeft      =   105
   ClientTop       =   675
   ClientWidth     =   7185
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6285
   ScaleWidth      =   7185
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdAct 
      Appearance      =   0  'Flat
      Caption         =   "ตกลง"
      Height          =   360
      Index           =   0
      Left            =   5910
      MaskColor       =   &H80000012&
      TabIndex        =   6
      Top             =   4260
      WhatsThisHelpID =   2
      Width           =   1170
   End
   Begin VB.CommandButton cmdAct 
      Appearance      =   0  'Flat
      Caption         =   "ยกเลิก"
      Height          =   360
      Index           =   1
      Left            =   5910
      MaskColor       =   &H80000012&
      TabIndex        =   5
      Top             =   4695
      WhatsThisHelpID =   2
      Width           =   1170
   End
   Begin VB.CommandButton cmdOrder 
      Caption         =   "เลื่อนไปบนสุด"
      Height          =   360
      Index           =   0
      Left            =   5910
      TabIndex        =   4
      Top             =   480
      Width           =   1185
   End
   Begin VB.CommandButton cmdOrder 
      Caption         =   "เลื่อนขึ้น"
      Height          =   360
      Index           =   1
      Left            =   5910
      TabIndex        =   3
      Top             =   885
      Width           =   1185
   End
   Begin VB.CommandButton cmdOrder 
      Caption         =   "เลื่อนลง"
      Height          =   360
      Index           =   2
      Left            =   5910
      TabIndex        =   2
      Top             =   1290
      Width           =   1185
   End
   Begin VB.CommandButton cmdOrder 
      Caption         =   "เลื่อนไปล่างสุด"
      Height          =   360
      Index           =   3
      Left            =   5910
      TabIndex        =   1
      Top             =   1695
      Width           =   1185
   End
   Begin GridEX20.GridEX grdData 
      Height          =   5685
      Left            =   90
      TabIndex        =   0
      Top             =   480
      Width           =   5685
      _ExtentX        =   10028
      _ExtentY        =   10028
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      PreviewRowLines =   3
      TabKeyBehavior  =   1
      HeaderStyle     =   2
      MethodHoldFields=   -1  'True
      SelectionStyle  =   1
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      ItemCount       =   1
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      FormatStylesCount=   7
      FormatStyle(1)  =   "frmACCS508.frx":0000
      FormatStyle(2)  =   "frmACCS508.frx":015C
      FormatStyle(3)  =   "frmACCS508.frx":020C
      FormatStyle(4)  =   "frmACCS508.frx":02C0
      FormatStyle(5)  =   "frmACCS508.frx":0398
      FormatStyle(6)  =   "frmACCS508.frx":0450
      FormatStyle(7)  =   "frmACCS508.frx":0530
      ImageCount      =   0
      PrinterProperties=   "frmACCS508.frx":0550
   End
   Begin VB.Label lblFcnBudgetDescription 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      Caption         =   "Label1"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Left            =   150
      TabIndex        =   7
      Top             =   90
      Width           =   720
   End
End
Attribute VB_Name = "frmACCS508"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME As String = "frmACCS508"
Private Const SCREEN_ID As String = "ACCS508"
Private Const TITLE_NAME As String = "จัดลำดับรายการ "

Private Enum col
   
   FNC_BUDGET_CODE = 0
   FNC_BUDGET_NAME
   FNC_BUDGET_ID
   ORDER_NO
   TYPE_FLAG
   count
End Enum
Private mLoadCOmplete As Boolean
Private mCancel As Boolean
Private mFncBudgetDescription As String
Private mServiceOption As String
Private mFncBudgetId As String
Private mBudgetYear As String
Private mReportCode As String
Private mCGridEX As CGridEX
Private mCArray As CgrdArray

Public Property Get Load_Colplete() As Boolean
   Load_Colplete = mLoadCOmplete
End Property
Public Property Get Cancel() As Boolean
   Cancel = mCancel
End Property
Public Property Let FNC_BUDGET_DESCRIPTION(val As String)
mFncBudgetDescription = val
End Property
Public Property Let SERVICE_OPTION(val As String)
 mServiceOption = val
End Property
Public Property Let FNC_BG_ID(val As String)
mFncBudgetId = val
End Property
Public Property Let BUDGET_YEAR(val As String)
mBudgetYear = val
End Property
Public Property Let REPORT_CODE(val As String)
mReportCode = val
End Property


Private Sub cmdAct_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If Index = 0 Then
      If Not UpdateOrder Then GoTo BEFORE_EXIT
      mCancel = False
   ElseIf Index = 0 Then
      mCancel = True
   End If
   Me.Hide
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAct_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function UpdateOrder() As Boolean
On Error GoTo ErrHandle

Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim pCode As String
Dim pMsg As String
Dim pMsgDetail As String

UpdateOrder = False

   pSASD = gSaSc.SASDAlloc
    
   If Not AddVar(pSASD) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "A5_UpdOrderFB", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT
 
   If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT


UpdateOrder = True


BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "UpdateOrder")
   Err.Raise gErrhandler.LastErrNo, "UpdateOrder", gErrhandler.LastErrMsg
End Function


Private Function AddVar(pSASD As Long) As Boolean
On Error GoTo ErrHandle
   Dim i As Long
   AddVar = False

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", mServiceOption) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RECORD_COUNT", mCArray.ItemCount) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REPORT_CODE", mReportCode) Then GoTo BEFORE_EXIT
   For i = 0 To mCArray.ItemCount - 1
      If Not SASDAddVar_Array(gSaSc, pSASD, "FNC_BUDGET_ID", mCArray(i + 1, col.FNC_BUDGET_ID), i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "ORDER_NO", i + 1, i) Then GoTo BEFORE_EXIT
   Next i
   
   If Not SASDAddVar(gSaSc, pSASD, "USER_NAME", gUserName) Then GoTo BEFORE_EXIT

   AddVar = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddVar")
   Err.Raise gErrhandler.LastErrNo, "AddVar", gErrhandler.LastErrMsg
End Function

Private Sub cmdOrder_Click(Index As Integer)
On Error GoTo ErrHandle
Dim idx As Long
   If grdData.row <= 0 Then GoTo BEFORE_EXIT
   idx = grdData.RowIndex(grdData.row)
   Select Case Index
      Case 0 'Move First
         If idx > 1 Then
            mCArray.MoveRow 1, idx
            grdData.Refetch True
            grdData.RowSelected(1) = True
         End If
         
      Case 1 'Move Pre
         If idx > 1 Then
            mCArray.MoveRow idx - 1, idx
            grdData.RefreshRowIndex idx - 1
            grdData.RefreshRowIndex idx
            grdData.RowSelected(grdData.row - 1) = True
         End If
      Case 2 'Move Next
         If idx < mCArray.ItemCount Then
            mCArray.MoveRow idx + 1, idx
            grdData.RefreshRowIndex idx
            grdData.RefreshRowIndex idx + 1
            grdData.RowSelected(grdData.row + 1) = True
         End If
         
      Case 3 'Move Last
         If idx < mCArray.ItemCount Then
            mCArray.MoveRow mCArray.ItemCount, idx
            grdData.Refetch True
            grdData.RowSelected(mCArray.ItemCount) = True
         End If
   End Select
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrder_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle

   Set mLock = New clsLockUI
   Call mLock.Init(Me)
   If Not mLock.lockUI Then
      Exit Sub
   End If
   lblFcnBudgetDescription.Caption = mFncBudgetDescription
   mCancel = True
   Me.Caption = TITLE_NAME & "[" & SCREEN_ID & "]"
   mCancel = True

   Call InitForm_Style(Me, blnSetGrid:=True, frmSearch:=False)
   Call initGrid
   Call LoadData

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEX = New CGridEX
Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสรายการ", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อรายการ", 8, jgexAlignLeft)

   m_TotalWidth = 18
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)
   
   Call mCArray.Init(col.count)
      
   Call mCGridEX.InitObject(grdData, mCArray, , False)

   grdData.Columns(col.FNC_BUDGET_CODE + 1).Width = 1215
   grdData.Columns(col.FNC_BUDGET_NAME + 1).Width = 3840



   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub


Private Function LoadData(Optional retCode As Long) As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim pData() As String
Dim cls As clsPipeData
LoadData = False
   mLoadCOmplete = False
  pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   

   If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", mServiceOption) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "FNC_BUDGET_ID", mFncBudgetId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REPORD_CODE", mReportCode) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A5_LstFBForOrder", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   If Not SASDShow_Return_Get(gSaSc, rcode, i, , False) Then
      If i = RET_DATA_NOT_FOUND Then
         Call MsgBox("ไม่สามารถจัดลำดับได้เนื่องจากไม่มีรายการย่อย", vbExclamation, MSG_TITLE_EXCLAMATION)
      End If
      Call CallSASDFree(gSaSc, pSASD, rcode)
      GoTo BEFORE_EXIT
   End If

   Rowcount = val(gSaSc.SASDGetValue(rcode, "ROW_COUNT"))
   
   Set cls = New clsPipeData
   
   
   If Not cls.Init(gSaSc, ColumnPipe, Rowcount, col.count, rcode) Then GoTo BEFORE_EXIT
   Call cls.SetValue(col.FNC_BUDGET_ID, "FNC_BUDGET_ID")
   Call cls.SetValue(col.FNC_BUDGET_CODE, "FNC_BUDGET_CODE")
   Call cls.SetValue(col.FNC_BUDGET_NAME, "FNC_BUDGET_NAME")
   Call cls.SetValue(col.ORDER_NO, "ORDER_NO")
   Call cls.SetValue(col.TYPE_FLAG, "TYPE_FLAG")

   mCArray.Clear

   For i = 0 To Rowcount - 1
      ReDim pData(col.count) As String
      pData(col.FNC_BUDGET_NAME) = cls.GetValue(col.FNC_BUDGET_NAME)
      pData(col.FNC_BUDGET_ID) = cls.GetValue(col.FNC_BUDGET_ID)
      pData(col.FNC_BUDGET_CODE) = cls.GetValue(col.FNC_BUDGET_CODE)
      pData(col.ORDER_NO) = cls.GetValue(col.ORDER_NO)
      pData(col.TYPE_FLAG) = cls.GetValue(col.TYPE_FLAG)
      mCArray.Add pData
   Next i
   mCGridEX.Rebind
   mLoadCOmplete = True
   LoadData = True
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub grdData_BeforeUpdate(ByVal Cancel As GridEX20.JSRetBoolean)

End Sub
