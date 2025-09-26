VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS302_4 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "frmACCS302_4"
   ClientHeight    =   4620
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   9450
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   222
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4620
   ScaleWidth      =   9450
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdSelect 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   60
      TabIndex        =   2
      Top             =   4200
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   8055
      TabIndex        =   1
      Top             =   4170
      Width           =   1335
   End
   Begin GridEX20.GridEX grdData 
      Height          =   4065
      Left            =   60
      TabIndex        =   0
      Top             =   60
      Width           =   9330
      _ExtentX        =   16457
      _ExtentY        =   7170
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      HeaderStyle     =   3
      MethodHoldFields=   -1  'True
      AllowEdit       =   0   'False
      BorderStyle     =   3
      GroupByBoxVisible=   0   'False
      RowHeaders      =   -1  'True
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmACCS302_4.frx":0000
      FormatStyle(2)  =   "frmACCS302_4.frx":015C
      FormatStyle(3)  =   "frmACCS302_4.frx":020C
      FormatStyle(4)  =   "frmACCS302_4.frx":02C0
      FormatStyle(5)  =   "frmACCS302_4.frx":0398
      FormatStyle(6)  =   "frmACCS302_4.frx":0450
      ImageCount      =   0
      PrinterProperties=   "frmACCS302_4.frx":0530
   End
End
Attribute VB_Name = "frmACCS302_4"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmACCS302_4"
Private Const SCREEN_ID = "ACCS302_4"
Private Const TITLE_NAME = "เลือกข้อมูลใบสั่งซื้อ/ใบสั่งจ้าง (พ.1-28)"

Private mCArray As CgrdArray
Private mCGridEX As CGridEX
Private mLock As clsLockUI

Private mVL_ID As String
Private mRefId As String
Private mDocNo As String
Private mDocDate As String
Private mRefType As Integer
Private mPayPeriodNo As String
Private mSelected As Boolean
Private mDebitReqType As String

Private letPayPeriodNo As String

Private Enum COL
   C_DOC_DATE = 0
   C_DOC_NO
   C_REQ_NAME
   C_REQ_AMT
   C_VL_ID
   C_REF_TYPE
   C_REF_ID
   C_PAY_PERIOD_NO
   C_DEBIT_REQ_TYPE
   C_COUNT
End Enum

Public Property Set mGridArrayInput(pValue As CgrdArray)
   Set mCArray = pValue
End Property

Public Property Let P_PAY_PERIOD_NO(pVal As String)
   letPayPeriodNo = pVal
End Property

Public Property Get gDocDate() As String
   gDocDate = mDocDate
End Property

Public Property Get gDocNo() As String
   gDocNo = mDocNo
End Property

Public Property Get gPayPeriodNo() As String
   gPayPeriodNo = mPayPeriodNo
End Property

Public Property Get gRefId() As String
   gRefId = mRefId
End Property

Public Property Get gRefType() As Integer
   gRefType = mRefType
End Property

Public Property Get gSelectCancel() As Boolean
   gSelectCancel = Not mSelected
End Property

Public Property Get gVlId() As String
   gVlId = mVL_ID
End Property

Public Property Get gDebitReqType() As String
   gDebitReqType = mDebitReqType
End Property

Private Sub DoExit()
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set mCArray = Nothing

   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   Err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Sub GetGridData()
On Error GoTo ErrHandle

   If grdData.row <= 0 Then GoTo BEFORE_EXIT
   If mCArray Is Nothing Then GoTo BEFORE_EXIT
   
   mDocNo = mCArray(grdData.row, COL.C_DOC_NO)
   mRefId = mCArray(grdData.row, COL.C_REF_ID)
   mRefType = val(mCArray(grdData.row, COL.C_REF_TYPE))
   mVL_ID = mCArray(grdData.row, COL.C_VL_ID)
   mPayPeriodNo = mCArray(grdData.row, COL.C_PAY_PERIOD_NO)
   mDebitReqType = mCArray(grdData.row, COL.C_DEBIT_REQ_TYPE)
   
   mSelected = True
   Call DoExit

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub initGrid()
On Error GoTo ErrHandle

Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

   Set mCGridEX = New CGridEX
   'Set mCArray = New CgrdArray
   m_TotalWidth = 19

   Call Grid_Init_Default(grdData, False, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ พ.1-28", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้ขาย", 8, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงิน", 3, jgexAlignRight)
   
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)
   Call mCArray.Init(COL.C_COUNT)
   Call mCGridEX.InitObject(grdData, mCArray, , False)
   
   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True
   
   cmdSelect.Enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
Dim iPredefinedPayPeriodNo As Long
   Set mLock = New clsLockUI
   Call mLock.Init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Set mCGridEX = New CGridEX
   
   Call InitForm_Style(Me, True, True)
   Call initGrid
   
   mSelected = False
   
   If Not mCArray Is Nothing Then
      Call mCGridEX.Rebind
      cmdSelect.Enabled = True
   Else
      MsgBox "Coding ไม่ถูกต้อง", vbCritical, MSG_TITLE_CRITICAL
      cmdSelect.Enabled = False
   End If
   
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

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Call DoExit

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call DoExit

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSelect_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call GetGridData
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSelect_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_DblClick()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call GetGridData
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSelect_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

