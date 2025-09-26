VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS530 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ข้อมูลประเภทรายรับ [ACCS530]"
   ClientHeight    =   4545
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   7155
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4545
   ScaleWidth      =   7155
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdSelect 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   120
      TabIndex        =   5
      Top             =   4080
      Width           =   1215
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   5775
      TabIndex        =   4
      Top             =   4080
      Width           =   1215
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   4245
      Left            =   -120
      TabIndex        =   0
      Top             =   -270
      Width           =   7215
      Begin EMS.SmartTextBox txtYear 
         Height          =   315
         Left            =   1410
         TabIndex        =   2
         TabStop         =   0   'False
         Top             =   390
         Width           =   735
         _ExtentX        =   1296
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         MaxValue        =   0
         MaxLength       =   0
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
         Id              =   ""
         FixLength       =   0
         BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin GridEX20.GridEX grdData 
         Height          =   3450
         Left            =   240
         TabIndex        =   3
         Top             =   780
         Width           =   6870
         _ExtentX        =   12118
         _ExtentY        =   6085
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
         FormatStyle(1)  =   "frmACCS530.frx":0000
         FormatStyle(2)  =   "frmACCS530.frx":015C
         FormatStyle(3)  =   "frmACCS530.frx":020C
         FormatStyle(4)  =   "frmACCS530.frx":02C0
         FormatStyle(5)  =   "frmACCS530.frx":0398
         FormatStyle(6)  =   "frmACCS530.frx":0450
         FormatStyle(7)  =   "frmACCS530.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmACCS530.frx":0550
      End
      Begin VB.Label lblYear 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ปีงบประมาณ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   420
         TabIndex        =   1
         Top             =   450
         Width           =   870
      End
   End
End
Attribute VB_Name = "frmACCS530"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmAccountClose_Year_Lookup"
Private Const SCREEN_ID = "AccountClose_Year_Lookup"
Private Const TITLE_NAME = " ข้อมูลการปิดบัญชีสิ้นปี"

Private mCGridEX As CGridEX
Private mCArray As CgrdArray

Private mLock As ClsLockUI

Private m_OPTION_STATUS As Boolean
Private m_CANCEL As Boolean
Private m_BUDGET_YEAR As String
Private m_REVENUE_TYPE_ID As String
Private m_REVENUE_TYPE_CODE As String
Private m_REVENUE_TYPE_NAME As String
Private m_ACC_ID As String

Private Enum COL
   C_REVENUE_TYPE_CODE = 0
   C_REVENUE_TYPE_NAME
   C_REVENUE_TYPE_ID
   C_ACC_ID
   C_COUNT
End Enum

Public Property Let P_OPTION_STATUS(pData As Boolean)
   m_OPTION_STATUS = pData
End Property

Public Property Let P_BUDGET_YEAR(pData As String)
   m_BUDGET_YEAR = pData
End Property

Public Property Get P_SELECT_CANCEL() As Boolean
   P_SELECT_CANCEL = m_CANCEL
End Property

Public Property Get P_REVENUE_TYPE_ID() As String
   P_REVENUE_TYPE_ID = m_REVENUE_TYPE_ID
End Property

Public Property Get P_REVENUE_TYPE_CODE() As String
   P_REVENUE_TYPE_CODE = m_REVENUE_TYPE_CODE
End Property

Public Property Get P_REVENUE_TYPE_NAME() As String
   P_REVENUE_TYPE_NAME = m_REVENUE_TYPE_NAME
End Property

Public Property Get P_ACC_ID() As String
   P_ACC_ID = m_ACC_ID
End Property

Private Sub DoExit()
On Error GoTo ErrHandle

   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Function LoadData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim Rowcount As Long
   Dim pData(COL.C_COUNT) As String
   Dim i As Long
   Dim cls As clsPipeData
   
   Dim sBUDGET_YEAR As String
   
   LoadData = False

   mCArray.Clear
   
   sBUDGET_YEAR = txtYear.Text
         
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sBUDGET_YEAR) Then GoTo BEFORE_EXIT
      
   If Not modUtil.CallService(gSaSc, "A5_LstRevenueTypeLookUp", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   Rowcount = val(SASDGetValue(gSaSc, rcode, ROW_COUNT))
   Set cls = New clsPipeData
  
   Call cls.Init(gSaSc, ColumnPipe, Rowcount, COL.C_COUNT, rcode)

   Call cls.SetValue(COL.C_REVENUE_TYPE_CODE, "REVENUE_TYPE_CODE")
   Call cls.SetValue(COL.C_REVENUE_TYPE_NAME, "REVENUE_TYPE_NAME ")
   Call cls.SetValue(COL.C_REVENUE_TYPE_ID, "REVENUE_TYPE_ID")
   Call cls.SetValue(COL.C_ACC_ID, "ACC_ID")
   
   For i = 0 To Rowcount - 1
      pData(COL.C_REVENUE_TYPE_CODE) = cls.GetValue(COL.C_REVENUE_TYPE_CODE)
      pData(COL.C_REVENUE_TYPE_NAME) = cls.GetValue(COL.C_REVENUE_TYPE_NAME)
      pData(COL.C_REVENUE_TYPE_ID) = cls.GetValue(COL.C_REVENUE_TYPE_ID)
      pData(COL.C_ACC_ID) = cls.GetValue(COL.C_ACC_ID)
     
      mCArray.Add pData
   Next i

   LoadData = True

BEFORE_EXIT:
   mCGridEX.Rebind
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEX = New CGridEX
Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, True, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสประเภทรายรับ", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อประเภทรายรับ", 3, jgexAlignLeft)
   
   m_TotalWidth = 4
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)
   
   Call mCArray.Init(5)
   
   
   Call mCGridEX.InitObject(grdData, mCArray, , False)

   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub cmdSelect_Click()
On Error GoTo ErrHandle

   If Not grdData.row > 0 Then
      GoTo BEFORE_EXIT
   End If
   
   If Not mCArray.ItemCount > 0 Then
      GoTo BEFORE_EXIT
   End If
   
   m_CANCEL = False
   m_REVENUE_TYPE_ID = mCArray(grdData.row, COL.C_REVENUE_TYPE_ID)
   m_REVENUE_TYPE_CODE = mCArray(grdData.row, COL.C_REVENUE_TYPE_CODE)
   m_REVENUE_TYPE_NAME = mCArray(grdData.row, COL.C_REVENUE_TYPE_NAME)
   m_ACC_ID = mCArray(grdData.row, COL.C_ACC_ID)
   Call DoExit
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdSelect_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New ClsLockUI
   Call mLock.Init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Call InitForm_Style(Me, True, True, True)

   m_CANCEL = True
   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray

   Call initGrid
   
   txtYear.Text = m_BUDGET_YEAR
   
   If Not LoadData Then
      cmdSelect.Enabled = False
   Else
      cmdSelect.Enabled = True
   End If

   Call CenterForm(Me)
   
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

Private Sub cmdExit_Click()
On Error GoTo ErrHandle

   m_CANCEL = True
   Call DoExit

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_DblClick()
On Error GoTo ErrHandle

   If Not grdData.row > 0 Then
      GoTo BEFORE_EXIT
   End If
   
   If Not mCArray.ItemCount > 0 Then
      GoTo BEFORE_EXIT
   End If
   
   m_CANCEL = False
   m_REVENUE_TYPE_ID = mCArray(grdData.row, COL.C_REVENUE_TYPE_ID)
   m_REVENUE_TYPE_CODE = mCArray(grdData.row, COL.C_REVENUE_TYPE_CODE)
   m_REVENUE_TYPE_NAME = mCArray(grdData.row, COL.C_REVENUE_TYPE_NAME)
   m_ACC_ID = mCArray(grdData.row, COL.C_ACC_ID)
   Call DoExit
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_DblClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
