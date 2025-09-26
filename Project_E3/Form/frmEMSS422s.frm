VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS422s 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ค้นหาใบสั่งงานซ่อม"
   ClientHeight    =   4935
   ClientLeft      =   3285
   ClientTop       =   3750
   ClientWidth     =   8370
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4935
   ScaleWidth      =   8370
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdClose 
      Caption         =   "ปิด"
      Height          =   300
      Left            =   7110
      TabIndex        =   12
      Top             =   4560
      Width           =   1100
   End
   Begin VB.CommandButton cmdSelect 
      Caption         =   "เลือก"
      Height          =   300
      Left            =   120
      TabIndex        =   11
      Top             =   4560
      Width           =   1100
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "ค้นหา"
      Height          =   1395
      Left            =   120
      TabIndex        =   13
      Top             =   120
      Width           =   8055
      Begin VB.CommandButton cmdMachineID 
         Caption         =   "..."
         Height          =   300
         Left            =   3420
         TabIndex        =   1
         TabStop         =   0   'False
         Top             =   240
         Width           =   300
      End
      Begin VB.CommandButton cmdEnd_date 
         Height          =   300
         Left            =   5760
         Style           =   1  'Graphical
         TabIndex        =   7
         TabStop         =   0   'False
         Top             =   960
         Width           =   300
      End
      Begin VB.CommandButton cmdStart_date 
         Height          =   300
         Left            =   3060
         Style           =   1  'Graphical
         TabIndex        =   5
         TabStop         =   0   'False
         Top             =   960
         Width           =   300
      End
      Begin VB.CommandButton cmdClear 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   300
         Left            =   6780
         TabIndex        =   9
         Top             =   600
         Width           =   1100
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   300
         Left            =   6780
         TabIndex        =   8
         Top             =   240
         Width           =   1100
      End
      Begin EMS.SmartTextBox txtRepair_order_doc_no 
         Height          =   315
         Left            =   4440
         TabIndex        =   3
         Top             =   600
         Width           =   1635
         _ExtentX        =   2884
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   0
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
         Id              =   ""
         ForeColor       =   -2147483630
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
      Begin MSMask.MaskEdBox mskStart_date 
         Height          =   300
         Left            =   1740
         TabIndex        =   4
         Top             =   960
         Width           =   1275
         _ExtentX        =   2249
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskEnd_date 
         Height          =   300
         Left            =   4440
         TabIndex        =   6
         Top             =   960
         Width           =   1275
         _ExtentX        =   2249
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskMachineID 
         Height          =   300
         Left            =   1740
         TabIndex        =   0
         Top             =   240
         Width           =   1635
         _ExtentX        =   2884
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   18
         Mask            =   "##-#####-####-##-#"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtRepair_req_doc_no 
         Height          =   315
         Left            =   1740
         TabIndex        =   2
         Top             =   600
         Width           =   1635
         _ExtentX        =   2884
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   0
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
         Id              =   ""
         ForeColor       =   -2147483630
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
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "เลขที่ พ.6-01"
         Height          =   255
         Left            =   720
         TabIndex        =   18
         Top             =   600
         Width           =   975
      End
      Begin VB.Label lblMachineID 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "หมายเลขเครื่องจักรกล"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   0
         TabIndex        =   17
         Top             =   240
         Width           =   1695
      End
      Begin VB.Label lblDate 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         Height          =   255
         Index           =   1
         Left            =   4140
         TabIndex        =   16
         Top             =   960
         Width           =   255
      End
      Begin VB.Label lblDate 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่เริ่มงาน"
         Height          =   255
         Index           =   0
         Left            =   360
         TabIndex        =   15
         Top             =   960
         Width           =   1335
      End
      Begin VB.Label lblP608ID 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "เลขที่ พ.4-05"
         Height          =   255
         Left            =   3420
         TabIndex        =   14
         Top             =   600
         Width           =   975
      End
   End
   Begin GridEX20.GridEX grdData 
      Height          =   2895
      Left            =   120
      TabIndex        =   10
      Top             =   1560
      Width           =   8055
      _ExtentX        =   14208
      _ExtentY        =   5106
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      MethodHoldFields=   -1  'True
      AllowColumnDrag =   0   'False
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   9
      Column(1)       =   "frmEMSS422s.frx":0000
      Column(2)       =   "frmEMSS422s.frx":014C
      Column(3)       =   "frmEMSS422s.frx":0254
      Column(4)       =   "frmEMSS422s.frx":0368
      Column(5)       =   "frmEMSS422s.frx":0490
      Column(6)       =   "frmEMSS422s.frx":05BC
      Column(7)       =   "frmEMSS422s.frx":06BC
      Column(8)       =   "frmEMSS422s.frx":0794
      Column(9)       =   "frmEMSS422s.frx":086C
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS422s.frx":094C
      FormatStyle(2)  =   "frmEMSS422s.frx":0AA8
      FormatStyle(3)  =   "frmEMSS422s.frx":0B58
      FormatStyle(4)  =   "frmEMSS422s.frx":0C0C
      FormatStyle(5)  =   "frmEMSS422s.frx":0CE4
      FormatStyle(6)  =   "frmEMSS422s.frx":0D9C
      ImageCount      =   0
      PrinterProperties=   "frmEMSS422s.frx":0E7C
   End
End
Attribute VB_Name = "frmEMSS422s"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME = "frmEMSS422s"
Private mLock As New clsLockUI
Private Const TITLE_NAME = "ค้นหาใบสั่งงานซ่อม"
Private Const SCREEN_ID = "EMSS422s"

Private Const CONST_COL_COUNT = 22
Private Const CONST_REPAIR_REQ_DOC_DATE = 0
Private Const CONST_REPAIR_REQ_DOC_NO = 1
Private Const CONST_DOH_NO = 2
Private Const CONST_REPAIR_ORDER_DOC_NO = 3
Private Const CONST_REPAIR_ORDER_DOC_STATUS = 4
Private Const CONST_REPAIR_ORDER_START_DATE = 5
Private Const CONST_CREATE_USER = 6
Private Const CONST_CREATE_DATETIME = 7
Private Const CONST_UPDATE_USER = 8
Private Const CONST_UPDATE_DATETIME = 9
Private Const CONST_REPAIR_REQ_ID = 10
Private Const CONST_ORG_ID = 11
Private Const CONST_REPAIR_ORDER_ID = 12
Private Const CONST_DOH_ID = 13
Private Const CONST_EQUIP_NAME = 14
Private Const CONST_EQ_MAKE_CODE = 15
Private Const CONST_EQ_MAKE_NAME = 16
Private Const CONST_EQ_MODEL_CODE = 17
Private Const CONST_EQ_MODEL_NAME = 18
Private Const CONST_SP_ID = 19
Private Const CONST_SP_DESC = 20
Private Const CONST_FLAG_DOC_STATUS = 21

Private Const CONST_STATUS = "ปิด"

Private mCArray As CGrdArray
Private mCGridEx As CGridEX

Private mREPAIR_ORDER_ID As String
Private mDOH_NO As String
Private mREPAIR_ORDER_DOC_NO As String
Private mEQ_MAKE_NAME As String
Private mEQ_MODEL_NAME As String
Private mSP_ID As String
Private mREPAIR_REQ_DOC_NO As String
Private mDOH_ID As String
Private mDocSTATUS As String
Private mSelect As Boolean

Public Property Get REPAIR_ORDER_ID() As String
On Error GoTo ErrHandle

   REPAIR_ORDER_ID = mREPAIR_ORDER_ID

BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_REPAIR_ORDER_ID")
   err.Raise gErrhandler.LastErrNo, "PropGet_REPAIR_ORDER_ID", gErrhandler.LastErrMsg
End Property

Public Property Get DOH_ID() As String
On Error GoTo ErrHandle

   DOH_ID = mDOH_ID

BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_DOH_ID")
   err.Raise gErrhandler.LastErrNo, "PropGet_DOH_ID", gErrhandler.LastErrMsg
End Property

Public Property Get DOH_NO() As String
On Error GoTo ErrHandle

   DOH_NO = mDOH_NO

BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_DOH_NO")
   err.Raise gErrhandler.LastErrNo, "PropGet_DOH_NO", gErrhandler.LastErrMsg
End Property

Public Property Get REPAIR_ORDER_DOC_NO() As String
On Error GoTo ErrHandle

   REPAIR_ORDER_DOC_NO = mREPAIR_ORDER_DOC_NO

BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_REPAIR_ORDER_DOC_NO")
   err.Raise gErrhandler.LastErrNo, "PropGet_REPAIR_ORDER_DOC_NO", gErrhandler.LastErrMsg
End Property

Public Property Get REPAIR_REQ_DOC_NO() As String
On Error GoTo ErrHandle

   REPAIR_REQ_DOC_NO = mREPAIR_REQ_DOC_NO

BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_REPAIR_REQ_DOC_NO")
   err.Raise gErrhandler.LastErrNo, "PropGet_REPAIR_REQ_DOC_NO", gErrhandler.LastErrMsg
End Property

Public Property Get EQ_Make_Name() As String
On Error GoTo ErrHandle

   EQ_Make_Name = mEQ_MAKE_NAME

BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_EQ_MAKE_NAME")
   err.Raise gErrhandler.LastErrNo, "PropGet_EQ_MAKE_NAME", gErrhandler.LastErrMsg
End Property

Public Property Get EQ_Model_Name() As String
On Error GoTo ErrHandle

   EQ_Model_Name = mEQ_MODEL_NAME

BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_EQ_MODEL_NAME")
   err.Raise gErrhandler.LastErrNo, "PropGet_EQ_MODEL_NAME", gErrhandler.LastErrMsg
End Property

Public Property Get SP_ID() As String
On Error GoTo ErrHandle

   SP_ID = mSP_ID

BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_SP_ID")
   err.Raise gErrhandler.LastErrNo, "PropGet_SP_ID", gErrhandler.LastErrMsg
End Property

Public Property Get docStatus() As String
   docStatus = mDocSTATUS
End Property

Public Property Get Event_Select() As Boolean
On Error GoTo ErrHandle

   Event_Select = mSelect

BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_Event_Select")
   err.Raise gErrhandler.LastErrNo, "PropGet_Event_Select", gErrhandler.LastErrMsg
End Property

Private Sub cmdClear_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClearGrid
   cmdSelect.Enabled = False
   Call ClearField
   Me.Enabled = True
   If mskMachineID.Enabled And mskMachineID.Visible Then
      mskMachineID.SetFocus
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdClear_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ClearGrid()
On Error GoTo ErrHandle

   If mCArray Is Nothing Then
      GoTo BEFORE_EXIT
   End If
   If mCGridEx Is Nothing Then
      GoTo BEFORE_EXIT
   End If
   If mCArray.ItemCount = 0 Then
      GoTo BEFORE_EXIT
   End If
   
   cmdSelect.Enabled = False
   mCArray.Clear
   mCGridEx.Rebind

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Sub

Private Sub cmdClose_Click()
On Error GoTo ErrHandle

   mSelect = False
   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdClose_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEnd_date_Click()
On Error GoTo ErrHandle

   Call ClickCalendar(mskEnd_date)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdEnd_date_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdMachineID_Click()
On Error GoTo ErrHandle

   If Not SelectDOH Then
      GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdMachineID_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function SelectDOH() As Boolean
On Error GoTo ErrHandle

   frmEMSS_301.show vbModal
   If frmEMSS_301.gConfirm Then
      mskMachineID.Text = frmEMSS_301.gDOH_NO
   End If
   Unload frmEMSS_301

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectDOH")
   err.Raise gErrhandler.LastErrNo, "SelectDOH", gErrhandler.LastErrMsg
End Function

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not ValidateData Then
      mCArray.Clear
      mCGridEx.Rebind
      GoTo BEFORE_EXIT:
   End If

   If Not MySearchClick Then
      cmdSelect.Enabled = False
      mCArray.Clear
      mCGridEx.Rebind
      mskMachineID.SetFocus
   Else
      If grdData.ItemCount > 0 Then
         cmdSelect.Enabled = True
         Me.Enabled = True
         If grdData.Enabled And grdData.Visible Then
            grdData.SetFocus
         End If
      Else
         cmdSelect.Enabled = False
      End If
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSearch_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

   Dim obj As control
   Dim enErrorType As Enum_ErrorType

   ValidateData = False

   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         If Len(Trim$(obj.Text)) > 0 Then
            ValidateData = True
         End If
      End If
   Next
   
'   If mskStart_date = gConstMskDate And mskEnd_date <> gConstMskDate Then
'      ValidateData = False
'      MsgBox GetMsg(Missing_Data, "วันที่เริ่มงาน"), vbExclamation, MSG_TITLE_EXCLAMATION
'      Me.Enabled = True
'      If mskStart_date.Enabled And mskStart_date.Visible Then
'         mskStart_date.SetFocus
'      End If
'      GoTo BEFORE_EXIT
'   End If
'
'   If Trim$(mskStart_date.Text) <> gConstMskDate Then
'      If Not Validate_Date(mskStart_date.Text, True, , "วันที่เริ่มงาน", , False) Then
'         ValidateData = False
'         Me.Enabled = True
'         If mskStart_date.Enabled And mskStart_date.Visible Then
'            mskStart_date.SetFocus
'         End If
'         GoTo BEFORE_EXIT
'      Else
'         ValidateData = True
'      End If
'   End If
'
'   If Trim$(mskEnd_date.Text) <> gConstMskDate Then
'      If Not Validate_Date(mskEnd_date.Text, True, , "ถึงวันที่", , False) Then
'         ValidateData = False
'         Me.Enabled = True
'         If mskEnd_date.Enabled And mskEnd_date.Visible Then
'            mskEnd_date.SetFocus
'         End If
'         GoTo BEFORE_EXIT
'      Else
'         ValidateData = True
'      End If
'   End If

   If Not EmsValidate_Date_FromTo_Ex(mskStart_date, mskEnd_date, "วันที่เริ่มงาน (จาก)", "วันที่เริ่มงาน (ถึง)", , , , enErrorType) Then
      mLock.UnlockUI
      Call CtrlSetFocusFromTo(mskStart_date, mskEnd_date, enErrorType)
      GoTo BEFORE_EXIT
   End If
   
   If InStr(mskMachineID.Text, "_") = 0 Then
      ValidateData = True
   ElseIf Not Validate_MskMachine(mskMachineID, False, "หมายเลขเครื่องจักรกล") Then
      ValidateData = False
      Me.Enabled = True
      If mskMachineID.Enabled Then
         mskMachineID.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If ValidateData = False Then
      Call GetResMsg(0, GetMsg(Require_Condition), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      mskMachineID.SetFocus
      GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub cmdSelect_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If mCArray.ItemCount > 0 Then
      If Not FillData Then GoTo BEFORE_EXIT
      mSelect = True
      Me.Hide
   End If
   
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

Private Function FillData() As Boolean
On Error GoTo ErrHandle

   FillData = False

   mREPAIR_ORDER_ID = mCArray.data(grdData.RowIndex(grdData.row), CONST_REPAIR_ORDER_ID)
   mREPAIR_ORDER_DOC_NO = mCArray.data(grdData.RowIndex(grdData.row), CONST_REPAIR_ORDER_DOC_NO)
   mEQ_MAKE_NAME = mCArray.data(grdData.RowIndex(grdData.row), CONST_EQ_MAKE_NAME)
   mEQ_MODEL_NAME = mCArray.data(grdData.RowIndex(grdData.row), CONST_EQ_MODEL_NAME)
   mSP_ID = mCArray.data(grdData.RowIndex(grdData.row), CONST_SP_ID)
   mREPAIR_REQ_DOC_NO = mCArray.data(grdData.RowIndex(grdData.row), CONST_REPAIR_REQ_DOC_NO)
   mDOH_NO = mCArray.data(grdData.RowIndex(grdData.row), CONST_DOH_NO)
   mDOH_ID = mCArray.data(grdData.RowIndex(grdData.row), CONST_DOH_ID)
   mDocSTATUS = mCArray.data(grdData.RowIndex(grdData.row), CONST_FLAG_DOC_STATUS)
   FillData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillData")
   err.Raise gErrhandler.LastErrNo, "FillData", gErrhandler.LastErrMsg
End Function

Private Sub cmdStart_date_Click()
On Error GoTo ErrHandle

   Call ClickCalendar(mskStart_date)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdStart_date_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call InitForm_Style(Me, True, True, True)
   Call CenterForm(Me)
   Set mCGridEx = New CGridEX
   Set mCArray = New CGrdArray
   mSelect = False
   
   Me.Caption = TITLE_NAME & space(1) & "[" & SCREEN_ID & "]"
   Call InitGrid
   Call InitMaskMachine(mskMachineID)
   
   cmdStart_date.Picture = LoadResPicture("CALENDAR", 0)
   cmdEnd_date.Picture = LoadResPicture("CALENDAR", 0)
   cmdSelect.Enabled = False
   Screen.MousePointer = vbDefault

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

Private Sub InitGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ พ.6-01", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ พ.6-01", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขเครื่องจักรกล", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ พ.4-05", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่เริ่มงาน พ.4-05", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้สร้าง", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่สร้าง", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้แก้ไข", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่แก้ไข", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "Id ใบขอซ่อม", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสหน่วยงานผู้ออกเอกสาร", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "Id ใบสั่งงาน", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "Id เครื่องจักรกล", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายละเอียด", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False)

   m_TotalWidth = 15

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 480)

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   Call mCArray.init(CONST_COL_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)
   
   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control
            
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.Text = ""
      End If
   Next
   If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
      mskMachineID.Text = gConstMachineFormat9
   Else ' นอกเงินทุน
      mskMachineID.Text = gConstMachineFormat8
   End If
   mskStart_date.Text = gConstMskDate
   mskEnd_date.Text = gConstMskDate

Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Function MySearchClick() As Boolean
On Error GoTo ErrHandle
   
   Dim i As Long
   Dim lngRowCount As Long
   Dim lngRow As Long
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   Dim pData() As String
   Dim strLike As String
   Dim temp As String
   Dim cls As clsPipeData

   MySearchClick = False
   
   strServiceName = "E4_SrhRepairOrder"
   
   mCArray.Clear
   mCGridEx.Rebind
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.ORG_ID) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDAddVar(gSASc, lngSin, "REPAIR_REQ_DOC_NO", ReplaceStarWithPercent(Trim$(txtRepair_req_doc_no.Text), strLike)) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "REPAIR_REQ_DOC_NO_LIKE", strLike) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "REPAIR_ORDER_DOC_NO", ReplaceStarWithPercent(Trim$(txtRepair_order_doc_no.Text), strLike)) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "REPAIR_ORDER_DOC_NO_LIKE", strLike) Then
      GoTo BEFORE_EXIT
   End If

   If Trim$(mskStart_date.Text) <> gConstMskDate Then
      If Not SASDAddVar(gSASc, lngSin, "START_DATE", DateDMY2YMD(Trim$(mskStart_date.Text))) Then
         GoTo BEFORE_EXIT
      End If
   End If

   If Trim$(mskEnd_date.Text) <> gConstMskDate Then
      If Not SASDAddVar(gSASc, lngSin, "END_DATE", DateDMY2YMD(Trim$(mskEnd_date.Text))) Then
         GoTo BEFORE_EXIT
      End If
   End If

   If InStr(mskMachineID.Text, "_") = 0 Then
      If Not SASDAddVar(gSASc, lngSin, "DOH_NO", Replace$(Trim$(mskMachineID.Text), "-", "")) Then
         GoTo BEFORE_EXIT
      End If
   End If

   If Not CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_List(gSASc, lngSout, lngRetCode, strRetMsg, True) Then
      GoTo BEFORE_EXIT
   End If

   lngRowCount = val(gSASc.SASDGetValue(lngSout, "ROW_COUNT"))
   If lngRowCount <= 0 Then
      GoTo BEFORE_EXIT:
   End If
   
   ReDim pData(CONST_COL_COUNT - 1) As String
   Set cls = New clsPipeData
   
   With cls
   
      If Not .init(gSASc, ColumnPipe, lngRowCount, CONST_COL_COUNT, lngSout) Then
         GoTo BEFORE_EXIT
      End If
      
      Call .SetValue(CONST_REPAIR_REQ_DOC_DATE, "REPAIR_REQ_DOC_DATE")
      Call .SetValue(CONST_REPAIR_REQ_DOC_NO, "REPAIR_REQ_DOC_NO")
      Call .SetValue(CONST_DOH_NO, "DOH_NO")
      Call .SetValue(CONST_REPAIR_ORDER_DOC_NO, "REPAIR_ORDER_DOC_NO")
      Call .SetValue(CONST_REPAIR_ORDER_DOC_STATUS, "REPAIR_ORDER_DOC_NO")
      Call .SetValue(CONST_REPAIR_ORDER_START_DATE, "REPAIR_ORDER_START_DATE")
      Call .SetValue(CONST_CREATE_USER, "CREATE_USER")
      Call .SetValue(CONST_CREATE_DATETIME, "CREATE_DATETIME")
      Call .SetValue(CONST_UPDATE_USER, "UPDATE_USER")
      Call .SetValue(CONST_UPDATE_DATETIME, "UPDATE_DATETIME")
      Call .SetValue(CONST_REPAIR_REQ_ID, "REPAIR_REQ_ID")
      Call .SetValue(CONST_ORG_ID, "ORG_ID")
      Call .SetValue(CONST_REPAIR_ORDER_ID, "REPAIR_ORDER_ID")
      Call .SetValue(CONST_DOH_ID, "DOH_ID")
      Call .SetValue(CONST_EQUIP_NAME, "EQUIP_NAME")
      Call .SetValue(CONST_EQ_MAKE_CODE, "EQ_MAKE_CODE")
      Call .SetValue(CONST_EQ_MAKE_NAME, "EQ_MAKE_NAME")
      Call .SetValue(CONST_EQ_MODEL_CODE, "EQ_MODEL_CODE")
      Call .SetValue(CONST_EQ_MODEL_NAME, "EQ_MODEL_NAME")
      Call .SetValue(CONST_SP_ID, "SP_ID")
      Call .SetValue(CONST_SP_DESC, "SP_DESC")
      Call .SetValue(CONST_FLAG_DOC_STATUS, "REPAIR_ORDER_DOC_STATUS")
   
      For i = 1 To lngRowCount
         pData(CONST_REPAIR_REQ_DOC_DATE) = UserDateToThai(.GetValue(CONST_REPAIR_REQ_DOC_DATE))
         pData(CONST_REPAIR_REQ_DOC_NO) = .GetValue(CONST_REPAIR_REQ_DOC_NO)
         pData(CONST_REPAIR_ORDER_DOC_NO) = .GetValue(CONST_REPAIR_ORDER_DOC_NO)
         pData(CONST_REPAIR_ORDER_START_DATE) = UserDateToThai(.GetValue(CONST_REPAIR_ORDER_START_DATE))
         temp = .GetValue(CONST_DOH_NO)
         pData(CONST_DOH_NO) = IIf(temp <> "", Format_Machine(temp), "")
         pData(CONST_CREATE_USER) = .GetValue(CONST_CREATE_USER)
         pData(CONST_CREATE_DATETIME) = UserDateToThai(.GetValue(CONST_CREATE_DATETIME))
         pData(CONST_UPDATE_USER) = .GetValue(CONST_UPDATE_USER)
         pData(CONST_UPDATE_DATETIME) = UserDateToThai(.GetValue(CONST_UPDATE_DATETIME))
         pData(CONST_REPAIR_REQ_ID) = .GetValue(CONST_REPAIR_REQ_ID)
         pData(CONST_ORG_ID) = .GetValue(CONST_ORG_ID)
         pData(CONST_REPAIR_ORDER_ID) = .GetValue(CONST_REPAIR_ORDER_ID)
         pData(CONST_DOH_ID) = .GetValue(CONST_DOH_ID)
         pData(CONST_EQUIP_NAME) = .GetValue(CONST_EQUIP_NAME)
         pData(CONST_EQ_MAKE_CODE) = .GetValue(CONST_EQ_MAKE_CODE)
         pData(CONST_EQ_MAKE_NAME) = .GetValue(CONST_EQ_MAKE_NAME)
         pData(CONST_EQ_MODEL_CODE) = .GetValue(CONST_EQ_MODEL_CODE)
         pData(CONST_EQ_MODEL_NAME) = .GetValue(CONST_EQ_MODEL_NAME)
         pData(CONST_SP_ID) = .GetValue(CONST_SP_ID)
         pData(CONST_SP_DESC) = .GetValue(CONST_SP_DESC)
         
         temp = .GetValue(CONST_FLAG_DOC_STATUS)
         pData(CONST_FLAG_DOC_STATUS) = temp
         Select Case temp
         Case gReqStatus.Open
            pData(CONST_REPAIR_ORDER_DOC_STATUS) = ""
         Case gReqStatus.Close
            pData(CONST_REPAIR_ORDER_DOC_STATUS) = CONST_STATUS
         End Select
         
         If Not mCArray.Add(pData) Then
            GoTo BEFORE_EXIT
         End If
   
      Next i
   
   End With

   mCGridEx.Rebind

   MySearchClick = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "MySearchClick")
   err.Raise gErrhandler.LastErrNo, "MySearchClick", gErrhandler.LastErrMsg
End Function

Private Sub grdData_DblClick()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If mCArray.ItemCount > 0 Then
      If Not FillData Then GoTo BEFORE_EXIT
      mSelect = True
      Me.Hide
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdData_DblClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle

   If KeyCode = 13 Then
      If mCArray.ItemCount > 0 Then
         If Not FillData Then GoTo BEFORE_EXIT
         mSelect = True
         Me.Hide
      End If
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskEnd_date_Change()
On Error GoTo ErrHandle

   Call ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskEnd_date_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskEnd_date_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskEnd_date)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskEnd_date_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskMachineID_Change()
On Error GoTo ErrHandle

   Call ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskMachineID_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskMachineID_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskMachineID)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskMachineID_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskStart_date_Change()
On Error GoTo ErrHandle

   Call ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskStart_date_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskStart_date_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskStart_date)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskStart_date_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRepair_order_doc_no_Change()
On Error GoTo ErrHandle

   Call ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRepair_order_doc_no_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRepair_order_doc_no_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtRepair_order_doc_no)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRepair_order_doc_no_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRepair_req_doc_no_Change()
On Error GoTo ErrHandle

   Call ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRepair_req_doc_no_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRepair_req_doc_no_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtRepair_req_doc_no)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRepair_req_doc_no_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
