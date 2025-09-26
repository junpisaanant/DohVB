VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS423s 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ค้นหาใบจ้างบริการ"
   ClientHeight    =   5415
   ClientLeft      =   3480
   ClientTop       =   3765
   ClientWidth     =   8310
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5415
   ScaleWidth      =   8310
   Begin VB.CommandButton cmdClose 
      Caption         =   "ปิด"
      Height          =   300
      Left            =   7140
      TabIndex        =   15
      Top             =   4980
      Width           =   1100
   End
   Begin VB.CommandButton cmdSelect 
      Caption         =   "เลือก"
      Height          =   300
      Left            =   120
      TabIndex        =   14
      Top             =   4980
      Width           =   1100
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "ค้นหา"
      Height          =   1755
      Left            =   120
      TabIndex        =   16
      Top             =   120
      Width           =   8055
      Begin VB.OptionButton optRepair 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ซ่อมบำรุง"
         Height          =   255
         Left            =   1350
         TabIndex        =   8
         Top             =   1320
         Value           =   -1  'True
         Width           =   1395
      End
      Begin VB.OptionButton optLubricate 
         BackColor       =   &H00FFFFFF&
         Caption         =   "บริการหล่อลื่น"
         Height          =   255
         Left            =   1350
         TabIndex        =   7
         Top             =   960
         Width           =   1335
      End
      Begin VB.CommandButton cmdMachineID 
         Caption         =   "..."
         Height          =   300
         Left            =   6360
         TabIndex        =   2
         TabStop         =   0   'False
         Top             =   240
         Width           =   300
      End
      Begin VB.CommandButton cmdDate_To 
         Height          =   300
         Left            =   6000
         Style           =   1  'Graphical
         TabIndex        =   6
         TabStop         =   0   'False
         Top             =   570
         Width           =   300
      End
      Begin VB.CommandButton cmdDate_From 
         Height          =   300
         Left            =   2670
         Style           =   1  'Graphical
         TabIndex        =   4
         TabStop         =   0   'False
         Top             =   570
         Width           =   300
      End
      Begin VB.CommandButton cmdClear 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   300
         Left            =   6780
         TabIndex        =   12
         Top             =   600
         Width           =   1100
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   300
         Left            =   6780
         TabIndex        =   11
         Top             =   240
         Width           =   1100
      End
      Begin EMS.SmartTextBox txtEA2 
         Height          =   315
         Left            =   1350
         TabIndex        =   0
         Top             =   210
         Width           =   1635
         _ExtentX        =   2884
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   16777215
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
      Begin MSMask.MaskEdBox mskDate_From 
         Height          =   300
         Left            =   1350
         TabIndex        =   3
         Top             =   570
         Width           =   1275
         _ExtentX        =   2249
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDate_To 
         Height          =   300
         Left            =   4680
         TabIndex        =   5
         Top             =   570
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
         Left            =   4680
         TabIndex        =   1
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
      Begin EMS.SmartTextBox txtP405 
         Height          =   315
         Left            =   4680
         TabIndex        =   10
         Top             =   1290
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
      Begin EMS.SmartTextBox txtP601 
         Height          =   315
         Left            =   4680
         TabIndex        =   9
         Top             =   930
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
      Begin VB.Label lblP405 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "เลขที่ พ.4-05"
         Height          =   255
         Left            =   3660
         TabIndex        =   22
         Top             =   1290
         Width           =   975
      End
      Begin VB.Label lblP601 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "เลขที่ พ.6-01"
         Height          =   255
         Left            =   3660
         TabIndex        =   21
         Top             =   930
         Width           =   975
      End
      Begin VB.Label lblMachineID 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "หมายเลขเครื่องจักรกล"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   3075
         TabIndex        =   20
         Top             =   240
         Width           =   1560
      End
      Begin VB.Label lblDate 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         Height          =   255
         Index           =   1
         Left            =   4290
         TabIndex        =   19
         Top             =   630
         Width           =   255
      End
      Begin VB.Label lblDate 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่ให้บริการจาก"
         Height          =   255
         Index           =   0
         Left            =   -60
         TabIndex        =   18
         Top             =   630
         Width           =   1335
      End
      Begin VB.Label lblP608ID 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "เลขที่ EA2"
         Height          =   255
         Left            =   330
         TabIndex        =   17
         Top             =   210
         Width           =   975
      End
   End
   Begin GridEX20.GridEX grdData 
      Height          =   2925
      Left            =   120
      TabIndex        =   13
      Top             =   1950
      Width           =   8085
      _ExtentX        =   14261
      _ExtentY        =   5159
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
      ColumnsCount    =   10
      Column(1)       =   "frmEMSS423s.frx":0000
      Column(2)       =   "frmEMSS423s.frx":014C
      Column(3)       =   "frmEMSS423s.frx":0228
      Column(4)       =   "frmEMSS423s.frx":035C
      Column(5)       =   "frmEMSS423s.frx":0438
      Column(6)       =   "frmEMSS423s.frx":055C
      Column(7)       =   "frmEMSS423s.frx":0634
      Column(8)       =   "frmEMSS423s.frx":0708
      Column(9)       =   "frmEMSS423s.frx":07E0
      Column(10)      =   "frmEMSS423s.frx":08B8
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS423s.frx":0998
      FormatStyle(2)  =   "frmEMSS423s.frx":0AF4
      FormatStyle(3)  =   "frmEMSS423s.frx":0BA4
      FormatStyle(4)  =   "frmEMSS423s.frx":0C58
      FormatStyle(5)  =   "frmEMSS423s.frx":0D30
      FormatStyle(6)  =   "frmEMSS423s.frx":0DE8
      ImageCount      =   0
      PrinterProperties=   "frmEMSS423s.frx":0EC8
   End
End
Attribute VB_Name = "frmEMSS423s"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME = "frmEMSS423s"
Private mLock As New clsLockUI
Private Const TITLE_NAME = "ค้นหาใบจ้างบริการ"
Private Const SCREEN_ID = "EMSS423s"

Private Const CONST_DOC_STATUS_OPEN_NAME = "รอจัดจ้าง"
Private Const CONST_DOC_STATUS_CLOSE_NAME = "ปิด"
Private Const CONST_DOC_STATUS_PROCUMENT_NAME = "จัดจ้าง"

Private Const CONST_DOC_STATUS_OPEN = "O"
Private Const CONST_DOC_STATUS_CLOSE = "C"
Private Const CONST_DOC_STATUS_PROCUMENT = "P"

Private Const CONST_FLAG_LUBRICATE = "L"
Private Const CONST_FLAG_REPAIR = "R"

Private Const CONST_FLAG_LUBRICATE_NAME = "หล่อลื่น"
Private Const CONST_FLAG_REPAIR_NAME = "ซ่อม"

Private Const CONST_COL_COUNT = 21
Private Const CONST_SERVICE_PRIVATE_START_DATE = 0
Private Const CONST_SERVICE_PRIVATE_DOC_NO = 1
Private Const CONST_Doc_Status = 2
Private Const CONST_DOH_NO = 3
Private Const CONST_FLAG_FOR_JOB_DESC = 4
Private Const CONST_REF1_DOC_NO = 5
Private Const CONST_REF1_DOC_DATE = 6
Private Const CONST_REF2_DOC_NO = 7
Private Const CONST_REF2_DOC_DATE = 8
Private Const CONST_CREATE_USER = 9
Private Const CONST_CREATE_DATETIME = 10
Private Const CONST_UPDATE_USER = 11
Private Const CONST_UPDATE_DATETIME = 12
Private Const CONST_ORG_ID = 13
Private Const CONST_DOH_ID = 14
Private Const CONST_EQUIP_NAME = 15
Private Const CONST_SERVICE_PRIVATE_ID = 16
Private Const CONST_REF1_DOC_ID = 17
Private Const CONST_REF2_DOC_ID = 18
Private Const CONST_SERVICE_PRIVATE_DOC_STATUS = 19
Private Const CONST_FLAG_FOR_JOB = 20

Private mCArray As CGrdArray
Private mCGridEx As CGridEX

Private mFLAG_FOR_JOB As String
Private mSelect As Boolean
Private mSERVICE_PRIVATE_ID As String
Private mSERVICE_PRIVATE_DOC_NO As String

Public Property Get SERVICE_PRIVATE_ID() As String
On Error GoTo ErrHandle

   SERVICE_PRIVATE_ID = mSERVICE_PRIVATE_ID

BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_SERVICE_PRIVATE_ID")
   err.Raise gErrhandler.LastErrNo, "PropGet_SERVICE_PRIVATE_ID", gErrhandler.LastErrMsg
End Property

Public Property Get SERVICE_PRIVATE_DOC_NO() As String
On Error GoTo ErrHandle

   SERVICE_PRIVATE_DOC_NO = mSERVICE_PRIVATE_DOC_NO

BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_SERVICE_PRIVATE_DOC_NO")
   err.Raise gErrhandler.LastErrNo, "PropGet_SERVICE_PRIVATE_DOC_NO", gErrhandler.LastErrMsg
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

   Call ClearField
   Call ClearGrid
   cmdSelect.Enabled = False
   Me.Enabled = True
   If txtEA2.Enabled And txtEA2.Visible Then
      txtEA2.SetFocus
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
   
   mCArray.Clear
   mCGridEx.Rebind
   cmdSelect.Enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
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
   mskDate_From.Text = gConstMskDate
   mskDate_To.Text = gConstMskDate

Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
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

Private Sub cmdDate_from_Click()
On Error GoTo ErrHandle

   Call ClickCalendar(mskDate_From)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDate_From_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDate_to_Click()
On Error GoTo ErrHandle

   Call ClickCalendar(mskDate_To)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDate_To_Click")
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
      txtEA2.SetFocus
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
   
'   If mskDate_From.Text = gConstMskDate And mskDate_To.Text <> gConstMskDate Then
'      ValidateData = False
'      MsgBox GetMsg(Missing_Data, "วันที่เริ่มงาน"), vbExclamation, MSG_TITLE_EXCLAMATION
'      Me.Enabled = True
'      If mskDate_From.Enabled And mskDate_From.Visible Then
'         mskDate_From.SetFocus
'      End If
'      GoTo BEFORE_EXIT
'   End If
'
'   If Trim$(mskDate_From.Text) <> gConstMskDate Then
'      If Not Validate_Date(mskDate_From.Text, True, , "วันที่เริ่มงาน", , False) Then
'         ValidateData = False
'         Me.Enabled = True
'         If mskDate_From.Enabled And mskDate_From.Visible Then
'            mskDate_From.SetFocus
'         End If
'         GoTo BEFORE_EXIT
'      Else
'         ValidateData = True
'      End If
'   End If
'
'   If Trim$(mskDate_To.Text) <> gConstMskDate Then
'      If Not Validate_Date(mskDate_To.Text, True, , "ถึงวันที่", , False) Then
'         ValidateData = False
'         Me.Enabled = True
'         If mskDate_To.Enabled And mskDate_To.Visible Then
'            mskDate_To.SetFocus
'         End If
'         GoTo BEFORE_EXIT
'      Else
'         ValidateData = True
'      End If
'   End If

   If Not EmsValidate_Date_FromTo_Ex(mskDate_From, mskDate_To, "วันที่ให้บริการ (จาก)", "วันที่ให้บริการ (ถึง)", , , , enErrorType) Then
      mLock.UnlockUI
      Call CtrlSetFocusFromTo(mskDate_From, mskDate_To, enErrorType)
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
   
   If SystemCode = CONST_SYSTEM_CODE_E3 And mCArray(grdData.row, CONST_FLAG_FOR_JOB) <> CONST_SYSTEM_CODE_E3 Then
      MsgBox GetMsg(Invalid_Data, "ขอบเขตงาน", " เลือกได้เฉพาะงานบริการหล่อลื่น เท่านั้น"), vbExclamation, MSG_TITLE_EXCLAMATION
      GoTo BEFORE_EXIT
   ElseIf SystemCode = CONST_SYSTEM_CODE_E4 And mCArray(grdData.row, CONST_FLAG_FOR_JOB) <> CONST_SYSTEM_CODE_E4 Then
      MsgBox GetMsg(Invalid_Data, "ขอบเขตงาน", " เลือกได้เฉพาะงานซ่อมบำรุง เท่านั้น"), vbExclamation, MSG_TITLE_EXCLAMATION
      GoTo BEFORE_EXIT
   End If
   
   mSERVICE_PRIVATE_ID = mCArray.data(grdData.RowIndex(grdData.row), CONST_SERVICE_PRIVATE_ID)
   mSERVICE_PRIVATE_DOC_NO = mCArray.data(grdData.RowIndex(grdData.row), CONST_SERVICE_PRIVATE_DOC_NO)

   FillData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillData")
   err.Raise gErrhandler.LastErrNo, "FillData", gErrhandler.LastErrMsg
End Function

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
   
   If gFlagForJob = FLAG_FOR_JOB_LUBRICATE_FLAG Then
      optLubricate.value = True
      Call SelectLubricate
   ElseIf gFlagForJob = FLAG_FOR_JOB_REPAIR_FLAG Then
      optRepair.value = True
      Call SelectRepair
   End If
   
   cmdDate_From.Picture = LoadResPicture("CALENDAR", 0)
   cmdDate_To.Picture = LoadResPicture("CALENDAR", 0)
   cmdSelect.Enabled = False
   Screen.MousePointer = vbDefault
   
   optLubricate.BackColor = &HFFFFFF
   optRepair.BackColor = &HFFFFFF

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

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ EA2", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ EA2", 1, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขเครื่องจักรกล", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "งาน", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ พ.6-01 / พ.6-08", 1, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ พ.6-01 / พ.6-08", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ พ.4-05", 1, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ พ.4-05 / ตารางบริการ", 1, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้สร้าง", 1, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่สร้าง", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้แก้ไข", 1, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่แก้ไข", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "FLAG_FOR_JOB", 0, jgexAlignLeft, , , False)
   
   m_TotalWidth = 5

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 480)

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   Call mCArray.init(CONST_COL_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , True)

   mCGridEx.AutoSortColumn = True
   mCGridEx.NotColumnResize = True
   grdData.ColumnAutoResize = False
   grdData.AllowEdit = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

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
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyCode <> 13 Then
      GoTo BEFORE_EXIT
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
   Call gErrhandler.LogError(MODULE_NAME, "grdData_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_from_Change()
On Error GoTo ErrHandle

   Call ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_From_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_to_Change()
On Error GoTo ErrHandle

   Call ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_To_Change")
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

Private Sub optLubricate_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClearGrid
   Call SelectLubricate

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "optLubricate_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub optRepair_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call ClearGrid
   Call SelectRepair

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "optRepair_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SelectRepair()
On Error GoTo ErrHandle

   mFLAG_FOR_JOB = CONST_FLAG_REPAIR
   lblP601.Caption = "เลขที่ พ.6-01"
   lblP405.Visible = True
   txtP405.Visible = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectRepair")
   err.Raise gErrhandler.LastErrNo, "SelectRepair", gErrhandler.LastErrMsg
End Sub

Private Sub SelectLubricate()
On Error GoTo ErrHandle

   mFLAG_FOR_JOB = CONST_FLAG_LUBRICATE
   lblP601.Caption = "เลขที่ พ.6-08"
   lblP405.Visible = False
   txtP405.Visible = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectLubricate")
   err.Raise gErrhandler.LastErrNo, "SelectLubricate", gErrhandler.LastErrMsg
End Sub


Private Function MySearchClick() As Boolean
On Error GoTo ErrHandle
   
   Dim i As Long
   Dim lngRecordCount As Long
   Dim lngRow As Long
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   Dim pData() As String
   Dim strLike As String
   
   Dim cls As clsPipeData

   MySearchClick = False
   
   strServiceName = "E4_SrhServicePrivate"
   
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
   
   If Not SASDAddVar(gSASc, lngSin, "SERVICE_PRIVATE_DOC_NO", ReplaceStarWithPercent(Trim$(txtEA2.Text), strLike)) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "SERVICE_PRIVATE_DOC_NO_LIKE", strLike) Then
      GoTo BEFORE_EXIT
   End If
   
   If optLubricate.value = True Then
      If Len(Trim$(txtP601.Text)) > 0 Then
         If Not SASDAddVar(gSASc, lngSin, "SERVICE_TABLE_DOC_NO", ReplaceStarWithPercent(Trim$(txtP601.Text), strLike)) Then
            GoTo BEFORE_EXIT
         End If
         
         If Not SASDAddVar(gSASc, lngSin, "SERVICE_TABLE_DOC_NO_LIKE", strLike) Then
            GoTo BEFORE_EXIT
         End If
      Else
         If Not SASDAddVar(gSASc, lngSin, "SERVICE_TABLE_DOC_NO", "%") Then
            GoTo BEFORE_EXIT
         End If
         
         If Not SASDAddVar(gSASc, lngSin, "SERVICE_TABLE_DOC_NO_LIKE", "Y") Then
            GoTo BEFORE_EXIT
         End If
      End If
      
      If Not SASDAddVar(gSASc, lngSin, "REPAIR_REQ_DOC_NO", "") Then
         GoTo BEFORE_EXIT
      End If
      
      If Not SASDAddVar(gSASc, lngSin, "REPAIR_REQ_DOC_NO_LIKE", "N") Then
         GoTo BEFORE_EXIT
      End If
      
      If Not SASDAddVar(gSASc, lngSin, "REPAIR_ORDER_DOC_NO", "") Then
         GoTo BEFORE_EXIT
      End If
      
      If Not SASDAddVar(gSASc, lngSin, "REPAIR_ORDER_DOC_NO_LIKE", "N") Then
         GoTo BEFORE_EXIT
      End If
   Else
      If Len(Trim$(txtP601.Text)) > 0 Or Len(Trim$(txtP405.Text)) Then
         If Not SASDAddVar(gSASc, lngSin, "REPAIR_REQ_DOC_NO", ReplaceStarWithPercent(Trim$(txtP601.Text), strLike)) Then
            GoTo BEFORE_EXIT
         End If
         
         If Not SASDAddVar(gSASc, lngSin, "REPAIR_REQ_DOC_NO_LIKE", strLike) Then
            GoTo BEFORE_EXIT
         End If
         
         If Not SASDAddVar(gSASc, lngSin, "REPAIR_ORDER_DOC_NO", ReplaceStarWithPercent(Trim$(txtP405.Text), strLike)) Then
            GoTo BEFORE_EXIT
         End If
         
         If Not SASDAddVar(gSASc, lngSin, "REPAIR_ORDER_DOC_NO_LIKE", strLike) Then
            GoTo BEFORE_EXIT
         End If
      Else
         If Not SASDAddVar(gSASc, lngSin, "REPAIR_REQ_DOC_NO", "%") Then
            GoTo BEFORE_EXIT
         End If
         
         If Not SASDAddVar(gSASc, lngSin, "REPAIR_REQ_DOC_NO_LIKE", "Y") Then
            GoTo BEFORE_EXIT
         End If
         
         If Not SASDAddVar(gSASc, lngSin, "REPAIR_ORDER_DOC_NO", "%") Then
            GoTo BEFORE_EXIT
         End If
         
         If Not SASDAddVar(gSASc, lngSin, "REPAIR_ORDER_DOC_NO_LIKE", "Y") Then
            GoTo BEFORE_EXIT
         End If
      End If
      
      If Not SASDAddVar(gSASc, lngSin, "SERVICE_TABLE_DOC_NO", "") Then
         GoTo BEFORE_EXIT
      End If
      
      If Not SASDAddVar(gSASc, lngSin, "SERVICE_TABLE_DOC_NO_LIKE", "N") Then
         GoTo BEFORE_EXIT
      End If
   End If
   If Trim$(mskDate_From.Text) <> gConstMskDate Then
      If Not SASDAddVar(gSASc, lngSin, "START_DATE", DateDMY2YMD(Trim$(mskDate_From.Text))) Then
         GoTo BEFORE_EXIT
      End If
   End If

   If Trim$(mskDate_To.Text) <> gConstMskDate Then
      If Not SASDAddVar(gSASc, lngSin, "END_DATE", DateDMY2YMD(Trim$(mskDate_To.Text))) Then
         GoTo BEFORE_EXIT
      End If
   End If

   If InStr(mskMachineID.Text, "_") = 0 Then
      If Not SASDAddVar(gSASc, lngSin, "DOH_NO", Replace$(Trim$(mskMachineID.Text), "-", "")) Then
         GoTo BEFORE_EXIT
      End If
   End If

   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_List(gSASc, lngSout, lngRetCode, strRetMsg, True) Then
      GoTo BEFORE_EXIT
   End If

   lngRecordCount = val(gSASc.SASDGetValue(lngSout, "ROW_COUNT"))
   If lngRecordCount <= 0 Then
      GoTo BEFORE_EXIT:
   End If
   
   ReDim pData(CONST_COL_COUNT - 1) As String
   Set cls = New clsPipeData
   
   With cls
      
      If Not .init(gSASc, ColumnPipe, lngRecordCount, CONST_COL_COUNT, lngSout) Then
         GoTo BEFORE_EXIT
      End If
      
      Call .SetValue(CONST_REF1_DOC_DATE, "REF1_DOC_DATE")
      Call .SetValue(CONST_REF2_DOC_DATE, "REF2_DOC_DATE")
      Call .SetValue(CONST_REF1_DOC_NO, "REF1_DOC_NO")
      Call .SetValue(CONST_SERVICE_PRIVATE_DOC_STATUS, "SERVICE_PRIVATE_DOC_STATUS")
      Call .SetValue(CONST_DOH_NO, "DOH_NO")
      Call .SetValue(CONST_REF2_DOC_NO, "REF2_DOC_NO")
      Call .SetValue(CONST_SERVICE_PRIVATE_START_DATE, "SERVICE_PRIVATE_START_DATE")
      Call .SetValue(CONST_CREATE_USER, "CREATE_USER")
      Call .SetValue(CONST_CREATE_DATETIME, "CREATE_DATETIME")
      Call .SetValue(CONST_UPDATE_USER, "UPDATE_USER")
      Call .SetValue(CONST_UPDATE_DATETIME, "UPDATE_DATETIME")
      Call .SetValue(CONST_REF1_DOC_ID, "REF1_DOC_ID")
      Call .SetValue(CONST_ORG_ID, "ORG_ID")
      Call .SetValue(CONST_REF2_DOC_ID, "REF2_DOC_ID")
      Call .SetValue(CONST_DOH_ID, "DOH_ID")
      Call .SetValue(CONST_EQUIP_NAME, "EQUIP_NAME")
      Call .SetValue(CONST_SERVICE_PRIVATE_ID, "SERVICE_PRIVATE_ID")
      Call .SetValue(CONST_SERVICE_PRIVATE_DOC_NO, "SERVICE_PRIVATE_DOC_NO")
      Call .SetValue(CONST_FLAG_FOR_JOB, "FLAG_FOR_JOB")
      
      For i = 1 To lngRecordCount
   
         pData(CONST_REF1_DOC_DATE) = UserDateToThai(.GetValue(CONST_REF1_DOC_DATE))
         pData(CONST_REF2_DOC_DATE) = UserDateToThai(.GetValue(CONST_REF2_DOC_DATE))
         pData(CONST_REF1_DOC_NO) = .GetValue(CONST_REF1_DOC_NO)
         
         pData(CONST_Doc_Status) = GetDocStatusDesc2(.GetValue(CONST_SERVICE_PRIVATE_DOC_STATUS))
         
         pData(CONST_DOH_NO) = Format_Machine(.GetValue(CONST_DOH_NO))
         pData(CONST_REF2_DOC_NO) = .GetValue(CONST_REF2_DOC_NO)
         pData(CONST_SERVICE_PRIVATE_START_DATE) = UserDateToThai(.GetValue(CONST_SERVICE_PRIVATE_START_DATE))
         pData(CONST_CREATE_USER) = .GetValue(CONST_CREATE_USER)
         pData(CONST_CREATE_DATETIME) = UserDateToThai(.GetValue(CONST_CREATE_DATETIME))
         pData(CONST_UPDATE_USER) = .GetValue(CONST_UPDATE_USER)
         pData(CONST_UPDATE_DATETIME) = UserDateToThai(.GetValue(CONST_UPDATE_DATETIME))
         pData(CONST_REF1_DOC_ID) = .GetValue(CONST_REF1_DOC_ID)
         pData(CONST_ORG_ID) = .GetValue(CONST_ORG_ID)
         pData(CONST_REF2_DOC_ID) = .GetValue(CONST_REF2_DOC_ID)
         pData(CONST_DOH_ID) = .GetValue(CONST_DOH_ID)
         pData(CONST_EQUIP_NAME) = .GetValue(CONST_DOH_ID)
         pData(CONST_SERVICE_PRIVATE_ID) = .GetValue(CONST_SERVICE_PRIVATE_ID)
         pData(CONST_SERVICE_PRIVATE_DOC_NO) = .GetValue(CONST_SERVICE_PRIVATE_DOC_NO)
         pData(CONST_FLAG_FOR_JOB) = .GetValue(CONST_FLAG_FOR_JOB)
         Select Case pData(CONST_FLAG_FOR_JOB)
         Case CONST_FLAG_LUBRICATE
            pData(CONST_FLAG_FOR_JOB_DESC) = CONST_FLAG_LUBRICATE_NAME
         Case CONST_FLAG_REPAIR
            pData(CONST_FLAG_FOR_JOB_DESC) = CONST_FLAG_REPAIR_NAME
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

Private Sub txtEA2_Change()
On Error GoTo ErrHandle

   Call ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEA2_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEA2_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtEA2)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEA2_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtP405_Change()
On Error GoTo ErrHandle

   Call ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtP405_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtP405_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtP405)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtP405_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtP601_Change()
On Error GoTo ErrHandle

   Call ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtP601_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtP601_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtP601)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtP601_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function EncodeFlagForJob(Flag As String)

End Function

