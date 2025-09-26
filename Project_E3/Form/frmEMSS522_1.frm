VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS522_1 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ค้นหาเครื่องจักรกล"
   ClientHeight    =   6345
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   8265
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6345
   ScaleWidth      =   8265
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "ค้นหา"
      Height          =   2445
      Left            =   90
      TabIndex        =   20
      Top             =   90
      Width           =   8085
      Begin VB.CommandButton cmdMachineID 
         Caption         =   "..."
         Height          =   300
         Left            =   4005
         TabIndex        =   2
         TabStop         =   0   'False
         Top             =   570
         Width           =   300
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   300
         Left            =   6780
         TabIndex        =   15
         Top             =   240
         Width           =   1100
      End
      Begin VB.CommandButton cmdClear 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   300
         Left            =   6780
         TabIndex        =   16
         Top             =   600
         Width           =   1100
      End
      Begin VB.CommandButton cmdOrg 
         Caption         =   "..."
         Height          =   300
         Index           =   1
         Left            =   2820
         TabIndex        =   7
         TabStop         =   0   'False
         Top             =   1290
         Width           =   300
      End
      Begin VB.CommandButton cmdOrg 
         Caption         =   "..."
         Height          =   300
         Index           =   0
         Left            =   2820
         TabIndex        =   4
         TabStop         =   0   'False
         Top             =   930
         Width           =   300
      End
      Begin VB.CommandButton cmdEqType 
         Caption         =   "..."
         Height          =   300
         Index           =   1
         Left            =   2820
         TabIndex        =   13
         TabStop         =   0   'False
         Top             =   2040
         Width           =   300
      End
      Begin VB.CommandButton cmdEqType 
         Caption         =   "..."
         Height          =   300
         Index           =   0
         Left            =   2820
         TabIndex        =   10
         TabStop         =   0   'False
         Top             =   1665
         Width           =   300
      End
      Begin EMS.SmartTextBox txtOrgName 
         Height          =   315
         Index           =   1
         Left            =   3150
         TabIndex        =   8
         TabStop         =   0   'False
         Top             =   1290
         Width           =   2595
         _ExtentX        =   4577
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
      Begin EMS.SmartTextBox txtOrgName 
         Height          =   315
         Index           =   0
         Left            =   3150
         TabIndex        =   5
         TabStop         =   0   'False
         Top             =   930
         Width           =   2595
         _ExtentX        =   4577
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
      Begin MSMask.MaskEdBox mskOrgCode 
         Height          =   315
         Index           =   0
         Left            =   2130
         TabIndex        =   3
         Top             =   930
         Width           =   675
         _ExtentX        =   1191
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskOrgCode 
         Height          =   315
         Index           =   1
         Left            =   2130
         TabIndex        =   6
         Top             =   1290
         Width           =   675
         _ExtentX        =   1191
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtEqTypeDesc 
         Height          =   315
         Index           =   0
         Left            =   3150
         TabIndex        =   11
         TabStop         =   0   'False
         Top             =   1665
         Width           =   2595
         _ExtentX        =   4577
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
      Begin EMS.SmartTextBox txtEqType 
         Height          =   315
         Index           =   0
         Left            =   2130
         TabIndex        =   9
         Top             =   1665
         Width           =   660
         _ExtentX        =   1164
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         InputStyle      =   1
         MaxValue        =   0
         MaxLength       =   2
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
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
      Begin EMS.SmartTextBox txtEqType 
         Height          =   315
         Index           =   1
         Left            =   2130
         TabIndex        =   12
         Top             =   2040
         Width           =   660
         _ExtentX        =   1164
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         InputStyle      =   1
         MaxValue        =   0
         MaxLength       =   2
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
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
      Begin EMS.SmartTextBox txtEqTypeDesc 
         Height          =   315
         Index           =   1
         Left            =   3150
         TabIndex        =   14
         TabStop         =   0   'False
         Top             =   2040
         Width           =   2595
         _ExtentX        =   4577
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
      Begin EMS.SmartTextBox txtBudgetYear 
         Height          =   315
         Left            =   2130
         TabIndex        =   0
         Top             =   210
         Width           =   675
         _ExtentX        =   1191
         _ExtentY        =   556
         Alignment       =   2
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         InputStyle      =   1
         MaxValue        =   0
         MaxLength       =   4
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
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
      Begin MSMask.MaskEdBox mskMachineID 
         Height          =   300
         Left            =   2130
         TabIndex        =   1
         Top             =   570
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   18
         Mask            =   "##-#####-####-##-#"
         PromptChar      =   "_"
      End
      Begin VB.Label lblMachineID 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "หมายเลขเครื่องจักรกล"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   480
         TabIndex        =   26
         Top             =   570
         Width           =   1560
      End
      Begin VB.Label lblBudgetYear 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000009&
         BackStyle       =   0  'Transparent
         Caption         =   "ประจำปีงบประมาณ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   750
         TabIndex        =   25
         Top             =   240
         Width           =   1305
      End
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         Height          =   195
         Left            =   1875
         TabIndex        =   24
         Top             =   1290
         Width           =   180
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ศูนย์เครื่องจักรกลที่ซ่อม จาก"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   75
         TabIndex        =   23
         Top             =   930
         Width           =   1980
      End
      Begin VB.Label lblEqType 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ถึง"
         Height          =   195
         Index           =   1
         Left            =   390
         TabIndex        =   22
         Top             =   2115
         Width           =   1665
      End
      Begin VB.Label lblEqType 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "รหัสประเภท เครื่องจักรกล"
         Height          =   480
         Index           =   0
         Left            =   420
         TabIndex        =   21
         Top             =   1620
         Width           =   1635
      End
   End
   Begin VB.CommandButton cmdSelect 
      Caption         =   "เลือก"
      Height          =   300
      Left            =   90
      TabIndex        =   18
      Top             =   5940
      Width           =   1100
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "ปิด"
      Height          =   300
      Left            =   7110
      TabIndex        =   19
      Top             =   5940
      Width           =   1100
   End
   Begin GridEX20.GridEX grdData 
      Height          =   3255
      Left            =   90
      TabIndex        =   17
      Top             =   2610
      Width           =   8085
      _ExtentX        =   14261
      _ExtentY        =   5741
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
      ColumnsCount    =   2
      Column(1)       =   "frmEMSS522_1.frx":0000
      Column(2)       =   "frmEMSS522_1.frx":00C8
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS522_1.frx":016C
      FormatStyle(2)  =   "frmEMSS522_1.frx":02C8
      FormatStyle(3)  =   "frmEMSS522_1.frx":0378
      FormatStyle(4)  =   "frmEMSS522_1.frx":042C
      FormatStyle(5)  =   "frmEMSS522_1.frx":0504
      FormatStyle(6)  =   "frmEMSS522_1.frx":05BC
      ImageCount      =   0
      PrinterProperties=   "frmEMSS522_1.frx":069C
   End
End
Attribute VB_Name = "frmEMSS522_1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mCArray As CgrdArray
Private mCGridEx As CGridEX
Private mBUDGET_YEAR As String
Private mDOH_NO As String
Private mEQ_TYPE_CODE As String
Private mMAKE_MODEL_NAME As String
Private mOWNER_ORG_NAME As String
Private mDOH_ID As String
Private mOWNER_ORG_FULLCODE As String
Private m_Cancel As Boolean
Private Const TITLE_NAME As String = "ค้นหาเครื่องจักรกล"
Private Const MODULE_NAME As String = "frmEMSS522_1"
Private Const SCREEN_ID = "EMSS522_1"

Private Enum COL_GRID
No = 0
DOH_NO
EQ_TYPE_CODE
MAKE_MODEL_NAME
OWNER_ORG_NAME
DOH_ID
OWNER_ORG_FULLCODE
COL_COUNT
End Enum

Private mLock As clsLockUI

Private Sub cmdSelect_Click()
On Error GoTo ErrHandle
   If mCArray.ItemCount <> 0 Then
      mDOH_NO = mCArray.data(grdData.RowIndex(grdData.row), COL_GRID.DOH_NO)
      mEQ_TYPE_CODE = mCArray.data(grdData.RowIndex(grdData.row), COL_GRID.EQ_TYPE_CODE)
      mMAKE_MODEL_NAME = mCArray.data(grdData.RowIndex(grdData.row), COL_GRID.MAKE_MODEL_NAME)
      mOWNER_ORG_NAME = mCArray.data(grdData.RowIndex(grdData.row), COL_GRID.OWNER_ORG_NAME)
      mDOH_ID = mCArray.data(grdData.RowIndex(grdData.row), COL_GRID.DOH_ID)
      mOWNER_ORG_FULLCODE = mCArray.data(grdData.RowIndex(grdData.row), COL_GRID.OWNER_ORG_FULLCODE)
      m_Cancel = False
      Unload Me
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdSelect_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
'###############################################
'##                                          Form Event                                                  ##
'###############################################

Private Sub Form_Load()
On Error GoTo ErrHandle

   Dim i As Integer
   
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call InitForm_Style(Me, True, True, True)
   Call CenterForm(Me)
   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray
   Call InitGrid

   If gCurrBudgetEquipType = gBudgetEquipType.Gov_Code Then
      mskMachineID.Mask = gConstMachineMask8
   ElseIf gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then
      mskMachineID.Mask = gConstMachineMask9
   End If
   
   Me.Caption = TITLE_NAME & space(1) & "[" & SCREEN_ID & "]"
   
   cmdSelect.enabled = False
   Screen.MousePointer = vbDefault
   m_Cancel = True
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

'###############################################
'##                                Command Button Event                                    ##
'###############################################

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Me.Hide
   Unload Me

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAdd_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdClear_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Call ClearField
   Call ClearGrid
   cmdSelect.enabled = False
   Me.enabled = True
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

Private Sub cmdClose_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
m_Cancel = True
   Unload Me
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdClose_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEqType_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ShowPopUpMachineType(txtEqType(Index), txtEqTypeDesc(Index))
   mLock.UnlockUI
   If txtEqType(Index).enabled Then txtEqType(Index).SetFocus

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEqType_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ShowPopUpMachineType(txtTypeCode As SmartTextBox, txtDescType As SmartTextBox)
On Error GoTo ErrHandle

Dim frm As frmEMSS814 'ค้นรหัสประเภท
Set frm = New frmEMSS814
frm.gCase = gConstCaseTYPE_MACHINE
frm.gSCREEN_ID = "EMSS814"
frm.gTITLE_NAME = "ค้นหารหัสประเภทเครื่องจักรกล"
Load frm
If frm.gLoadForm Then
   frm.show vbModal
   If frm.gConfirm Then
      txtTypeCode.Text = frm.gEQ_TYPE_CODE
      txtDescType.Text = frm.gEQ_TYPE_NAME
   End If
End If
Unload frm

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpMachineType")
   err.Raise gErrhandler.LastErrNo, "ShowPopUpMachineType", gErrhandler.LastErrMsg
End Sub

Private Sub cmdOrg_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim frm As frmEMSS815
   Set frm = New frmEMSS815
   
   frm.show vbModal, Me
   
   Unload frm
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrg_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdMachineID_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not SelectDOH Then
      GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdMachineID_Click")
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
   If Not MySearchClick Then
      cmdSelect.enabled = False
      mCArray.Clear
      mCGridEx.Rebind
   Else
      If grdData.ItemCount > 0 Then
         cmdSelect.enabled = True
      Else
         cmdSelect.enabled = False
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

'###############################################
'##                                     Common Event                                               ##
'###############################################

Private Sub grdData_DblClick()
On Error GoTo ErrHandle
   If mCArray.ItemCount <> 0 Then
      mDOH_NO = mCArray.data(grdData.RowIndex(grdData.row), COL_GRID.DOH_NO)
      mEQ_TYPE_CODE = mCArray.data(grdData.RowIndex(grdData.row), COL_GRID.EQ_TYPE_CODE)
      mMAKE_MODEL_NAME = mCArray.data(grdData.RowIndex(grdData.row), COL_GRID.MAKE_MODEL_NAME)
      mOWNER_ORG_NAME = mCArray.data(grdData.RowIndex(grdData.row), COL_GRID.OWNER_ORG_NAME)
      mDOH_ID = mCArray.data(grdData.RowIndex(grdData.row), COL_GRID.DOH_ID)
      mOWNER_ORG_FULLCODE = mCArray.data(grdData.RowIndex(grdData.row), COL_GRID.OWNER_ORG_FULLCODE)
      m_Cancel = False
      Unload Me
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_DblClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle

   If KeyCode <> 13 Then
      GoTo BEFORE_EXIT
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

'###############################################
'##                                         Sub & Function                                            ##
'###############################################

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
   cmdSelect.enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Sub


Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
Dim obj As Control
Dim stemp  As String

'   ValidateData = False
'
'   For Each obj In Me
'      If TypeOf obj Is SmartTextBox Then
'         If Len(Trim$(obj.Text)) > 0 Then
'            ValidateData = True
'         End If
'      End If
'   Next
'
'   If mskDate(0).Text = gConstMskDate And mskDate(1).Text <> gConstMskDate Then
'      ValidateData = False
'      MsgBox GetMsg(Missing_Data, "วันที่ให้บริการจาก"), vbExclamation, MSG_TITLE_EXCLAMATION
'      Me.Enabled = True
'      If mskDate(0).Enabled And mskDate(0).Visible Then
'         mskDate(0).SetFocus
'      End If
'      GoTo BEFORE_EXIT
'   End If
'
'   If Trim$(mskDate(0).Text) <> gConstMskDate Then
'      If Not Validate_Date(mskDate(0).Text) Then
'         ValidateData = False
'         MsgBox GetMsg(Invalid_Data, "วันที่ให้บริการจาก"), vbExclamation, MSG_TITLE_EXCLAMATION
'         Me.Enabled = True
'         If mskDate(0).Enabled And mskDate(0).Visible Then
'            mskDate(0).SetFocus
'         End If
'         GoTo BEFORE_EXIT
'      Else
'         ValidateData = True
'      End If
'   End If
'
'   If Trim$(mskDate(1).Text) <> gConstMskDate Then
'      If Not Validate_Date(mskDate(1).Text) Then
'         ValidateData = False
'         MsgBox GetMsg(Invalid_Data, "ถึงวันที่"), vbExclamation, MSG_TITLE_EXCLAMATION
'         Me.Enabled = True
'         If mskDate(1).Enabled And mskDate(1).Visible Then
'            mskDate(1).SetFocus
'         End If
'         GoTo BEFORE_EXIT
'      Else
'         ValidateData = True
'      End If
'   End If
'
'   If Not CheckDateFromTo(mskDate(0).Text, mskDate(1).Text, "จากวันที่", "ถึงวันที่") Then
'      ValidateData = False
'      Me.Enabled = True
'      If mskDate(0).Enabled Then
'         mskDate(0).SetFocus
'      End If
'      GoTo BEFORE_EXIT
'   End If
'
'   If InStr(mskMachineID.Text, "_") = 0 Then
'      ValidateData = True
'   ElseIf Not Validate_MskMachine(mskMachineID, False, "หมายเลขเครื่องจักรกล") Then
'      ValidateData = False
'      Me.Enabled = True
'      If mskMachineID.Enabled Then
'         mskMachineID.SetFocus
'      End If
'      GoTo BEFORE_EXIT
'   End If
'
'   If ValidateData = False Then
'      MsgBox GetMsg(Require_Condition), vbExclamation, MSG_TITLE_EXCLAMATION
'      mLock.UnlockUI
'      txtF601.SetFocus
'      GoTo BEFORE_EXIT
'   End If
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub InitGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับ", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขเครื่องจักรกล", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสเครื่องจักรกล", 5, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ยี่ห้อ/รุ่น", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ศูนย์เครื่องจักรกลที่ต้นสังกัด", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "DOH_ID", 0, jgexAlignCenter, jgexNoButton, , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ORG_FULLCODE", 0, jgexAlignCenter, jgexNoButton, , False)

   m_TotalWidth = 21

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 480)

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   Call mCArray.init(COL_GRID.COL_COUNT)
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
   Dim obj As Control
            
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.Text = ""
      ElseIf TypeOf obj Is MaskEdBox Then
         obj.Text = ClearMskEd(obj)
      End If
   Next
   grdData.ItemCount = 0

Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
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
   Dim pCode As String
   Dim pMsg As String
   Dim pMsgThai As String
   Dim temp As String
   Dim blnOver As Boolean
   Dim blnEOF As Boolean
   
   Dim out_DOH_ID As String
   Dim out_doh_no As String
   Dim out_EQ_TYPE_CODE As String
   Dim out_MAKE_MODEL_NAME As String
   Dim out_OWNER_ORG_FULLCODE As String
   Dim out_OWNER_ORG_NAME As String

   Dim lng_DOH_ID As Long
   Dim lng_DOH_NO As Long
   Dim lng_EQ_TYPE_CODE As Long
   Dim lng_MAKE_MODEL_NAME As Long
   Dim lng_OWNER_ORG_FULLCODE As Long
   Dim lng_OWNER_ORG_NAME As Long

   MySearchClick = False
   strServiceName = "E5_SrhForOverhaul"
   mCArray.Clear
   lngSin = gSASc.SASDAlloc
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Year(txtBudgetYear, True) Then
      mLock.UnlockUI
      txtBudgetYear.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_YEAR", txtBudgetYear.Text) Then
      GoTo BEFORE_EXIT
   End If
   mBUDGET_YEAR = Trim(txtBudgetYear.Text)
   
   If mskMachineID.Text <> gConstMachineFormat9 And mskMachineID.Text <> gConstMachineFormat8 Then
      If Not SASDAddVar(gSASc, lngSin, "DOH_NO", Replace(mskMachineID.Text, "-", "")) Then
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not Global_Validate_OrgCode_FromTo(mskOrgCode(0), mskOrgCode(1), txtOrgName(0), txtOrgName(1), False) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "ORG_FULLCODE_FROM", SmartIIf(mskOrgCode(0).Text = gConstOrgFormat, "", Format_Org(mskOrgCode(0).Text, False))) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "ORG_FULLCODE_TO", SmartIIf(mskOrgCode(1).Text = gConstOrgFormat, "", Format_Org(mskOrgCode(1).Text, False))) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not Global_Validate_EQ_Type_Code_FromTo(txtEqType(0), txtEqType(1), txtEqTypeDesc(0), txtEqTypeDesc(1), False) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "EQ_TYPE_CODE_FROM", txtEqType(0).Text) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "EQ_TYPE_CODE_TO", txtEqType(1).Text) Then
      GoTo BEFORE_EXIT
   End If

   If Not CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_Get(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If

    lng_DOH_ID = 1
    lng_DOH_NO = 1
    lng_EQ_TYPE_CODE = 1
    lng_MAKE_MODEL_NAME = 1
    lng_OWNER_ORG_FULLCODE = 1
    lng_OWNER_ORG_NAME = 1
    
   out_DOH_ID = SASDGetValue(gSASc, lngSout, "DOH_ID")
   out_doh_no = SASDGetValue(gSASc, lngSout, "DOH_NO")
   out_EQ_TYPE_CODE = SASDGetValue(gSASc, lngSout, "EQ_TYPE_CODE")
   out_MAKE_MODEL_NAME = SASDGetValue(gSASc, lngSout, "MAKE_MODEL_NAME")
   out_OWNER_ORG_FULLCODE = SASDGetValue(gSASc, lngSout, "OWNER_ORG_FULLCODE")
   out_OWNER_ORG_NAME = SASDGetValue(gSASc, lngSout, "OWNER_ORG_NAME")

   lngRecordCount = val(gSASc.SASDGetValue(lngSout, "ROW_COUNT"))
   ReDim pData(COL_GRID.COL_COUNT - 1) As String
'
   For i = 1 To lngRecordCount
      lngRow = i - 1
      pData(COL_GRID.No) = i
      pData(COL_GRID.DOH_NO) = Trim$(GetParam(out_doh_no, lng_DOH_NO, blnEOF))
      pData(COL_GRID.DOH_ID) = Trim$(GetParam(out_DOH_ID, lng_DOH_ID, blnEOF))
      pData(COL_GRID.EQ_TYPE_CODE) = Trim$(GetParam(out_EQ_TYPE_CODE, lng_EQ_TYPE_CODE, blnEOF))
      pData(COL_GRID.MAKE_MODEL_NAME) = Trim$(GetParam(out_MAKE_MODEL_NAME, lng_MAKE_MODEL_NAME, blnEOF))
      pData(COL_GRID.OWNER_ORG_FULLCODE) = Trim$(GetParam(out_OWNER_ORG_FULLCODE, lng_OWNER_ORG_FULLCODE, blnEOF))
      pData(COL_GRID.OWNER_ORG_NAME) = Trim$(GetParam(out_OWNER_ORG_NAME, lng_OWNER_ORG_NAME, blnEOF))

      If pData(COL_GRID.DOH_NO) <> "" Then
         pData(COL_GRID.DOH_NO) = Format_Machine(pData(COL_GRID.DOH_NO))
      End If
      
      If pData(COL_GRID.OWNER_ORG_NAME) <> "" Then
         pData(COL_GRID.OWNER_ORG_NAME) = Format_OrgAddress(pData(COL_GRID.OWNER_ORG_FULLCODE)) & ":" & pData(COL_GRID.OWNER_ORG_NAME)
      End If
      
      If Not mCArray.Add(pData) Then
         GoTo BEFORE_EXIT
      End If
   Next i
   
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

Private Sub mskOrgCode_Change(Index As Integer)
On Error GoTo ErrHandle
   
   txtOrgName(Index).Text = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode_KeyPress(Index As Integer, KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyAscii <> vbKeyReturn Then
      GoTo BEFORE_EXIT
   End If
   
   Dim OrgCode As String
   Dim OrgSubCode As String
   Dim OrgName As String
   Dim OrgID As String
   
   If Not GetOrg(OrgCode, OrgSubCode, OrgID, OrgName, Format_Org(mskOrgCode(Index).Text, False)) Then
      txtOrgName(Index).Text = ""
      GoTo BEFORE_EXIT
   End If
   
   txtOrgName(Index).Text = OrgName
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEqType_Change(Index As Integer)
On Error GoTo ErrHandle

   txtEqTypeDesc(Index).Text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEqType_Change")
   err.Raise gErrhandler.LastErrNo, "txtEqType_Change", gErrhandler.LastErrMsg
End Sub

Private Sub txtEqType_GotFocus(Index As Integer)
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtEqType(Index))
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEqType_GotFocus")
   err.Raise gErrhandler.LastErrNo, "txtEqType_GotFocus", gErrhandler.LastErrMsg
End Sub
Private Sub txtEqType_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
   On Error GoTo ErrHandle
   Dim sRetEqTypeName As String
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If KeyCode = vbKeyReturn Then
      If Not Validate_Condition_EquipType(Trim$(txtEqType(Index).Text), sRetEqTypeName, False, lblEqType(Index).Caption) Then
         Me.enabled = True
         If txtEqType(Index).enabled Then txtEqType(Index).SetFocus
         GoTo BEFORE_EXIT
      End If
      txtEqTypeDesc(Index).Text = sRetEqTypeName
   End If
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtEqType_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Function Validate_Condition_EquipType(ByVal sEQTypeCode As String, retEQTypeName As String, ByVal isRequire As Boolean, ByVal pCaption As String) As Boolean
On Error GoTo ErrHandle
   Dim lngSin As Long
   Dim lngSout As Long
   Dim lngCode As Long
   Dim strMsg As String
   Dim strServiceName As String

   Validate_Condition_EquipType = False
   
   
   If Len(sEQTypeCode) = 0 Then
      If isRequire Then
         MsgBox GetMsg(Missing_Data, pCaption), vbExclamation, MSG_TITLE_EXCLAMATION
      Else
         Validate_Condition_EquipType = True
      End If
      GoTo BEFORE_EXIT
   End If
   
   
   strServiceName = "E1_GetEquipType"

   lngSin = gSASc.SASDAlloc
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not modUtil.SASDAddVar(gSASc, lngSin, "EQ_TYPE_CODE", sEQTypeCode) Then
      GoTo BEFORE_EXIT
   End If
      
   If Not modUtil.CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   Call SASDGet_Return(gSASc, lngSout, lngCode, strMsg)
   
   If Not SASDShow_Return_Get(gSASc, lngSout, , , True) Then
      GoTo BEFORE_EXIT
   End If
   
   retEQTypeName = SASDGetValue(gSASc, lngSout, "EQ_TYPE_NAME")
   
   Validate_Condition_EquipType = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Condition_EquipType")
   err.Raise gErrhandler.LastErrNo, "Validate_Condition_EquipType", gErrhandler.LastErrMsg
End Function

Public Property Get gDOH_NO() As String
   gDOH_NO = mDOH_NO
End Property
Public Property Get gEQ_TYPE_CODE() As String
   gEQ_TYPE_CODE = mEQ_TYPE_CODE
End Property
Public Property Get gMAKE_MODEL_NAME() As String
   gMAKE_MODEL_NAME = mMAKE_MODEL_NAME
End Property
Public Property Get gOWNER_ORG_NAME() As String
   gOWNER_ORG_NAME = mOWNER_ORG_NAME
End Property
Public Property Get gDOH_ID() As String
   gDOH_ID = mDOH_ID
End Property
Public Property Get gCancel() As Boolean
   gCancel = m_Cancel
End Property
Public Property Get gOWNER_ORG_FULLCODE() As String
   gOWNER_ORG_FULLCODE = mOWNER_ORG_FULLCODE
End Property
Public Property Get gBUDGET_YEAR() As String
   gBUDGET_YEAR = mBUDGET_YEAR
End Property
