VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS154 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Form1"
   ClientHeight    =   6990
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   9195
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6990
   ScaleWidth      =   9195
   StartUpPosition =   1  'CenterOwner
   Begin VB.CheckBox Check1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "ทั้งหมด"
      Height          =   240
      Left            =   420
      TabIndex        =   8
      Top             =   2280
      Width           =   1185
   End
   Begin VB.CommandButton Command3 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   7785
      TabIndex        =   11
      Top             =   6525
      Width           =   1335
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   2130
      Left            =   90
      TabIndex        =   12
      Top             =   90
      Width           =   9015
      Begin VB.CommandButton cmdDohNo 
         Caption         =   "..."
         Height          =   300
         Left            =   3400
         Style           =   1  'Graphical
         TabIndex        =   25
         TabStop         =   0   'False
         Top             =   1715
         Width           =   315
      End
      Begin VB.CommandButton cmdSelectMachineCode 
         Caption         =   "..."
         Height          =   300
         Index           =   1
         Left            =   2925
         Style           =   1  'Graphical
         TabIndex        =   23
         TabStop         =   0   'False
         Top             =   1350
         Width           =   315
      End
      Begin VB.CommandButton cmdSelectMachineCode 
         Caption         =   "..."
         Height          =   300
         Index           =   0
         Left            =   2925
         Style           =   1  'Graphical
         TabIndex        =   21
         TabStop         =   0   'False
         Top             =   990
         Width           =   315
      End
      Begin VB.CommandButton cmdOrgId 
         Caption         =   "..."
         Height          =   300
         Index           =   1
         Left            =   2925
         Style           =   1  'Graphical
         TabIndex        =   16
         TabStop         =   0   'False
         Top             =   630
         Width           =   315
      End
      Begin VB.CommandButton cmdClear 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   330
         Left            =   7560
         TabIndex        =   7
         Top             =   660
         Width           =   1365
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   330
         Left            =   7560
         TabIndex        =   6
         Top             =   270
         Width           =   1365
      End
      Begin VB.CommandButton cmdOrgId 
         Caption         =   "..."
         Height          =   300
         Index           =   0
         Left            =   2920
         Style           =   1  'Graphical
         TabIndex        =   13
         TabStop         =   0   'False
         Top             =   270
         Width           =   315
      End
      Begin EMS.SmartTextBox txtOrgName 
         Height          =   315
         Index           =   0
         Left            =   3300
         TabIndex        =   14
         TabStop         =   0   'False
         Top             =   270
         Width           =   4125
         _ExtentX        =   7276
         _ExtentY        =   556
         BackColor       =   14737632
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         Locked          =   -1  'True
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
      Begin MSMask.MaskEdBox mskOrgid 
         Height          =   300
         Index           =   0
         Left            =   2040
         TabIndex        =   0
         Top             =   270
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtOrgName 
         Height          =   315
         Index           =   1
         Left            =   3300
         TabIndex        =   17
         TabStop         =   0   'False
         Top             =   630
         Width           =   4125
         _ExtentX        =   7276
         _ExtentY        =   556
         BackColor       =   14737632
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         Locked          =   -1  'True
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
      Begin MSMask.MaskEdBox mskOrgid 
         Height          =   300
         Index           =   1
         Left            =   2040
         TabIndex        =   1
         Top             =   630
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtEng_name 
         Height          =   315
         Index           =   0
         Left            =   3300
         TabIndex        =   22
         TabStop         =   0   'False
         Top             =   990
         Width           =   4125
         _ExtentX        =   7276
         _ExtentY        =   556
         BackColor       =   14737632
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         Locked          =   -1  'True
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
      Begin EMS.SmartTextBox txtEng_name 
         Height          =   315
         Index           =   1
         Left            =   3300
         TabIndex        =   24
         TabStop         =   0   'False
         Top             =   1350
         Width           =   4125
         _ExtentX        =   7276
         _ExtentY        =   556
         BackColor       =   14737632
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         Locked          =   -1  'True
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
      Begin MSMask.MaskEdBox MskDoh_id 
         Height          =   300
         Left            =   2040
         TabIndex        =   4
         Top             =   1710
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   12
         Mask            =   "##-####-##-#"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtRunning 
         Height          =   315
         Left            =   5580
         TabIndex        =   5
         Top             =   1710
         Width           =   1875
         _ExtentX        =   3307
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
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
      Begin EMS.SmartTextBox txtEng_id 
         Height          =   315
         Index           =   0
         Left            =   2040
         TabIndex        =   2
         Top             =   990
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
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
      Begin EMS.SmartTextBox txtEng_id 
         Height          =   315
         Index           =   1
         Left            =   2040
         TabIndex        =   3
         Top             =   1350
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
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
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "Running Number"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   2
         Left            =   4320
         TabIndex        =   27
         Top             =   1710
         Width           =   1200
      End
      Begin VB.Label lblEquipNum 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "หมายเลขเครื่องจักรกล"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   435
         TabIndex        =   26
         Top             =   1715
         Width           =   1560
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   255
         Index           =   1
         Left            =   1575
         TabIndex        =   20
         Top             =   1350
         Width           =   435
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "รหัสเครื่องจักรกล"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   120
         TabIndex        =   19
         Top             =   990
         Width           =   1875
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   18
         Top             =   630
         Width           =   1875
      End
      Begin VB.Label lblOrgId 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "ศูนย์เครื่องจักรกลต้นสังกัด"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   120
         TabIndex        =   15
         Top             =   270
         Width           =   1875
      End
   End
   Begin VB.CommandButton cmdChoose 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   90
      TabIndex        =   10
      Top             =   6525
      Width           =   1335
   End
   Begin GridEX20.GridEX grdData 
      Height          =   3945
      Left            =   90
      TabIndex        =   9
      Top             =   2520
      Width           =   9030
      _ExtentX        =   15928
      _ExtentY        =   6959
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      MethodHoldFields=   -1  'True
      GroupByBoxVisible=   0   'False
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      FormatStylesCount=   7
      FormatStyle(1)  =   "frmEMSS154.frx":0000
      FormatStyle(2)  =   "frmEMSS154.frx":015C
      FormatStyle(3)  =   "frmEMSS154.frx":020C
      FormatStyle(4)  =   "frmEMSS154.frx":02C0
      FormatStyle(5)  =   "frmEMSS154.frx":0398
      FormatStyle(6)  =   "frmEMSS154.frx":0450
      FormatStyle(7)  =   "frmEMSS154.frx":0530
      ImageCount      =   0
      PrinterProperties=   "frmEMSS154.frx":0550
   End
End
Attribute VB_Name = "frmEMSS154"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const TITLE_NAME = "ค้นหาเครื่องจักรกลเพื่อตรวจสอบสภาพเครื่องจักรกลระหว่างปี"
Private Const MODULE_NAME = "frmEMSS154"
Private Const SCREEN_ID = "EMSS154"

Private Const CONST_COL_COUNT = 19
Private Const CONST_CHECK_BOX = 0
Private Const CONST_COUNT = 1
Private Const CONST_DOH_NO = 2
Private Const CONST_CHASSIS_NUM = 3
Private Const CONST_ENGINE_CUR_NUM = 4
Private Const CONST_EQ_STATUS_NAME = 5 'สถานะ
Private Const CONST_EQ_STATUS_LOST = 6
Private Const CONST_RENT_LATEST_DATE = 7
Private Const CONST_EQ_IND_NAME = 8 'สภาพ
Private Const CONST_EQ_IND_DATE = 9
Private Const CONST_DOH_ID = 10
Private Const CONST_ENGINE_NUM = 11
Private Const CONST_EQ_STATUS = 12
Private Const CONST_DISPOSAL_DATE = 13
Private Const CONST_OWNER_ORG_ID = 14
Private Const CONST_OWNER_ORG_NAME = 15
Private Const CONST_REMARK = 16
Private Const CONST_EQ_IND_ID = 17 'สภาพ
Private Const CONST_METER = 18

Private BUDGET_EQUIP_TYPE As String
Private mBudgetYear As String

Private mLock As clsLockUI
Private mCArray As CgrdArray
Private mCGridEx As CGridEX
Private iMode As Enum_ScrMode
Private mOrgID(1) As String
Private mCencel As Boolean

Public Property Let BUDGET_YEAR(val As String)
   mBudgetYear = val
End Property

Public Property Get COL_COUNT() As Long
   COL_COUNT = CONST_COL_COUNT
End Property

Public Property Get CHECK_BOX() As Long
   CHECK_BOX = CONST_CHECK_BOX
End Property

Public Property Get CON_COUNT() As Long
 CON_COUNT = CONST_COUNT
End Property
Public Property Get doh_no() As Long
  doh_no = CONST_DOH_NO
End Property
Public Property Get CHASSIS_NUM() As Long
  CHASSIS_NUM = CONST_CHASSIS_NUM
End Property
Public Property Get ENGINE_CUR_NUM() As Long
   ENGINE_CUR_NUM = CONST_ENGINE_CUR_NUM
End Property
Public Property Get EQ_STATUS_NAME() As Long
  EQ_STATUS_NAME = CONST_EQ_STATUS_NAME
End Property
Public Property Get EQ_STATUS_LOST() As Long
  EQ_STATUS_LOST = CONST_EQ_STATUS_LOST
End Property
Public Property Get RENT_LATEST_DATE() As Long
  RENT_LATEST_DATE = CONST_RENT_LATEST_DATE
End Property
Public Property Get EQ_IND_NAME() As Long
  EQ_IND_NAME = CONST_EQ_IND_NAME
End Property
Public Property Get EQ_IND_DATE() As Long
  EQ_IND_DATE = CONST_EQ_IND_DATE
End Property
Public Property Get DOH_ID() As Long
   DOH_ID = CONST_DOH_ID
End Property
Public Property Get ENGINE_NUM() As Long
  ENGINE_NUM = CONST_ENGINE_NUM
End Property
Public Property Get EQ_STATUS() As Long
 EQ_STATUS = CONST_EQ_STATUS
End Property
Public Property Get DISPOSAL_DATE() As Long
  DISPOSAL_DATE = CONST_DISPOSAL_DATE
End Property
Public Property Get OWNER_ORG_ID() As Long
   OWNER_ORG_ID = CONST_OWNER_ORG_ID
End Property
Public Property Get OWNER_ORG_NAME() As Long
  OWNER_ORG_NAME = CONST_OWNER_ORG_NAME
End Property
Public Property Get Remark() As Long
  Remark = CONST_REMARK
End Property
Public Property Get METER() As Long
  METER = CONST_METER
End Property
Public Property Get EQ_IND_ID() As Long
   EQ_IND_ID = CONST_EQ_IND_ID
End Property

Public Property Get MArray() As CgrdArray
   Set MArray = mCArray
End Property

Public Property Get Cencel() As Boolean
   Cencel = mCencel
End Property


Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   iMode = Ready
   ' Call modUtil.SetMode(Me, iMode)
   


BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle

   iMode = edit
   ' Call modUtil.SetMode(Me, iMode)
   
   

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdEdit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle

   Unload Me
   

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Check1_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim i As Long
   Dim tmp As Long
   tmp = grdData.row
   
   For i = 0 To mCArray.ItemCount
      mCArray(i, CONST_CHECK_BOX) = Check1.value
   Next i
   mCGridEx.Rebind

   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Check1_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdChoose_Click()
On Error GoTo ErrHandle

  mCencel = False
   Me.Hide
  
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdChoose_Click")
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

Private Sub cmdDohNo_Click()
On Error GoTo ErrHandle
Dim frm As frmEMSS128
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Screen.MousePointer = vbHourglass
   Set frm = New frmEMSS128
   Load frm
   frm.Show vbModal
   If Not frm.SelectCancel Then
      If Trim$(frm.doh_no) = "" Then
         Unload frm
         GoTo BEFORE_EXIT
      End If
      MskDoh_id.Text = frm.doh_no
   End If
   Unload frm
   Screen.MousePointer = vbDefault
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDohNo_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub cmdOrgId_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim sData As String
   Dim frm As frmEMSS138
   
   Set frm = New frmEMSS138
   frm.gService_Type = gOrgLevel.Department
   frm.gAmphur_Level = gSTATUS_OK
   Load frm
   frm.Show vbModal
   If Not frm.SelectCancel Then
      mOrgID(Index) = frm.gORG_ID
      sData = frm.gORG_CODE & frm.gORG_SUBCODE
      mskOrgid(Index) = Format_Org(sData)
      txtOrgName(Index).Text = frm.gORG_NAME
   End If
   mLock.UnlockUI
   If mskOrgid(Index).enabled Then mskOrgid(Index).SetFocus
   Unload frm

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrgId_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not ValidateData Then
      GoTo BEFORE_EXIT
   End If
   
   If Not LoadData Then GoTo BEFORE_EXIT
   

   cmdChoose.enabled = True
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

Private Sub cmdSelectMachineCode_Click(Index As Integer)
On Error GoTo ErrHandle
 If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim frm As frmEMSS129
   Set frm = New frmEMSS129
   frm.gOPTION_STATUS = True
   Load frm
   If Not frm.LoadFormCancel Then
      frm.Show vbModal
      If Not frm.SelectCancel Then
         txtEng_id(Index).Text = frm.gId
         txtEng_name(Index).Text = frm.gDesc
      End If
   End If
   Unload frm
   mLock.UnlockUI

   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdSelectMachineCode_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Command3_Click()
On Error GoTo ErrHandle

   mCencel = True
   Me.Hide
   
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Command3_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub Command6_Click()

End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If

   'SetName
   Me.Caption = TITLE_NAME & Space(1) & "[" & SCREEN_ID & "]"

   iMode = Initial
   
   BUDGET_EQUIP_TYPE = gCurrBudgetEquipType 'gSelectBudget
   Call modUtil.SetMode(Me, iMode)
   Call modUtil.InitForm_Style(Me, False, False)
   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray
   Call initGrid
   Call ClearField
   
   mskOrgid(0).Text = Format_Org(gUser.ORG_FULLCODE)
   txtOrgName(0).Text = gUser.Org_Name
   mOrgID(0) = gUser.Org_ID
   
   mskOrgid(1).Text = Format_Org(gUser.ORG_FULLCODE)
   txtOrgName(1).Text = gUser.Org_Name
   mOrgID(1) = gUser.Org_ID
   
BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Function ClearField()
   mLock.UnlockUI
   If gUser.Org_Center <> "Y" Then
      mskOrgid(0).Text = Format_Org(gUser.Org_Code & gUser.Org_SubCode)
      mskOrgid(1).Text = Format_Org(gUser.Org_Code & gUser.Org_SubCode)
      txtOrgName(0).Text = gUser.Org_Name: txtOrgName(1).Text = gUser.Org_Name
      mOrgID(0) = gUser.Org_ID: mOrgID(1) = gUser.Org_ID
      mskOrgid(0).enabled = False: mskOrgid(1).enabled = False
      cmdOrgId(0).enabled = False: cmdOrgId(1).enabled = False
      mskOrgid(0).BackColor = &HE0E0E0: mskOrgid(1).BackColor = &HE0E0E0
      txtEng_id(0).TabIndex = 0
   Else
      mskOrgid(0).Text = ClearMskEd(mskOrgid(0))
      mskOrgid(1).Text = ClearMskEd(mskOrgid(1))
      mOrgID(0) = "": mOrgID(1) = ""
      txtOrgName(0).Text = "": txtOrgName(1).Text = ""
   End If
   txtEng_id(0).Text = "": txtEng_id(1).Text = ""
   txtEng_name(0).Text = "": txtEng_name(1).Text = ""
   MskDoh_id.Text = ClearMskEd(MskDoh_id)
   txtRunning.Text = ""
   cmdChoose.enabled = False
End Function
Private Sub initGrid()
On Error GoTo ErrHandle
   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long


   Call modUtil.Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexCheckBox, jgexEditCheckBox, "", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับ", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขเครื่องจักรกล", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขตัวรถ", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขเครื่องยนต์", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สูญไป", 2, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ใช้งานหลังสุด", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สภาพ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ตรวจสภาพ", 3, jgexAlignCenter, jgexButtonEllipsis, 10)
   


   m_TotalWidth = 30

   Call modUtil.CrateGrid(grdData, m_GXColumns, m_TotalWidth, 350)
   Call mCArray.init(CONST_COL_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)


   grdData.Columns(CONST_CHECK_BOX + 1).Width = 285
   grdData.Columns(CONST_COUNT + 1).Width = 540
   grdData.Columns(CONST_DOH_NO + 1).Width = 2340
   grdData.Columns(CONST_CHASSIS_NUM + 1).Width = 1170
   grdData.Columns(CONST_ENGINE_CUR_NUM + 1).Width = 1860
   grdData.Columns(CONST_EQ_STATUS_NAME + 1).Width = 870
   grdData.Columns(CONST_EQ_STATUS_LOST + 1).Width = 1365
   grdData.Columns(CONST_RENT_LATEST_DATE + 1).Width = 1200
   grdData.Columns(CONST_EQ_IND_NAME + 1).Width = 1500
   grdData.Columns(CONST_EQ_IND_DATE + 1).Width = 1200
   
   
   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
   grdData.AllowEdit = True
   

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function LoadData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim sData As String
Dim pData() As String
Dim i As Long
Dim cls As clsPipeData
   LoadData = False
   
   
   mCArray.Clear
   
   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
  
   If Not SASDAddVar(gSaSc, pSASD, "FROM_ORG_CODE", Format_Org(mskOrgid(0).Text, False)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TO_ORG_CODE", Format_Org(mskOrgid(1).Text, False)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "FROM_EQ_TYPE_CODE", Trim$(txtEng_id(0).Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TO_EQ_TYPE_CODE", Trim$(txtEng_id(1).Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOH_NO", UnformatDoh(MskDoh_id.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EQ_NUM", Trim$(txtRunning.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", BUDGET_EQUIP_TYPE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mBudgetYear) Then GoTo BEFORE_EXIT
  
  
   If Not CallService(gSaSc, "E1_EquipAuditBetween", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   sData = gSaSc.SASDGetValue(rcode, "ROW_COUNT")
   RowCount = val(sData)
   
   If RowCount <= 0 Then GoTo BEFORE_EXIT
   ReDim pData(CONST_COL_COUNT - 1) As String
   
    Set cls = New clsPipeData
   If Not cls.init(gSaSc, ColumnPipe, RowCount, CONST_COL_COUNT, rcode) Then GoTo BEFORE_EXIT


   Call cls.SetValue(CONST_DOH_ID, "DOH_ID")
   Call cls.SetValue(CONST_DOH_NO, "DOH_NO")
   Call cls.SetValue(CONST_CHASSIS_NUM, "CHASSIS_NUM")
   Call cls.SetValue(CONST_ENGINE_NUM, "ENGINE_NUM")
   Call cls.SetValue(CONST_ENGINE_CUR_NUM, "ENGINE_CUR_NUM")
   Call cls.SetValue(CONST_EQ_STATUS, "EQ_STATUS")
   Call cls.SetValue(CONST_EQ_STATUS_NAME, "EQ_STATUS_NAME")
   Call cls.SetValue(CONST_RENT_LATEST_DATE, "RENT_LATEST_DATE")
   Call cls.SetValue(CONST_EQ_IND_ID, "EQ_IND_ID")
   Call cls.SetValue(CONST_EQ_IND_DATE, "EQ_IND_DATE")
   
   Call cls.SetValue(CONST_DISPOSAL_DATE, "DISPOSAL_DATE")
   Call cls.SetValue(CONST_OWNER_ORG_ID, "ORG_NAME")
   Call cls.SetValue(CONST_OWNER_ORG_NAME, "OWNER_ORG_NAME")
   Call cls.SetValue(CONST_REMARK, "REMARK")
   Call cls.SetValue(CONST_METER, "METER")
   

    ReDim pData(CONST_COL_COUNT - 1) As String
 
   For i = 1 To RowCount
   
      pData(CONST_CHECK_BOX) = ""
      pData(CONST_COUNT) = i
      pData(CONST_DOH_NO) = Format_Machine(cls.GetValue(CONST_DOH_NO))
      pData(CONST_CHASSIS_NUM) = cls.GetValue(CONST_CHASSIS_NUM)
      pData(CONST_ENGINE_CUR_NUM) = cls.GetValue(CONST_ENGINE_CUR_NUM)
      pData(CONST_EQ_STATUS_NAME) = cls.GetValue(CONST_EQ_STATUS_NAME)
      pData(CONST_EQ_STATUS_LOST) = cls.GetValue(CONST_EQ_STATUS_LOST)
      pData(CONST_RENT_LATEST_DATE) = cls.GetValue(CONST_RENT_LATEST_DATE)
      If pData(CONST_RENT_LATEST_DATE) <> "" Then pData(CONST_RENT_LATEST_DATE) = ThaiDate(pData(CONST_RENT_LATEST_DATE))
      
      pData(CONST_EQ_IND_ID) = cls.GetValue(CONST_EQ_IND_ID)
      pData(CONST_EQ_IND_DATE) = cls.GetValue(CONST_EQ_IND_DATE)
      If pData(CONST_EQ_IND_DATE) <> "" Then pData(CONST_EQ_IND_DATE) = ThaiDate(pData(CONST_EQ_IND_DATE))
      
      pData(CONST_DOH_ID) = cls.GetValue(CONST_DOH_ID)
      pData(CONST_ENGINE_NUM) = cls.GetValue(CONST_ENGINE_NUM)
      pData(CONST_EQ_STATUS) = cls.GetValue(CONST_EQ_STATUS)
      pData(CONST_DISPOSAL_DATE) = cls.GetValue(CONST_DISPOSAL_DATE)
      If pData(CONST_DISPOSAL_DATE) <> "" Then pData(CONST_DISPOSAL_DATE) = ThaiDate(pData(CONST_DISPOSAL_DATE))
      
      pData(CONST_OWNER_ORG_ID) = cls.GetValue(CONST_OWNER_ORG_ID)
      pData(CONST_OWNER_ORG_NAME) = cls.GetValue(CONST_OWNER_ORG_NAME)
      pData(CONST_REMARK) = cls.GetValue(CONST_REMARK)
      
            
      pData(CONST_DISPOSAL_DATE) = cls.GetValue(CONST_DISPOSAL_DATE)
      If pData(CONST_DISPOSAL_DATE) <> "" Then pData(CONST_DISPOSAL_DATE) = ThaiDate(pData(CONST_DISPOSAL_DATE))
      
      pData(CONST_OWNER_ORG_ID) = cls.GetValue(CONST_OWNER_ORG_ID)
      pData(CONST_OWNER_ORG_NAME) = cls.GetValue(CONST_OWNER_ORG_NAME)
      pData(CONST_REMARK) = cls.GetValue(CONST_REMARK)
      pData(CONST_METER) = cls.GetValue(CONST_METER)
      Select Case pData(CONST_EQ_IND_ID)
      
        Case gEqind.Notuse:      pData(CONST_EQ_IND_NAME) = gEqind.Notuse_name
        Case gEqind.VaryDecay:   pData(CONST_EQ_IND_NAME) = gEqind.VaryDecay_name
        Case gEqind.Decay:       pData(CONST_EQ_IND_NAME) = gEqind.Decay_name
        Case gEqind.Enough:      pData(CONST_EQ_IND_NAME) = gEqind.Enough_name
        Case gEqind.Good:        pData(CONST_EQ_IND_NAME) = gEqind.Good_name
        Case gEqind.VeryGood:    pData(CONST_EQ_IND_NAME) = gEqind.VeryGood_name
   
      End Select
      
      mCArray.Add pData
   Next i
   
   LoadData = True
BEFORE_EXIT:
   mCGridEx.Rebind
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function
Private Sub grdData_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim row As Integer
   Dim COL As Integer
   Dim i As Integer
   row = grdData.row
   COL = grdData.COL
   
   If COL = 1 Then
      
       If mCArray(row, CONST_CHECK_BOX) <> "" And mCArray(row, CONST_CHECK_BOX) = "1" Then
         mCArray(row, CONST_CHECK_BOX) = "0"
       Else: mCArray(row, CONST_CHECK_BOX) = "1"
       End If
   End If
   
   isGridChkAll


BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdData_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskDoh_id_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Call ClearGrid
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "MskDoh_id_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskDoh_id_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(MskDoh_id)
BEFORE_EXIT:
  Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskDoh_id_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgid_Change(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   txtOrgName(Index).Text = ""
   mOrgID(Index) = ""
   Call ClearGrid
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgid_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgid_GotFocus(Index As Integer)
On Error GoTo ErrHandle
   Call SetHighLightMaskEdBox(mskOrgid(Index))
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgid_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgid_KeyPress(Index As Integer, KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim sOrgCode As String
   Dim sOrgSubCode As String
   Dim sOrgName As String
   Dim sOrgId As String
   
   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   
   If Len(mskOrgid(Index)) <> 6 Then GoTo BEFORE_EXIT
   
   If Not modLookup.getOrg(sOrgCode, sOrgSubCode, sOrgId, sOrgName, mskOrgid(Index)) Then GoTo BEFORE_EXIT
   
   mskOrgid(Index).Text = sOrgCode & "-" & sOrgSubCode
   txtOrgName(Index).Text = sOrgName
   mOrgID(Index) = sOrgId
   
   

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgid_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEng_id_Change(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   txtEng_name(Index).Text = ""
   Call ClearGrid
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtEng_id_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub txtEng_id_GotFocus(Index As Integer)
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtEng_id(Index))
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEng_id_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEng_id_KeyPress(Index As Integer, KeyAscii As Integer)
On Error GoTo ErrHandle
   Dim sEngName As String
   If Not mLock.LockUI Then
      Exit Sub
   End If

   
   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   
   If Len(txtEng_id(Index).Text) <> 2 Then GoTo BEFORE_EXIT
   
   If Not modLookup.GetEng(sEngName, txtEng_id(Index).Text) Then GoTo BEFORE_EXIT
   
   txtEng_name(Index).Text = sEngName

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtEng_id_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
   
   ValidateData = False
   If Trim$(txtOrgName(0).Text) = "" And Trim$(txtEng_id(0).Text) = "" And _
      UnformatDoh(Trim$(MskDoh_id.Text)) = "" And Trim$(txtRunning.Text) = "" Then
      Call GetResMsg(0, GetMsg(Require_Condition), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      mskOrgid(0).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If mOrgID(0) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ศูนย์เครื่องจักรกลต้นสังกัด"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If mskOrgid(0).enabled Then mskOrgid(0).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If mskOrgid(1).Text <> gConstOrgFormat And mOrgID(1) = "" Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "ศูนย์เครื่องจักรกลต้นสังกัด (ถึง)"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      mskOrgid(1).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtRunning.Text) <> "" Then
      If Not IsNumeric(txtRunning.Text) Then
         Call GetResMsg(0, GetMsg(Invalid_Data, "Running Number"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         txtRunning.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   If UnformatDoh(Trim$(MskDoh_id.Text)) <> "" Then
      If Not Validate_MskMachine(MskDoh_id, False, "หมายเลขเครื่องจักรกล") Then GoTo BEFORE_EXIT
   End If
   
   'If mskOrgid(0).Text <> gConstOrgFormat And mskOrgid(1).Text <> gConstOrgFormat Then
      
   If Not CheckOrgFromTo(mskOrgid(0).Text, mskOrgid(1).Text, "ศูนย์เครื่องจักรกลต้นสังกัด", "ถึง") Then GoTo BEFORE_EXIT
   
   
   If Not CheckOrgFromTo(txtEng_id(0).Text, txtEng_id(1).Text, "รหัสเครื่องจักรกล", "ถึง") Then GoTo BEFORE_EXIT
  
  ValidateData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function
Private Function UnformatDoh(data As String) As String
   data = Trim$(data)
   UnformatDoh = Replace(data, "-", "")
   UnformatDoh = Replace(UnformatDoh, "_", "")
End Function

Private Sub isGridChkAll()
On Error GoTo ErrHandle
   Dim row As Integer
   Dim i As Integer
   row = grdData.row
   
  If grdData.RowCount < 1 Then GoTo BEFORE_EXIT
   Check1.value = 0
   For i = 1 To mCArray.ItemCount
      If mCArray(i, CONST_CHECK_BOX) = "" Or mCArray(i, CONST_CHECK_BOX) = "0" Then Check1.value = 0: GoTo BEFORE_EXIT
   Next i

   Check1.value = 1
   
BEFORE_EXIT:
   grdData.row = row
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "isGridChkAll")
   Err.Raise gErrhandler.LastErrNo, "isGridChkAll", gErrhandler.LastErrMsg
End Sub
Private Function ClearGrid()
On Error GoTo ErrHandle
   If MArray.ItemCount <= 0 Then GoTo BEFORE_EXIT
   mCArray.Clear
   mCGridEx.Rebind
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Private Sub txtRunning_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Call ClearGrid

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtRunning_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRunning_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtRunning)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRunning_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
