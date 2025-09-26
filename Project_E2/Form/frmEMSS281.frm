VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS281 
   BackColor       =   &H80000014&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   7155
   ClientLeft      =   105
   ClientTop       =   675
   ClientWidth     =   10485
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7155
   ScaleWidth      =   10485
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdEnd 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   9075
      TabIndex        =   16
      Top             =   6675
      Width           =   1230
   End
   Begin VB.CommandButton cmdChoose 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   15
      TabIndex        =   15
      Top             =   6675
      Width           =   1230
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   1755
      Left            =   60
      TabIndex        =   17
      Top             =   90
      Width           =   10395
      Begin VB.ComboBox cboRenType 
         Height          =   315
         ItemData        =   "frmEMSS281.frx":0000
         Left            =   1440
         List            =   "frmEMSS281.frx":0002
         Style           =   2  'Dropdown List
         TabIndex        =   7
         Top             =   990
         Width           =   2040
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   1
         Left            =   7605
         Style           =   1  'Graphical
         TabIndex        =   4
         TabStop         =   0   'False
         Top             =   270
         Width           =   315
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   0
         Left            =   5580
         Style           =   1  'Graphical
         TabIndex        =   2
         TabStop         =   0   'False
         Top             =   270
         Width           =   315
      End
      Begin VB.CommandButton cmdDoc_no 
         Caption         =   "..."
         Height          =   300
         Left            =   3510
         Style           =   1  'Graphical
         TabIndex        =   6
         TabStop         =   0   'False
         Top             =   630
         Width           =   315
      End
      Begin VB.CommandButton cmdRent_org2 
         Caption         =   "..."
         Enabled         =   0   'False
         Height          =   300
         Left            =   4185
         TabIndex        =   9
         TabStop         =   0   'False
         Top             =   990
         Width           =   345
      End
      Begin VB.CommandButton cmdOrg 
         Caption         =   "..."
         Height          =   300
         Left            =   2160
         TabIndex        =   11
         TabStop         =   0   'False
         Top             =   1350
         Width           =   360
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   300
         Left            =   8760
         TabIndex        =   12
         Top             =   240
         Width           =   1335
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   300
         Left            =   8760
         TabIndex        =   13
         Top             =   630
         Width           =   1335
      End
      Begin EMS.SmartTextBox txtRent_orgDesc2 
         Height          =   315
         Left            =   4620
         TabIndex        =   18
         Top             =   990
         Width           =   2535
         _ExtentX        =   4471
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
         Left            =   2565
         TabIndex        =   19
         TabStop         =   0   'False
         Top             =   1350
         Width           =   3315
         _ExtentX        =   5847
         _ExtentY        =   556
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
      Begin EMS.SmartTextBox txtDoc_no 
         Height          =   315
         Left            =   1440
         TabIndex        =   5
         Top             =   630
         Width           =   2025
         _ExtentX        =   3572
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   40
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
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   0
         Left            =   4410
         TabIndex        =   1
         Top             =   270
         Width           =   1140
         _ExtentX        =   2011
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   1
         Left            =   6435
         TabIndex        =   3
         Top             =   270
         Width           =   1140
         _ExtentX        =   2011
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtAdjDocNo 
         Height          =   315
         Left            =   1440
         TabIndex        =   0
         Top             =   270
         Width           =   2025
         _ExtentX        =   3572
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   40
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
         Height          =   300
         Left            =   1440
         TabIndex        =   10
         Top             =   1350
         Width           =   675
         _ExtentX        =   1191
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtRentOrgCode 
         Height          =   315
         Left            =   3510
         TabIndex        =   8
         Top             =   990
         Width           =   645
         _ExtentX        =   1138
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         MaxValue        =   0
         MaxLength       =   5
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
         FixLength       =   -1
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
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000014&
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   6210
         TabIndex        =   25
         Top             =   270
         Width           =   180
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000014&
         Caption         =   "เลขที่เอกสาร"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   465
         TabIndex        =   24
         Top             =   315
         Width           =   885
      End
      Begin VB.Label Label2 
         BackColor       =   &H80000014&
         Caption         =   "ลงวันที่"
         ForeColor       =   &H00404040&
         Height          =   255
         Index           =   1
         Left            =   3915
         TabIndex        =   23
         Top             =   270
         Width           =   555
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "อ้างอิงสัญญาเช่า"
         Height          =   195
         Index           =   0
         Left            =   270
         TabIndex        =   22
         Top             =   675
         Width           =   1095
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000014&
         Caption         =   "ผู้เช่า"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   1005
         TabIndex        =   21
         Top             =   990
         Width           =   360
      End
      Begin VB.Label Label21 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ศูนย์เครื่องจักรกล"
         Height          =   195
         Left            =   105
         TabIndex        =   20
         Top             =   1350
         Width           =   1260
      End
   End
   Begin GridEX20.GridEX GridRent1 
      Height          =   4785
      Left            =   60
      TabIndex        =   14
      Top             =   1860
      Width           =   10395
      _ExtentX        =   18336
      _ExtentY        =   8440
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      HideSelection   =   2
      HeaderStyle     =   3
      MethodHoldFields=   -1  'True
      AllowEdit       =   0   'False
      BorderStyle     =   2
      GroupByBoxVisible=   0   'False
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS281.frx":0004
      FormatStyle(2)  =   "frmEMSS281.frx":0160
      FormatStyle(3)  =   "frmEMSS281.frx":0210
      FormatStyle(4)  =   "frmEMSS281.frx":02C4
      FormatStyle(5)  =   "frmEMSS281.frx":039C
      FormatStyle(6)  =   "frmEMSS281.frx":0454
      ImageCount      =   0
      PrinterProperties=   "frmEMSS281.frx":0534
   End
End
Attribute VB_Name = "frmEMSS281"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS281"
Private Const SCREEN_ID = "EMSS281"
Private Const TITLE_NAME = "ค้นหาการขอแก้ไขค่าเช่า"
Private mGridEX As CGridEX
Private mArray As CgrdArray
Private BUDGET_EQUIP_TYPE As String


Private Const CONST_COL_COUNT = 12
Private Const CONST_SEQ = 0
Private Const CONST_ADJUST_DOC_NO = 1
Private Const CONST_DOC_DATE = 2
Private Const CONST_RENT_DOC_NO = 3
Private Const CONST_INSTAL_NO = 4
Private Const CONST_SEND_DATE = 5
Private Const CONST_RENTER_TYPE = 6
Private Const CONST_RENTER_CODE = 7
Private Const CONST_RENTER_NAME = 8
Private Const CONST_RENT_ORG_NAME = 9
Private Const CONST_APPR_ORG_NAME = 10
Private Const CONST_ADJ_RENT_ID = 11

Private m_Cancel As Boolean
Private mOrgId As String
Private mAdjDocNo As String


Public Property Get ADJ_DOC_NO() As String
   ADJ_DOC_NO = mAdjDocNo
End Property

Public Property Get SelectCancel() As Boolean
   SelectCancel = m_Cancel
End Property


Private Sub cboRenType_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If cboRenType.listindex > 0 Then
      txtRentOrgCode.enabled = True
      cmdRent_org2.enabled = True
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboRenType_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboRenType_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If


   If cboRenType.listindex > 0 Then
      txtRentOrgCode.enabled = True
      cmdRent_org2.enabled = True
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboRenType_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClearField
   Call clearGrid
   cmdChoose.enabled = False
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub cmdChoose_Click()
On Error GoTo ErrHandle

   If Not MyChooseClick Then GoTo BEFORE_EXIT

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdChoose_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDoc_no_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Call OnCmdDocNoClick
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDoc_no_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEnd_Click()
On Error GoTo ErrHandle

   Me.Hide
   m_Cancel = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdEnd_Click")
   Err.Raise gErrhandler.LastErrNo, "cmdEnd_Click", gErrhandler.LastErrMsg
End Sub
Private Sub cmdDate_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call ClickCalendar(mskDate(Index))

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDate_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdOrg_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim frm As frmEMSS229
   Dim sData As String

   Set frm = New frmEMSS229
  
   Load frm
   frm.Show vbModal
 
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrg_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub



Private Sub cmdRent_org2_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim frm As frmEMSS275
   Dim sData As String
   Set frm = New frmEMSS275
   
   frm.RENTER_TYPE = GetRenterTypeCode(cboRenType.Text)
   Load frm
   frm.Show vbModal
   
   If frm.Cancel Then GoTo BEFORE_EXIT
   
   
   cboRenType.Text = GetRenterTypeDesc(frm.RENTER_TYPE)
   txtRentOrgCode.Text = frm.RENTER_CODE
   txtRent_orgDesc2.Text = frm.RENTER_NAME
   
BEFORE_EXIT:
   Screen.MousePointer = vbDefault
   Unload frm
   Set frm = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdRent_org2_Click")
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

   If Not ValidateData Then GoTo BEFORE_EXIT
   If Not LoadData Then mArray.Clear: mGridEX.DataClear: mLock.UnlockUI: txtAdjDocNo.SetFocus: GoTo BEFORE_EXIT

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


Private Sub SetSelectApprorg()
On Error GoTo ErrHandle

  
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetSelectApprorg")
   Err.Raise gErrhandler.LastErrNo, "SetSelectApprorg", gErrhandler.LastErrMsg
End Sub

Private Sub Combo1_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If


BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Combo1_Change")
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

   Me.Caption = TITLE_NAME & Space(1) & "[" & SCREEN_ID & "]"
   Set mGridEX = New CGridEX
   Set mArray = New CgrdArray
   Call InitGrid
   m_Cancel = True
   cmdChoose.enabled = False
   cmdRent_org2.enabled = False
   BUDGET_EQUIP_TYPE = gSelectBudget

   With cmdDate
      .Item(0).Picture = LoadResPicture("CALENDAR", 0)
      .Item(1).Picture = LoadResPicture("CALENDAR", 0)
   End With
   
   Call cboRenType.AddItem("")
   Call cboRenType.AddItem(RENTER_TYPE_DESC_A)
   Call cboRenType.AddItem(RENTER_TYPE_DESC_B)
   Call cboRenType.AddItem(RENTER_TYPE_DESC_C)
   Call cboRenType.AddItem(RENTER_TYPE_DESC_D)
   
   cboRenType.listindex = -1
   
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
Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control
            
   txtAdjDocNo.Text = ""
   mskDate(0).Text = ClearMskEd(mskDate(0))
   mskDate(1).Text = ClearMskEd(mskDate(1))
   txtDoc_no.Text = ""
   txtRent_orgDesc2.Text = ""
   txtOrgName.Text = ""
   cboRenType.listindex = -1
   mskOrgCode.Text = ClearMskEd(mskOrgCode)
   txtRentOrgCode.Text = ""
   cmdChoose.enabled = False
Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub
Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
   Set mLock = Nothing
   Set mGridEX = Nothing
   Set mArray = Nothing
   Set frmEMSS234 = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub


Private Sub GridRent1_DblClick()
On Error GoTo ErrHandle

   If Not MyChooseClick Then GoTo BEFORE_EXIT
'
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GridRent1_DblClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub GridRent1_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle

   If KeyCode = 13 Then
      If Not MyChooseClick Then GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GridRent1_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub mskDate_Change(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   mArray.Clear
   mGridEX.Rebind
   cmdChoose.enabled = False
      
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub mskDate_GotFocus(Index As Integer)
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskDate(Index))
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "mskDate_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub mskOrgCode_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   txtOrgName.Text = ""
   mArray.Clear
   mGridEX.Rebind
   cmdChoose.enabled = False
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightMaskEdBox(mskOrgCode)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim sorgCode As String
   Dim sOrgSubcode As String
   Dim sOrgname As String
   
   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   If Not getOrg(sorgCode, sOrgSubcode, mOrgId, sOrgname, mskOrgCode.Text) Then GoTo BEFORE_EXIT
      
   mskOrgCode.Text = Format_Org(sorgCode & sOrgSubcode)
   txtOrgName.Text = sOrgname
   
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

Private Sub txtDoc_no_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   mArray.Clear
   mGridEX.Rebind
   cmdChoose.enabled = False
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtDoc_no_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub txtDoc_no_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtDoc_no)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDoc_no_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "txtDoc_no_GotFocus", gErrhandler.LastErrMsg
End Sub
Private Sub InitGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

Call Grid_Init_Default(GridRent1, False, True, True)

Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 2, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่เอกสาร", 2, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลงวันที่", 3, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "อ้างอิงสัญญาเช่าเลขที่", 3, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "งวดที่", 3, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่เรียกเก็บ", 3, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทผู้เช่า", 3, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสผู้เช่า", 3, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อผู้เช่า", 3, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ศูนย์จักรกล", 3, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ศูนย์เครื่องจักรกลผู้อนุมัติ", 3, jgexAlignLeft)
m_TotalWidth = 14

Call CrateGrid(GridRent1, m_GXColumns, m_TotalWidth)

Call mArray.init(CONST_COL_COUNT)
Call mGridEX.InitObject(GridRent1, mArray, , False)

 GridRent1.Columns(1).Width = 615
 GridRent1.Columns(2).Width = 2300
 GridRent1.Columns(3).Width = 1290
 GridRent1.Columns(4).Width = 2205
 GridRent1.Columns(5).Width = 795
 GridRent1.Columns(6).Width = 1110
 GridRent1.Columns(7).Width = 2670
 GridRent1.Columns(8).Width = 780
 GridRent1.Columns(9).Width = 2415
 GridRent1.Columns(10).Width = 2715
 GridRent1.Columns(11).Width = 2790


mGridEX.AutoSortColumn = False
mGridEX.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub
Private Function LoadData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim pData() As String
Dim sDOC_NO As String, sDoc_no_like As String
Dim sDOH_ID As String
Dim sDateFrom As String
Dim sDateTo As String
Dim sFormat As String
Dim orgCode As String
Dim RowCount As Long
Dim pDataReturn() As String
Dim lngRowCount As Long, lngColCount As Long
Dim cls As clsPipeData
Dim i As Long

   pSASD = gSASc.SASDAlloc
   mArray.Clear
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT



   'input Data
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", BUDGET_EQUIP_TYPE) Then GoTo BEFORE_EXIT
   
   orgCode = Replace(mskOrgCode.Text, "_", "")

   If Not SASDAddVar(gSASc, pSASD, "DOC_NO", Trim$(txtAdjDocNo.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "DOC_DATE_FROM", DateDMY2YMD(mskDate(0).Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "DOC_DATE_TO", DateDMY2YMD(mskDate(1).Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "RENT_DOC_NO", Trim$(txtDoc_no.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "RENTER_TYPE", GetRenterTypeCode(cboRenType.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "RENTER_CODE", Trim$(txtRentOrgCode.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "RENT_ORG_ID", mOrgId) Then GoTo BEFORE_EXIT

   If Not CallService(gSASc, "E2_LstAdjustRent", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION + 100, Load_Data_Fail) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_Get(gSASc, rcode) Then GoTo BEFORE_EXIT

   sData = SASDGetValue(gSASc, rcode, "ROWS")
   RowCount = val(sData)
   If RowCount < 1 Then GoTo BEFORE_EXIT
   
   ReDim pData(CONST_COL_COUNT - 1) As String
   
   Set cls = New clsPipeData


   
   If Not cls.init(gSASc, ColumnPipe, RowCount, CONST_COL_COUNT, rcode) Then GoTo BEFORE_EXIT


   Call cls.SetValue(CONST_ADJUST_DOC_NO, "ADJUST_DOC_NO")
   Call cls.SetValue(CONST_DOC_DATE, "DOC_DATE")
   Call cls.SetValue(CONST_RENT_DOC_NO, "RENT_DOC_NO")
   Call cls.SetValue(CONST_INSTAL_NO, "INSTAL_NO")
   Call cls.SetValue(CONST_SEND_DATE, "SEND_DATE")
   Call cls.SetValue(CONST_RENTER_TYPE, "RENTER_TYPE")
   Call cls.SetValue(CONST_RENTER_CODE, "RENTER_CODE")
   Call cls.SetValue(CONST_RENTER_NAME, "RENTER_NAME")

   Call cls.SetValue(CONST_RENT_ORG_NAME, "RENT_ORG_NAME")
   Call cls.SetValue(CONST_APPR_ORG_NAME, "APPR_ORG_NAME")
   Call cls.SetValue(CONST_ADJ_RENT_ID, "ADJ_RENT_ID")


   For i = 1 To RowCount
      pData(CONST_SEQ) = i
      pData(CONST_ADJUST_DOC_NO) = cls.GetValue(CONST_ADJUST_DOC_NO)
      pData(CONST_DOC_DATE) = ThaiDate(cls.GetValue(CONST_DOC_DATE))
      pData(CONST_RENT_DOC_NO) = cls.GetValue(CONST_RENT_DOC_NO)
      pData(CONST_INSTAL_NO) = cls.GetValue(CONST_INSTAL_NO)
      pData(CONST_SEND_DATE) = ThaiDate(cls.GetValue(CONST_SEND_DATE))
      sDoc_no_like = cls.GetValue(CONST_RENTER_TYPE)
      
      Select Case sDoc_no_like
         Case RENTER_TYPE_CODE_A:  sDoc_no_like = RENTER_TYPE_DESC_A
         Case RENTER_TYPE_CODE_B:  sDoc_no_like = RENTER_TYPE_DESC_B
         Case RENTER_TYPE_CODE_C:  sDoc_no_like = RENTER_TYPE_DESC_C
         Case RENTER_TYPE_CODE_D:  sDoc_no_like = RENTER_TYPE_DESC_D
      End Select

      pData(CONST_RENTER_TYPE) = sDoc_no_like
      pData(CONST_RENTER_CODE) = cls.GetValue(CONST_RENTER_CODE)
      pData(CONST_RENTER_NAME) = cls.GetValue(CONST_RENTER_NAME)
      pData(CONST_RENT_ORG_NAME) = cls.GetValue(CONST_RENT_ORG_NAME)
      pData(CONST_APPR_ORG_NAME) = cls.GetValue(CONST_APPR_ORG_NAME)
      pData(CONST_ADJ_RENT_ID) = cls.GetValue(CONST_ADJ_RENT_ID)
      mArray.Add pData
   Next i
  
   
   
   mGridEX.Rebind
   LoadData = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function
Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
Dim sFormat As String

   ValidateData = False

   If Trim$(txtAdjDocNo.Text) = "" And Trim$(txtDoc_no.Text) = "" And _
      mskDate(0).Text = gConstMskDate And mskDate(1).Text = gConstMskDate And _
      cboRenType.listindex = -1 And txtOrgName.Text = "" Then
      Call GetResMsg(0, GetMsg(Require_Condition), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtDoc_no.SetFocus
      GoTo BEFORE_EXIT
   End If

   If mskDate(0).Text <> gConstMskDate Then
      If Not Validate_Date_MaskEd(mskDate(0), "ลงวันที่", True) Then
         mLock.UnlockUI
         mskDate(0).SetFocus
         GoTo BEFORE_EXIT
      End If
   End If

   If mskDate(1).Text <> gConstMskDate Then
      If Not Validate_Date_MaskEd(mskDate(1), "ลงวันที่ ถึง", True) Then
         mLock.UnlockUI
         mskDate(1).SetFocus
         GoTo BEFORE_EXIT
      End If
   End If

   If Not CheckDateFromTo(mskDate(0).Text, mskDate(1), " ลงวันที่ ", "ลงวันที่ ถึง") Then
      mLock.UnlockUI
      If mskDate(0).enabled Then
         mskDate(0).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If cboRenType.listindex <> -1 Then
      If txtRent_orgDesc2.Text = "" Then
         Call GetResMsg(0, GetMsg(Missing_Data, "ผู้เช่า", "กรุณาระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         txtRentOrgCode.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   ValidateData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function
Private Function MyChooseClick() As Boolean
On Error GoTo ErrHandle

   MyChooseClick = False
   
   If mArray.ItemCount <> 0 Then
      mAdjDocNo = mArray.DATA(GridRent1.RowIndex(GridRent1.row), CONST_ADJUST_DOC_NO)
      m_Cancel = False
      Me.Hide
   End If

   MyChooseClick = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MyChooseClick")
   Err.Raise gErrhandler.LastErrNo, "MyChooseClick", gErrhandler.LastErrMsg
End Function
Private Function clearGrid() As Boolean
On Error GoTo ErrHandle
   
   If mArray.ItemCount < 1 Then GoTo BEFORE_EXIT
   
   mArray.Clear
   mGridEX.Rebind
   
   cmdChoose.enabled = False

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clearGrid")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Private Sub txtRentOrgCode_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call clearGrid

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtRentOrgCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub txtRentOrgCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   
   If Len(Trim$(txtRentOrgCode.Text)) <> 5 Then GoTo BEFORE_EXIT
   
   Dim renter As clsRenter
   
   Set renter = GetRenter(txtRentOrgCode.Text, GetRenterTypeCode(cboRenType.Text))
   
   If renter Is Nothing Then GoTo BEFORE_EXIT
   
   txtRent_orgDesc2.Text = renter.gRenterTitleName & renter.gRenterFirstName
   If renter.gRenterLastName <> "" Then
      txtRent_orgDesc2.Text = txtRent_orgDesc2.Text & "  " & renter.gRenterLastName
   End If
   
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtRentOrgCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub OnCmdDocNoClick()
On Error GoTo ErrHandle
Dim frm As frmEMSS234
Dim sDocNo As String

   Set frm = New frmEMSS234
   frm.RENT_TYPE = RENT_TYPE_R
   frm.FlagFixUserOrg = True
   frm.Show vbModal
   If frm.SelectCancel Then
      cmdChoose.enabled = False
      GoTo BEFORE_EXIT
   End If
   txtDoc_no.Text = frm.gDOC_NO
   cmdChoose.enabled = True
      

   
BEFORE_EXIT:
   If Not frm Is Nothing Then Unload frm
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDocNo_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace Then
      MsgBox gErrhandler.ErrorStack
   End If
   Resume BEFORE_EXIT
End Sub
