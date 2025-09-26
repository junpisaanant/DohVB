VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS234 
   BackColor       =   &H80000014&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   6420
   ClientLeft      =   105
   ClientTop       =   675
   ClientWidth     =   10485
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6420
   ScaleWidth      =   10485
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdEnd 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   9105
      TabIndex        =   20
      Top             =   6000
      Width           =   1230
   End
   Begin VB.CommandButton cmdChoose 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   60
      TabIndex        =   19
      Top             =   6000
      Width           =   1230
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   1425
      Left            =   45
      TabIndex        =   13
      Top             =   90
      Width           =   10395
      Begin VB.CommandButton cmdOrg 
         Caption         =   "..."
         Height          =   300
         Index           =   1
         Left            =   5895
         Style           =   1  'Graphical
         TabIndex        =   4
         TabStop         =   0   'False
         Top             =   240
         Width           =   315
      End
      Begin VB.CommandButton cmdOrg 
         Caption         =   "..."
         Height          =   300
         Index           =   0
         Left            =   2025
         Style           =   1  'Graphical
         TabIndex        =   1
         TabStop         =   0   'False
         Top             =   240
         Width           =   315
      End
      Begin VB.ComboBox cboAppr 
         Height          =   315
         ItemData        =   "frmEMSS234.frx":0000
         Left            =   5220
         List            =   "frmEMSS234.frx":0002
         TabIndex        =   7
         Top             =   600
         Width           =   1710
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   1
         Left            =   6480
         Style           =   1  'Graphical
         TabIndex        =   11
         TabStop         =   0   'False
         Top             =   975
         Width           =   375
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   0
         Left            =   2745
         Style           =   1  'Graphical
         TabIndex        =   9
         TabStop         =   0   'False
         Top             =   975
         Width           =   375
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   300
         Left            =   8760
         TabIndex        =   17
         Top             =   240
         Width           =   1335
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   300
         Left            =   8760
         TabIndex        =   18
         Top             =   600
         Width           =   1335
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   0
         Left            =   1380
         TabIndex        =   8
         Top             =   975
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtDoc_no 
         Height          =   315
         Left            =   1380
         TabIndex        =   6
         Top             =   600
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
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
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   1
         Left            =   5220
         TabIndex        =   10
         Top             =   975
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtOrg 
         Height          =   315
         Index           =   1
         Left            =   6255
         TabIndex        =   5
         TabStop         =   0   'False
         Top             =   240
         Width           =   2265
         _ExtentX        =   3995
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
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
      Begin EMS.SmartTextBox txtOrg 
         Height          =   315
         Index           =   0
         Left            =   2385
         TabIndex        =   2
         TabStop         =   0   'False
         Top             =   240
         Width           =   2265
         _ExtentX        =   3995
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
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
      Begin MSMask.MaskEdBox mskOrg 
         Height          =   300
         Index           =   0
         Left            =   1380
         TabIndex        =   0
         Top             =   240
         Width           =   630
         _ExtentX        =   1111
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskOrg 
         Height          =   300
         Index           =   1
         Left            =   5220
         TabIndex        =   3
         Top             =   240
         Width           =   630
         _ExtentX        =   1111
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   4950
         TabIndex        =   23
         Top             =   240
         Width           =   180
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ศูนย์เครื่องจักรกล"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   90
         TabIndex        =   22
         Top             =   240
         Width           =   1260
      End
      Begin VB.Label lblStatus 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "สถานะ"
         ForeColor       =   &H00000000&
         Height          =   240
         Left            =   4350
         TabIndex        =   21
         Top             =   600
         Width           =   780
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   4950
         TabIndex        =   16
         Top             =   975
         Width           =   180
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่จัดทำ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   660
         TabIndex        =   15
         Top             =   1005
         Width           =   690
      End
      Begin VB.Label lblDocNo 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "เลขที่ขอใช้"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   615
         TabIndex        =   14
         Top             =   600
         Width           =   735
      End
   End
   Begin GridEX20.GridEX GridRent1 
      Height          =   4425
      Left            =   60
      TabIndex        =   12
      Top             =   1545
      Width           =   10275
      _ExtentX        =   18124
      _ExtentY        =   7805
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
      FormatStyle(1)  =   "frmEMSS234.frx":0004
      FormatStyle(2)  =   "frmEMSS234.frx":0160
      FormatStyle(3)  =   "frmEMSS234.frx":0210
      FormatStyle(4)  =   "frmEMSS234.frx":02C4
      FormatStyle(5)  =   "frmEMSS234.frx":039C
      FormatStyle(6)  =   "frmEMSS234.frx":0454
      ImageCount      =   0
      PrinterProperties=   "frmEMSS234.frx":0534
   End
End
Attribute VB_Name = "frmEMSS234"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS234"
Private Const SCREEN_ID = "EMSS234"
Private Const TITLE_NAME1 = "ค้นหาสัญญาเช่าเครื่องจักรกล"
Private Const TITLE_NAME2 = "ค้นหาเลขที่ขอใช้เครื่องจักรกล"
Private mGridEX As CGridEX
Private mArray As CgrdArray
Private BUDGET_EQUIP_TYPE As String
Private mOrgId(2) As String

' *** For Render Column ***
Private Const CONST_R_COL_COUNT = 11
Private Const CONST_R_DOC_NO = 0 'เลขที่สัญญาเช่า
Private Const CONST_R_DOC_DATE = 1 'วันที่จัดทำ
Private Const CONST_R_RENTER_NAME = 2 'ผู้เช่า
Private Const CONST_R_RENT_ORG_NAME = 3 'ศูนย์เครื่องจักรกล
Private Const CONST_R_APPR_ORG_NAME = 4 'ศูนย์ที่อนุมัติ
Private Const CONST_R_RENT_ID = 5
Private Const CONST_R_RENTER_ID = 6
Private Const CONST_R_RENTER_CODE = 7
Private Const CONST_R_RENT_ORG_ID = 8
Private Const CONST_R_RENT_ORG_CODE = 9
Private Const CONST_R_FLAG_APPR = 10

' *** For Render Column ***
Private Const CONST_M_COL_COUNT = 9
Private Const CONST_M_DOC_NO = 0 'เลขที่สัญญาเช่า
Private Const CONST_M_DOC_DATE = 1 'วันที่จัดทำ
Private Const CONST_M_RENT_ORG_NAME = 2 'ศูนย์เครื่องจักรกล
Private Const CONST_M_APPR_ORG_NAME = 3 'ศูนย์ที่อนุมัติ
Private Const CONST_M_RENT_ID = 4
Private Const CONST_M_RENTER_CODE = 5
Private Const CONST_M_RENT_ORG_ID = 6
Private Const CONST_M_RENT_ORG_CODE = 7
Private Const CONST_M_FLAG_APPR = 8

' *** For Service ***
Private Const CONST_SER_COL_COUNT = 11
Private Const CONST_SER_RENT_ID = 0
Private Const CONST_SER_DOC_NO = 1
Private Const CONST_SER_DOC_DATE = 2
Private Const CONST_SER_RENTER_ID = 3
Private Const CONST_SER_RENTER_CODE = 4
Private Const CONST_SER_RENTER_NAME = 5
Private Const CONST_SER_RENT_ORG_ID = 6
Private Const CONST_SER_RENT_ORG_CODE = 7
Private Const CONST_SER_RENT_ORG_NAME = 8
Private Const CONST_SER_APPR_ORG_NAME = 9
Private Const CONST_SER_FLAG_APPR = 10
Private TITLE_NAME As String
Private m_Cancel As Boolean
Private mDocNo As String
Private mRentID As String
Private mRentDate As String
Private mFlagRenderCombo As Boolean
Private mFlagFixUserOrg As Boolean
Private mRentType As String
Private mFlagCopy As Boolean

Private Const F_APPR_YES = "Y"
Private Const F_APPR_NO = "N" '
Private Const F_APPR_NOT_CONFIRM = "O"
Private Const N_APPR_YES_R = "ให้เช่า"
Private Const N_APPR_NO_R = "ไม่ให้เช่า"
Private Const N_APPR_NOT_CONFIRM = "ยังไม่ยืนยัน"

Private Const N_APPR_YES_M = "ให้ใช้"
Private Const N_APPR_NO_M = "ไม่ให้ใช้"

Public Property Let IS_COPY(val As Boolean)
   mFlagCopy = val
End Property
Public Property Let RENT_TYPE(val As String)
   mRentType = val
End Property
Public Property Get SelectCancel() As Boolean
   SelectCancel = m_Cancel
End Property
Public Property Let FlagRenderCombo(ByVal pData As Boolean)
   ' IF TRUE --> Combo Disable And Show F_APPR_YES = "Y"
   ' IF FALSE --> Combo Enable and Show All
   mFlagRenderCombo = pData
End Property
Public Property Let FlagFixUserOrg(ByVal pData As Boolean)
   mFlagFixUserOrg = pData
End Property

Public Property Get gDOC_NO() As String
   gDOC_NO = mDocNo
End Property
Public Property Get gRENT_ID() As String
   gRENT_ID = mRentID
End Property
Public Property Let gRENT_ID(val As String)
   mRentID = val
End Property
Public Property Get gRENT_DATE() As String
   gRENT_DATE = mRentDate
End Property


Private Sub cboAppr_Click()
On Error GoTo ErrHandle
Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboAppr_Click")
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
   Unload Me
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdChoose_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub cmdEnd_Click()
On Error GoTo ErrHandle

   Unload Me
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

Private Sub cmdOrg_Click(Index As Integer)
On Error GoTo ErrHandle
   Dim frm As frmEMSS229
   Dim sData As String

   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set frm = New frmEMSS229

   frm.gService_Type = SERVICE_OPTION_D
   frm.gAmphur_Level = AMPHUR_LEVEL_N
   frm.gStatus = ACTIVE_CODE
   Load frm
   frm.Show vbModal
   
   If Not frm.SelectCancel Then
      sData = frm.gORG_CODE & frm.gORG_SUBCODE
      mskOrg(Index).Text = Format_Org(sData)
      txtOrg(Index).Text = frm.gORG_NAME
      mskOrg(Index).tag = frm.gORG_ID
   End If
   mLock.UnlockUI
   If mskOrg(0).Enabled Then mskOrg(0).SetFocus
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

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not ValidateData Then GoTo BEFORE_EXIT
   If Not LoadData Then GoTo BEFORE_EXIT
   
   cmdChoose.Enabled = True
   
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

Private Sub SetSelectAppr()
On Error GoTo ErrHandle

   cboAppr.Clear
   
   ReDim mCboAppr(3, 1) As String
   
   With cboAppr
      .AddItem ""
      
      If mRentType = RENT_TYPE_R Then
         .AddItem N_APPR_YES_R
         .AddItem N_APPR_NO_R
      Else
         .AddItem N_APPR_YES_M
         .AddItem N_APPR_NO_M
      End If
      
      .AddItem N_APPR_NOT_CONFIRM
   End With
   mCboAppr(0, 0) = ""
   mCboAppr(0, 1) = ""
   mCboAppr(1, 0) = F_APPR_YES
   
   If mRentType = RENT_TYPE_R Then
      mCboAppr(1, 1) = N_APPR_YES_R
   Else
      mCboAppr(1, 1) = N_APPR_YES_M
   End If
   
   mCboAppr(2, 0) = F_APPR_NO
   
   If mRentType = RENT_TYPE_R Then
      mCboAppr(2, 1) = N_APPR_NO_R
   Else
      mCboAppr(2, 1) = N_APPR_NO_M
   End If
      
   mCboAppr(3, 0) = F_APPR_NOT_CONFIRM
   mCboAppr(3, 1) = N_APPR_NOT_CONFIRM
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetSelectAppr")
   Err.Raise gErrhandler.LastErrNo, "SetSelectAppr", gErrhandler.LastErrMsg
End Sub


Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call InitForm_Style(Me, True, True, True)
      
   If mRentType = RENT_TYPE_R Then
      TITLE_NAME = TITLE_NAME1
      lblDocNo.Caption = "เลขที่สัญญาเช่า"
   Else
      TITLE_NAME = TITLE_NAME2
      lblDocNo.Caption = "เลขที่ขอใช้"
   End If
   
   Me.Caption = TITLE_NAME & Space(1) & "[" & SCREEN_ID & "]"
   Set mGridEX = New CGridEX
   Set mArray = New CgrdArray
   Call InitGrid
   m_Cancel = True
   cmdChoose.Enabled = False
   BUDGET_EQUIP_TYPE = gSelectBudget
   With cmdDate
      .Item(0).Picture = LoadResPicture("CALENDAR", 0)
      .Item(1).Picture = LoadResPicture("CALENDAR", 0)
   End With
   
   'RENT_TYPE_R
   ' initCombo
   Call SetSelectAppr
   If mFlagRenderCombo Then
      cboAppr.listindex = 1
      cboAppr.Enabled = False
   Else
      cboAppr.listindex = 0
   End If
   
   mOrgId(0) = gUser.Org_ID
   mskOrg(0).Text = Format_Org(gUser.Org_Code & gUser.Org_SubCode)
   txtOrg(0).Text = gUser.Org_Name
   
   mOrgId(1) = gUser.Org_ID
   mskOrg(1).Text = Format_Org(gUser.Org_Code & gUser.Org_SubCode)
   txtOrg(1).Text = gUser.Org_Name
   

  ' ' cboApprorg.ListIndex = 2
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
            
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.Text = ""
      End If
      If TypeOf obj Is MaskEdBox Then
         If obj.Name = mskDate(0).Name Or obj.Name = mskDate(1).Name Then
            obj.Text = gConstMskDate
         End If
      End If
   Next
   
   If mFlagFixUserOrg Then
      'Do Nothing
      txtOrg(0).Text = gUser.Org_Name
      txtOrg(1).Text = gUser.Org_Name
   Else
      mskOrg(0).Mask = gConstOrg
      mskOrg(0).Text = gConstOrgFormat
      mskOrg(1).Mask = gConstOrg
      mskOrg(1).Text = gConstOrgFormat
   End If
   
   mArray.Clear
   mGridEX.Rebind
   cmdChoose.Enabled = False
   If mFlagRenderCombo Then
      cboAppr.listindex = 1
   Else
      cboAppr.listindex = 0
   End If
   
   ' cboApprorg.ListIndex = 2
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

Private Sub lblorgname_Click()

End Sub

Private Sub ClearGrid()
On Error GoTo ErrHandle
   
   If mArray.ItemCount > 0 Then
      mArray.Clear
      mGridEX.Rebind
   End If
   
   cmdChoose.Enabled = False
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   Err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Sub
Private Sub mskDate_Change(Index As Integer)
On Error GoTo ErrHandle
   
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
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



Private Sub mskOrg_Change(Index As Integer)
On Error GoTo ErrHandle

   txtOrg(Index).Text = ""
  ' mORG_ID = ""
   Call ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_GotFocus(Index As Integer)
On Error GoTo ErrHandle
   Call SetHighLightMaskEdBox(mskOrg(Index))
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub mskOrg_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
Dim pOrgID As String
Dim pOrgCode As String
Dim pOrgSubCode As String
Dim pOrgName As String

Dim sSERVICE_OPTION As String
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If mskOrg(Index).Text = gConstOrgFormat Then GoTo BEFORE_EXIT
   If KeyCode = 13 Then
      If Not Validate_Org(mskOrg(Index), , "ศูนย์เครื่องจักรกลต้นสังกัด") Then mLock.UnlockUI: If mskOrg(Index).Enabled Then mskOrg(Index).SetFocus: GoTo BEFORE_EXIT
      'If chkOrg_int = Check_True Then sSERVICE_OPTION = "I" Else sSERVICE_OPTION = "E"
      sSERVICE_OPTION = "I"
      
      If Not modLookup.getOrg(pOrgCode, pOrgSubCode, pOrgID, pOrgName, mskOrg(Index)) Then GoTo BEFORE_EXIT
    
      mskOrg(Index).Text = pOrgCode & "-" & pOrgSubCode
      txtOrg(Index).Text = pOrgName
      mOrgId(Index) = pOrgID
      
      'If Not LoadDataOrg(mskOrg(Index), "หน่วยงานต้นสังกัด", sOrg_name, sORG_ID, sSERVICE_OPTION) Then mLock.UnlockUI: If mskOrg(Index).Enabled Then mskOrg(Index).SetFocus: GoTo BEFORE_EXIT
      'txtOrg(Index).Text = sOrg_name
     ' mORG_ID = sOrg_ID
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub txtDoc_no_Change()
On Error GoTo ErrHandle
Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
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

   If mRentType = RENT_TYPE_R Then
        Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่สัญญาเช่า", 3, jgexAlignLeft)
        Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่จัดทำ", 2, jgexAlignCenter)
        Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้เช่า", 3, jgexAlignLeft, , , False)
        Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ศูนย์เครื่องจักรกลผู้ให้เช่า", 3, jgexAlignLeft)
        Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ศูนย์ที่อนุมัติ", 3, jgexAlignLeft)
   Else
        Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ขอใช้", 3, jgexAlignLeft)
        Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่จัดทำ", 2, jgexAlignCenter)
        'Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้เช่า", 0, jgexAlignLeft)
        Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ศูนย์เครื่องจักรกลผู้ขอใช้", 4, jgexAlignLeft)
        Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ศูนย์เครื่องจักรกลผู้อนุญาต", 4, jgexAlignLeft)
   End If
   

   m_TotalWidth = 14

   Call CrateGrid(GridRent1, m_GXColumns, m_TotalWidth)
   
   If mRentType = RENT_TYPE_R Then
      Call mArray.init(CONST_R_COL_COUNT)
   Else
      Call mArray.init(CONST_M_COL_COUNT)
   End If
   
   Call mGridEX.InitObject(GridRent1, mArray, , False)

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
Dim pDataReturn() As String
Dim lngRowCount As Long, lngColCount As Long
Dim sOrgCodeFrom As String
Dim sOrgCodeTo As String

Dim i As Long

   LoadData = False

   mArray.Clear
   pSASD = gSASc.SASDAlloc

   'input Data
   
   cboAppr.listindex = GetListIndexByText(cboAppr)
   
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSASc, pSASD, "RENT_TYPE", mRentType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT

   sOrgCodeFrom = Trim$(Replace$(mskOrg(0).Text, "-", ""))
   sOrgCodeTo = Trim$(Replace$(mskOrg(1).Text, "-", ""))
   
   If sOrgCodeFrom = "_____" Then
      If Not SASDAddVar(gSASc, pSASD, "ORG_CODE_FROM", "") Then GoTo BEFORE_EXIT
   Else
      If Not SASDAddVar(gSASc, pSASD, "ORG_CODE_FROM", sOrgCodeFrom) Then GoTo BEFORE_EXIT
   End If
   'If Not SASDAddVar(gSASc, pSASD, "ORG_CODE_FROM", sOrgCodeFrom) Then GoTo BEFORE_EXIT
   If sOrgCodeTo = "_____" Then
      If Not SASDAddVar(gSASc, pSASD, "ORG_CODE_TO", "") Then GoTo BEFORE_EXIT
   Else
      If Not SASDAddVar(gSASc, pSASD, "ORG_CODE_TO", sOrgCodeTo) Then GoTo BEFORE_EXIT
   End If
   
   
   sDOC_NO = ReplaceStarWithPercent(Trim$(txtDoc_no.Text), sDoc_no_like)
   If Not SASDAddVar(gSASc, pSASD, "DOC_NO_LIKE", sDoc_no_like) Then GoTo BEFORE_EXIT
   If Trim$(txtDoc_no.Text) <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "DOC_NO", sDOC_NO) Then GoTo BEFORE_EXIT
   End If
   
   If mskDate(0).Text <> gConstMskDate Then
      sDateFrom = DateDMY2YMD(Trim$(mskDate(0).Text))
      If Not SASDAddVar(gSASc, pSASD, "DOC_DATE_FROM", sDateFrom) Then GoTo BEFORE_EXIT
   End If
   If mskDate(1).Text <> gConstMskDate Then
      sDateTo = DateDMY2YMD(Trim$(mskDate(1).Text))
      If Not SASDAddVar(gSASc, pSASD, "DOC_DATE_TO", sDateTo) Then GoTo BEFORE_EXIT
   ElseIf mskDate(1).Text = gConstMskDate And mskDate(0).Text <> gConstMskDate Then
      sDateTo = DateDMY2YMD(Trim$(mskDate(0).Text))
      If Not SASDAddVar(gSASc, pSASD, "DOC_DATE_TO", sDateTo) Then GoTo BEFORE_EXIT
   End If
   
   If cboAppr.Text = N_APPR_YES_R Or cboAppr.Text = N_APPR_YES_M Then
      If Not SASDAddVar(gSASc, pSASD, "FLAG_APPR", F_APPR_YES) Then GoTo BEFORE_EXIT
   ElseIf cboAppr.Text = N_APPR_NO_R Or cboAppr.Text = N_APPR_NO_M Then
      If Not SASDAddVar(gSASc, pSASD, "FLAG_APPR", F_APPR_NO) Then GoTo BEFORE_EXIT
   ElseIf cboAppr.Text = N_APPR_NOT_CONFIRM Then
      If Not SASDAddVar(gSASc, pSASD, "FLAG_APPR", F_APPR_NOT_CONFIRM) Then GoTo BEFORE_EXIT
   Else
      If Not SASDAddVar(gSASc, pSASD, "FLAG_APPR", "") Then GoTo BEFORE_EXIT
   End If

   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   
   If mFlagCopy Then
      If Not SASDAddVar(gSASc, pSASD, "SRH_OPTION", "C") Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "RENT_ID", gRENT_ID) Then GoTo BEFORE_EXIT
   Else
      If Not SASDAddVar(gSASc, pSASD, "SRH_OPTION", "S") Then GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "ORG_CENTER", gUser.Org_Center) Then GoTo BEFORE_EXIT

   ' Call Service
   If Not CallService(gSASc, "E2_LstRentNum", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
    If Not SASDShow_Return_Get(gSASc, rcode) Then GoTo BEFORE_EXIT

   'Output Data
   lngRowCount = SASDGetValue(gSASc, rcode, "ROW_COUNT")
   lngColCount = SASDGetValue(gSASc, rcode, "COL_COUNT")
   ReDim pDataReturn(lngColCount - 1) As String
   If mRentType = RENT_TYPE_R Then
      ReDim pData(CONST_R_COL_COUNT - 1) As String
   Else
      ReDim pData(CONST_M_COL_COUNT - 1) As String
   End If
   
   For i = 0 To lngRowCount - 1
      Call GetData_Record_Array(gSASc, rcode, pDataReturn, i)


      If mRentType = RENT_TYPE_R Then
         pData(CONST_R_DOC_NO) = pDataReturn(CONST_SER_DOC_NO)
         pData(CONST_R_DOC_DATE) = ThaiDate(pDataReturn(CONST_SER_DOC_DATE))
         pData(CONST_R_RENTER_NAME) = pDataReturn(CONST_SER_RENTER_NAME)
         pData(CONST_R_RENT_ORG_NAME) = pDataReturn(CONST_SER_RENT_ORG_NAME)
         pData(CONST_R_APPR_ORG_NAME) = pDataReturn(CONST_SER_APPR_ORG_NAME)
         pData(CONST_R_RENT_ID) = pDataReturn(CONST_SER_RENT_ID)
         pData(CONST_R_RENTER_ID) = pDataReturn(CONST_SER_RENTER_ID)
         pData(CONST_R_RENTER_NAME) = pDataReturn(CONST_SER_RENTER_NAME)
         pData(CONST_R_RENT_ORG_ID) = pDataReturn(CONST_SER_RENT_ORG_ID)
         pData(CONST_R_RENT_ORG_CODE) = pDataReturn(CONST_SER_RENT_ORG_CODE)
         pData(CONST_R_FLAG_APPR) = pDataReturn(CONST_SER_FLAG_APPR)
      Else
         pData(CONST_M_DOC_NO) = pDataReturn(CONST_SER_DOC_NO)
         pData(CONST_M_DOC_DATE) = ThaiDate(pDataReturn(CONST_SER_DOC_DATE))
         pData(CONST_M_RENT_ORG_NAME) = pDataReturn(CONST_SER_RENT_ORG_NAME)
         pData(CONST_M_APPR_ORG_NAME) = pDataReturn(CONST_SER_RENT_ORG_NAME)
         pData(CONST_M_RENT_ID) = pDataReturn(CONST_SER_RENT_ID)
         pData(CONST_M_RENT_ORG_ID) = pDataReturn(CONST_SER_RENT_ORG_ID)
         pData(CONST_M_RENT_ORG_CODE) = pDataReturn(CONST_SER_RENT_ORG_CODE)
         pData(CONST_M_FLAG_APPR) = pDataReturn(CONST_SER_FLAG_APPR)
      End If
      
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

   If mskOrg(0).Text = gConstOrgFormat Then
      Call GetResMsg(0, GetMsg(Missing_Data), Label4.Caption, vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      mskOrg(0).SetFocus
      GoTo BEFORE_EXIT
   End If

   If mskOrg(0).Text <> gConstOrgFormat Then
      If mskOrg(1).Text = gConstOrgFormat Then
         mskOrg(1).Text = mskOrg(0).Text
         txtOrg(1).Text = txtOrg(0).Text
      End If
   End If
      
   If Not Validate_Date(mskDate(0).Text, False, , "วันที่จัดทำ", , False) Then
      mLock.UnlockUI
      mskDate(0).SetFocus
      GoTo BEFORE_EXIT
   End If
      
   If Not Validate_Date(mskDate(1).Text, False, , "ถึง", , False) Then
      mLock.UnlockUI
      mskDate(1).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not ValidateDateFromTo(mskDate(0).Text, mskDate(1).Text, "วันที่จัดทำ", " ถึง ", False, False) Then
      mLock.UnlockUI
      mskDate(0).SetFocus
      GoTo BEFORE_EXIT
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
       If mRentType = RENT_TYPE_R Then
         mDocNo = mArray.data(GridRent1.RowIndex(GridRent1.row), CONST_R_DOC_NO)
         mRentID = mArray.data(GridRent1.RowIndex(GridRent1.row), CONST_R_RENT_ID)
         mRentDate = mArray.data(GridRent1.RowIndex(GridRent1.row), CONST_R_DOC_DATE)
      Else
         mDocNo = mArray.data(GridRent1.RowIndex(GridRent1.row), CONST_M_DOC_NO)
         mRentID = mArray.data(GridRent1.RowIndex(GridRent1.row), CONST_M_RENT_ID)
         mRentDate = mArray.data(GridRent1.RowIndex(GridRent1.row), CONST_M_DOC_DATE)
      End If
      m_Cancel = False
      Unload Me
   End If

   MyChooseClick = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MyChooseClick")
   Err.Raise gErrhandler.LastErrNo, "MyChooseClick", gErrhandler.LastErrMsg
End Function

