VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS282 
   BackColor       =   &H80000014&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   6420
   ClientLeft      =   105
   ClientTop       =   675
   ClientWidth     =   10485
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6420
   ScaleWidth      =   10485
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdEnd 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   9105
      TabIndex        =   12
      Top             =   6000
      Width           =   1230
   End
   Begin VB.CommandButton cmdChoose 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   45
      TabIndex        =   11
      Top             =   6000
      Width           =   1230
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   1875
      Left            =   45
      TabIndex        =   15
      Top             =   0
      Width           =   10395
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   3
         Left            =   4680
         Style           =   1  'Graphical
         TabIndex        =   28
         TabStop         =   0   'False
         Top             =   1365
         Width           =   375
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   2
         Left            =   2655
         Style           =   1  'Graphical
         TabIndex        =   25
         TabStop         =   0   'False
         Top             =   1365
         Width           =   375
      End
      Begin VB.CommandButton cmdOrg 
         Caption         =   "..."
         Height          =   300
         Index           =   1
         Left            =   6030
         Style           =   1  'Graphical
         TabIndex        =   20
         TabStop         =   0   'False
         Top             =   285
         Width           =   315
      End
      Begin VB.CommandButton cmdOrg 
         Caption         =   "..."
         Height          =   300
         Index           =   0
         Left            =   2070
         Style           =   1  'Graphical
         TabIndex        =   19
         TabStop         =   0   'False
         Top             =   285
         Width           =   315
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   1
         Left            =   4680
         Style           =   1  'Graphical
         TabIndex        =   14
         TabStop         =   0   'False
         Top             =   1005
         Width           =   375
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   0
         Left            =   2655
         Style           =   1  'Graphical
         TabIndex        =   13
         TabStop         =   0   'False
         Top             =   1005
         Width           =   375
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   300
         Left            =   8850
         TabIndex        =   8
         Top             =   270
         Width           =   1335
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   300
         Left            =   8850
         TabIndex        =   9
         Top             =   645
         Width           =   1335
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   0
         Left            =   1425
         TabIndex        =   4
         Top             =   1005
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtDoc_no 
         Height          =   315
         Left            =   1425
         TabIndex        =   2
         Top             =   645
         Width           =   3285
         _ExtentX        =   5794
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   40
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
         Id              =   ""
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
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   1
         Left            =   3450
         TabIndex        =   5
         Top             =   990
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
         Left            =   6390
         TabIndex        =   21
         TabStop         =   0   'False
         Top             =   285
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
         Left            =   2430
         TabIndex        =   22
         TabStop         =   0   'False
         Top             =   285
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
         Left            =   1425
         TabIndex        =   0
         Top             =   285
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
         Left            =   5355
         TabIndex        =   1
         Top             =   285
         Width           =   630
         _ExtentX        =   1111
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   2
         Left            =   1425
         TabIndex        =   6
         Top             =   1365
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtInstallNo 
         Height          =   315
         Left            =   5355
         TabIndex        =   3
         Top             =   645
         Width           =   795
         _ExtentX        =   1402
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         InputStyle      =   1
         MaxValue        =   99
         MaxLength       =   2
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
         Index           =   3
         Left            =   3450
         TabIndex        =   7
         Top             =   1365
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin VB.Label Label6 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   3180
         TabIndex        =   29
         Top             =   1365
         Width           =   180
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "วันที่ส่งฝ่ายบัญชี"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   4
         Left            =   90
         TabIndex        =   27
         Top             =   1365
         Width           =   1305
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "งวดที่"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   5
         Left            =   4890
         TabIndex        =   26
         Top             =   645
         Width           =   375
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ถึง"
         Height          =   195
         Left            =   5085
         TabIndex        =   24
         Top             =   285
         Width           =   180
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ศูนย์เครื่องจักรกล"
         Height          =   195
         Left            =   135
         TabIndex        =   23
         Top             =   285
         Width           =   1260
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   3180
         TabIndex        =   18
         Top             =   1005
         Width           =   180
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่จัดทำ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   705
         TabIndex        =   17
         Top             =   1035
         Width           =   690
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "เลขที่สัญญาเช่า"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   0
         Left            =   345
         TabIndex        =   16
         Top             =   645
         Width           =   1050
      End
   End
   Begin GridEX20.GridEX GridRent1 
      Height          =   4065
      Left            =   45
      TabIndex        =   10
      Top             =   1905
      Width           =   10395
      _ExtentX        =   18336
      _ExtentY        =   7170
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
      IntProp7        =   0
      ColumnsCount    =   5
      Column(1)       =   "frmEMSS282.frx":0000
      Column(2)       =   "frmEMSS282.frx":0164
      Column(3)       =   "frmEMSS282.frx":0288
      Column(4)       =   "frmEMSS282.frx":03A4
      Column(5)       =   "frmEMSS282.frx":04D0
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS282.frx":05E4
      FormatStyle(2)  =   "frmEMSS282.frx":0740
      FormatStyle(3)  =   "frmEMSS282.frx":07F0
      FormatStyle(4)  =   "frmEMSS282.frx":08A4
      FormatStyle(5)  =   "frmEMSS282.frx":097C
      FormatStyle(6)  =   "frmEMSS282.frx":0A34
      ImageCount      =   0
      PrinterProperties=   "frmEMSS282.frx":0B14
   End
End
Attribute VB_Name = "frmEMSS282"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS282"
Private Const SCREEN_ID = "EMSS282"
Private Const TITLE_NAME = "ค้นหาสัญญาเช่าเครื่องจักรกล"
Private mGridEX As CGridEX
Private mArray As CgrdArray
Private BUDGET_EQUIP_TYPE As String

Private Const CD_DOC_DATE_FROM = 0
Private Const CD_DOC_DATE_TO = 1
Private Const CD_SEND_DATE_FROM = 2
Private Const CD_SEND_DATE_TO = 3
Private Const CO_ORG_CODE_FROM = 0
Private Const CO_ORG_CODE_TO = 1


Private Const CONST_COL_COUNT = 17
Private Const CONST_DOC_NO = 0
Private Const CONST_INSTAL_NO = 1
Private Const CONST_ADJ_RENT_NO = 2
Private Const CONST_DOC_DATE = 3
Private Const CONST_SEND_DATE = 4
Private Const CONST_RENTER_NAME = 5
Private Const CONST_RENT_ORG_NAME = 6
Private Const CONST_APPR_ORG_NAME = 7
Private Const CONST_INSTAL_ID = 8
Private Const CONST_RENTER_TYPE = 9
Private Const CONST_RENTER_CODE = 10
Private Const CONST_RENTER_FIRST_NAME = 11
Private Const CONST_RENT_ORG_FULLCODE = 12
Private Const CONST_SIGN_RENTER_NAME = 13
Private Const CONST_SIGN_RENTER_POS = 14
Private Const CONST_SIGN_LESSOR_NAME = 15
Private Const CONST_SIGN_LESSOR_POS = 16


Private m_Cancel As Boolean
Private mDoc_no As String
Private mSenderDate As String
Private mInstal_id As String
Private mInstalNo As String
Private mRenterType As String
Private mRenterCode As String
Private mRenterFirstName As String
Private mRentOrgName As String
Private mRentOrgCode As String
Private mSignRenterPos As String
Private mSignRenterName As String
Private mSignLessorPos As String
Private mSignLessorName As String
Private mDefaultOrg As Boolean

Public Property Get SENDER_DATE() As String
   SENDER_DATE = mSenderDate
End Property
Public Property Get RENTER_TYPE() As String
   RENTER_TYPE = mRenterType
End Property

Public Property Get SIGN_RENTER_POS() As String
   SIGN_RENTER_POS = mSignRenterPos
End Property

Public Property Get SIGN_RENTER_NAME() As String
   SIGN_RENTER_NAME = mSignRenterName
End Property

Public Property Get SIGN_LESSOR_POS() As String
   SIGN_LESSOR_POS = mSignLessorPos
End Property

Public Property Get SIGN_LESSOR_NAME() As String
   SIGN_LESSOR_NAME = mSignLessorName
End Property

Public Property Get INSTAL_NO() As String
   INSTAL_NO = mInstalNo
End Property

Public Property Get RENTER_CODE() As String
   RENTER_CODE = mRenterCode
End Property


Public Property Get RENT_ORG_CODE() As String
   RENT_ORG_CODE = mRentOrgCode
End Property


Public Property Get RENT_ORG_NAME() As String
   RENT_ORG_NAME = mRentOrgName
End Property

Public Property Get SelectCancel() As Boolean
   SelectCancel = m_Cancel
End Property
Public Property Get DOC_NO() As String
   DOC_NO = mDoc_no
End Property
Public Property Get INSTAL_ID() As String
   INSTAL_ID = mInstal_id
End Property

Public Property Get RENTER_TITLE_NAME() As String
   RENTER_TITLE_NAME = mInstal_id
End Property

Public Property Get RENTER_FIRST_NAME() As String
   RENTER_FIRST_NAME = mRenterFirstName
End Property

Public Property Let DEFAULT_ORG(value As Boolean)
   mDefaultOrg = value
End Property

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
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim frm As frmEMSS229
   Dim sData As String

   Set frm = New frmEMSS229
  
   Load frm
   frm.Show vbModal
   
   If Not frm.SelectCancel Then
      sData = frm.gORG_CODE & frm.gORG_SUBCODE
      mskOrg(Index).Text = Format_Org(sData)
      txtOrg(Index).Text = frm.gORG_NAME
   End If
   mLock.UnlockUI
   If mskOrg(Index).Enabled Then mskOrg(Index).SetFocus
   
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

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not ValidateData Then GoTo BEFORE_EXIT
   If Not LoadData Then mArray.Clear: mGridEX.DataClear: mLock.UnlockUI: txtDoc_no.SetFocus: GoTo BEFORE_EXIT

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



Private Sub SetSelectApprorg()
On Error GoTo ErrHandle

  
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetSelectApprorg")
   Err.Raise gErrhandler.LastErrNo, "SetSelectApprorg", gErrhandler.LastErrMsg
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
   Call initGrid
   m_Cancel = True
   cmdChoose.Enabled = False
   BUDGET_EQUIP_TYPE = gSelectBudget
   With cmdDate
      .Item(0).Picture = LoadResPicture("CALENDAR", 0)
      .Item(1).Picture = LoadResPicture("CALENDAR", 0)
      .Item(2).Picture = LoadResPicture("CALENDAR", 0)
      .Item(3).Picture = LoadResPicture("CALENDAR", 0)
   End With

   Call SetSelectApprorg
   
   If mDefaultOrg Then
      mskOrg(0).Enabled = False
      cmdOrg(0).Enabled = False
      mskOrg(1).Enabled = False
      cmdOrg(1).Enabled = False
      
      mskOrg(0).Text = Format_Org(gUser.ORG_FULLCODE)
      txtOrg(0).Text = gUser.Org_Name
      mskOrg(1).Text = Format_Org(gUser.ORG_FULLCODE)
      txtOrg(1).Text = gUser.Org_Name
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
Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control
            
   If Not mDefaultOrg Then
      For Each obj In Me
         If TypeOf obj Is SmartTextBox Then
            obj.Text = ""
         End If
         If TypeOf obj Is MaskEdBox Then
            obj.Text = ClearMskEd(obj)
         End If
      Next
   Else
      txtDoc_no.Text = ""
      txtInstallNo.Text = ""
      mskDate(0).Text = gConstMskDate
      mskDate(1).Text = gConstMskDate
      mskDate(2).Text = gConstMskDate
      mskDate(3).Text = gConstMskDate
   End If

   mArray.Clear
   mGridEX.Rebind
   cmdChoose.Enabled = False
Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub
Private Sub Form_Unload(CANCEL As Integer)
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
   Me.Hide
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

Private Sub mskDate_Change(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   mArray.Clear
   mGridEX.Rebind
   cmdChoose.Enabled = False
      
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

Private Sub mskOrg_Change(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   txtOrg(Index).Text = ""
   
   mArray.Clear
   mGridEX.Rebind
   cmdChoose.Enabled = False
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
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

Private Sub mskOrg_KeyPress(Index As Integer, KeyAscii As Integer)
On Error GoTo ErrHandle
Dim orgCode As String
Dim orgName As String
Dim OrgID As String
Dim orgSubCode As String
   
   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   If Not getOrg(orgCode, orgSubCode, OrgID, orgName, mskOrg(Index)) Then GoTo BEFORE_EXIT
   
   mskOrg(Index).Text = Format_Org(orgCode & orgSubCode)
   txtOrg(Index).Text = orgName
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_KeyPress")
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
   cmdChoose.Enabled = False
   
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
Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

Call Grid_Init_Default(GridRent1, False, True, True)

Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่สัญญาเช่า", 2, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "งวดที่", 2, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขอแก้ไขค่าเช่าครั้งที่", 4, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่จัดทำ", 2, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ส่งฝ่ายบัญชี", 2, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้เช่า", 3, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ศูนย์เรื่องจักรกลผู้ให้เช่า", 3, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ศูนย์เรื่องจักรกลที่อนุมัติ", 3, jgexAlignLeft)


m_TotalWidth = 18

Call CrateGrid(GridRent1, m_GXColumns, m_TotalWidth)

Call mArray.init(CONST_COL_COUNT)
Call mGridEX.InitObject(GridRent1, mArray, , False)
GridRent1.Columns(CONST_ADJ_RENT_NO + 1).Width = 1500
GridRent1.Columns(CONST_INSTAL_NO + 1).Width = 650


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
Dim sDOC_NO As String
Dim sDateFrom As String
Dim sDateTo As String
Dim i As Long
Dim cls As clsPipeData
Dim RowCount As Long
Dim rentOrgFrom As String
Dim rentOrgTo As String
   LoadData = False

  
   pSASD = gSASc.SASDAlloc
   mArray.Clear
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT



   'input Data
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", BUDGET_EQUIP_TYPE) Then GoTo BEFORE_EXIT
   
   rentOrgFrom = Replace(Format_Org(mskOrg(CO_ORG_CODE_FROM).Text, False), "_", "")
   rentOrgTo = Replace(Format_Org(mskOrg(CO_ORG_CODE_TO).Text, False), "_", "")
   If Not SASDAddVar(gSASc, pSASD, "RENT_ORG_FROM", rentOrgFrom) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "RENT_ORG_TO", rentOrgTo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "DOC_NO", Trim$(txtDoc_no.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "INSTAL_NO", Trim$(txtInstallNo.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "DOC_DATE_FROM", DateDMY2YMD(mskDate(CD_DOC_DATE_FROM))) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "DOC_DATE_TO", DateDMY2YMD(mskDate(CD_DOC_DATE_TO))) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "SEND_DATE_FROM", DateDMY2YMD(mskDate(CD_SEND_DATE_FROM))) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "SEND_DATE_TO", DateDMY2YMD(mskDate(CD_SEND_DATE_TO))) Then GoTo BEFORE_EXIT


   If Not CallService(gSASc, "E2_LstInstalRent", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION + 100, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
 
 

   
   If Not SASDShow_Return_Get(gSASc, rcode) Then GoTo BEFORE_EXIT

  

   sData = SASDGetValue(gSASc, rcode, "ROW_COUNT")
   RowCount = val(sData)
   If RowCount < 1 Then GoTo BEFORE_EXIT
   
   ReDim pData(CONST_COL_COUNT - 1) As String
   
   Set cls = New clsPipeData


   If Not cls.init(gSASc, ColumnPipe, RowCount, CONST_COL_COUNT, rcode) Then GoTo BEFORE_EXIT

   Call cls.SetValue(CONST_DOC_NO, "DOC_NO")
   Call cls.SetValue(CONST_INSTAL_ID, "INSTAL_ID")
   Call cls.SetValue(CONST_INSTAL_NO, "INSTAL_NO")
   Call cls.SetValue(CONST_ADJ_RENT_NO, "ADJ_RENT_NO")
   Call cls.SetValue(CONST_DOC_DATE, "DOC_DATE")
   Call cls.SetValue(CONST_SEND_DATE, "SEND_DATE")
   Call cls.SetValue(CONST_RENTER_NAME, "RENTER_NAME")
   Call cls.SetValue(CONST_RENT_ORG_NAME, "RENT_ORG_NAME")
   Call cls.SetValue(CONST_APPR_ORG_NAME, "APPR_ORG_NAME")

   Call cls.SetValue(CONST_RENTER_TYPE, "RENTER_TYPE")
   Call cls.SetValue(CONST_RENTER_CODE, "RENTER_CODE")
   Call cls.SetValue(CONST_RENTER_FIRST_NAME, "RENTER_FIRST_NAME")
   Call cls.SetValue(CONST_RENT_ORG_FULLCODE, "RENT_ORG_CODE")

   Call cls.SetValue(CONST_SIGN_RENTER_NAME, "SIGN_RENTER_NAME")
   Call cls.SetValue(CONST_SIGN_RENTER_POS, "SIGN_RENTER_POS")
   Call cls.SetValue(CONST_SIGN_LESSOR_NAME, "SIGN_LESSOR_NAME")
   Call cls.SetValue(CONST_SIGN_LESSOR_POS, "SIGN_LESSOR_POS")


   For i = 1 To RowCount
      pData(CONST_DOC_NO) = cls.GetValue(CONST_DOC_NO)
      pData(CONST_INSTAL_ID) = cls.GetValue(CONST_INSTAL_ID)
      pData(CONST_ADJ_RENT_NO) = cls.GetValue(CONST_ADJ_RENT_NO)
      pData(CONST_INSTAL_NO) = cls.GetValue(CONST_INSTAL_NO)
      pData(CONST_DOC_DATE) = ThaiDate(cls.GetValue(CONST_DOC_DATE))
      pData(CONST_SEND_DATE) = ThaiDate(cls.GetValue(CONST_SEND_DATE))
      pData(CONST_RENTER_NAME) = cls.GetValue(CONST_RENTER_NAME)
      pData(CONST_RENT_ORG_NAME) = cls.GetValue(CONST_RENT_ORG_NAME)
      pData(CONST_APPR_ORG_NAME) = cls.GetValue(CONST_APPR_ORG_NAME)
      
      pData(CONST_RENTER_TYPE) = cls.GetValue(CONST_RENTER_TYPE)
      pData(CONST_RENTER_CODE) = cls.GetValue(CONST_RENTER_CODE)
      pData(CONST_RENTER_FIRST_NAME) = cls.GetValue(CONST_RENTER_FIRST_NAME)
      pData(CONST_RENT_ORG_FULLCODE) = cls.GetValue(CONST_RENT_ORG_FULLCODE)
      
      pData(CONST_SIGN_RENTER_NAME) = cls.GetValue(CONST_SIGN_RENTER_NAME)
      pData(CONST_SIGN_RENTER_POS) = cls.GetValue(CONST_SIGN_RENTER_POS)
      pData(CONST_SIGN_LESSOR_NAME) = cls.GetValue(CONST_SIGN_LESSOR_NAME)
      pData(CONST_SIGN_LESSOR_POS) = cls.GetValue(CONST_SIGN_LESSOR_POS)
      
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

   If mskOrg(CO_ORG_CODE_FROM).Text = gConstOrgFormat And Trim$(txtDoc_no.Text) = "" And _
      txtInstallNo.Text = "" And mskDate(CD_DOC_DATE_FROM).Text = gConstMskDate And _
      mskDate(CD_SEND_DATE_FROM).Text = gConstMskDate Then
      Call GetResMsg(0, GetMsg(Require_Condition), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      mskOrg(CO_ORG_CODE_FROM).SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not CheckOrgFromTo(mskOrg(CO_ORG_CODE_FROM).Text, mskOrg(CO_ORG_CODE_TO).Text, " ศูนย์เครื่องจักรกล ", " ศูนย์เครื่องจักรกล (ถึง)") Then
      mLock.UnlockUI
      mskOrg(CO_ORG_CODE_FROM).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   

   
   If mskDate(CD_DOC_DATE_FROM).Text <> gConstMskDate And mskDate(CD_DOC_DATE_TO).Text <> gConstMskDate Then
      If Not CheckDateFromTo(mskDate(CD_DOC_DATE_FROM).Text, mskDate(CD_DOC_DATE_TO).Text, " วันที่จัดทำ ", " วันที่จัดทำ (ถึง) ") Then
         mLock.UnlockUI
         mskDate(CD_DOC_DATE_FROM).SetFocus
         GoTo BEFORE_EXIT
      End If
   ElseIf mskDate(CD_DOC_DATE_FROM).Text <> gConstMskDate Then
      If Not Validate_Date_MaskEd(mskDate(CD_DOC_DATE_FROM), "วันที่จัดทำ", True) Then
         mLock.UnlockUI
         mskDate(CD_DOC_DATE_FROM).SetFocus
         GoTo BEFORE_EXIT
      End If
   ElseIf mskDate(CD_DOC_DATE_TO).Text <> gConstMskDate Then
      If Not Validate_Date_MaskEd(mskDate(CD_DOC_DATE_TO), "วันที่จัดทำ (ถึง)", True) Then
         mLock.UnlockUI
         mskDate(CD_DOC_DATE_TO).SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   
   If mskDate(CD_SEND_DATE_FROM).Text <> gConstMskDate And mskDate(CD_SEND_DATE_TO).Text <> gConstMskDate Then
      If Not CheckDateFromTo(mskDate(CD_SEND_DATE_FROM).Text, mskDate(CD_SEND_DATE_TO).Text, " วันที่ส่งฝ่ายบัญชี ", " วันที่ส่งฝ่ายบัญชี (ถึง)") Then
         mLock.UnlockUI
         mskDate(CD_SEND_DATE_FROM).SetFocus
         GoTo BEFORE_EXIT
      End If
   ElseIf mskDate(CD_SEND_DATE_FROM).Text <> gConstMskDate Then
      If Not Validate_Date_MaskEd(mskDate(CD_SEND_DATE_FROM), "วันที่ส่งฝ่ายบัญชี", True) Then
         mLock.UnlockUI
         mskDate(CD_SEND_DATE_FROM).SetFocus
         GoTo BEFORE_EXIT
      End If
   ElseIf mskDate(CD_SEND_DATE_TO).Text <> gConstMskDate Then
      If Not Validate_Date_MaskEd(mskDate(CD_SEND_DATE_TO), "วันที่ส่งฝ่ายบัญชี (ถึง)", True) Then
         mLock.UnlockUI
         mskDate(CD_SEND_DATE_TO).SetFocus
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
   Dim row As Long
   
   
   row = GridRent1.row
   If mArray.ItemCount <> 0 Then
      m_Cancel = False
      mDoc_no = mArray(row, CONST_DOC_NO)
      mInstal_id = mArray(row, CONST_INSTAL_ID)
      mInstalNo = mArray(row, CONST_INSTAL_NO)
      mRenterType = mArray(row, CONST_RENTER_TYPE)
      mRenterCode = mArray(row, CONST_RENTER_CODE)
      mRenterFirstName = mArray(row, CONST_RENTER_NAME)
      mRentOrgName = mArray(row, CONST_RENT_ORG_NAME)
      mRentOrgCode = mArray(row, CONST_RENTER_CODE)
      mSignRenterName = mArray(row, CONST_SIGN_RENTER_NAME)
      mSignRenterPos = mArray(row, CONST_SIGN_RENTER_POS)
      mSignLessorName = mArray(row, CONST_SIGN_LESSOR_NAME)
      mSignLessorPos = mArray(row, CONST_SIGN_LESSOR_POS)
      mSenderDate = mArray(row, CONST_SEND_DATE)
      mRentOrgCode = mArray(row, CONST_RENT_ORG_FULLCODE)
      Me.Hide
   End If

   MyChooseClick = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MyChooseClick")
   Err.Raise gErrhandler.LastErrNo, "MyChooseClick", gErrhandler.LastErrMsg
End Function

Private Sub txtInstallNo_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
 mArray.Clear
   mGridEX.Rebind
   cmdChoose.Enabled = False
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtInstallNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

