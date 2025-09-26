VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.UserControl uRptACCR327 
   BackColor       =   &H00FFFFFF&
   ClientHeight    =   2370
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   5775
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   222
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LockControls    =   -1  'True
   ScaleHeight     =   2370
   ScaleWidth      =   5775
   Begin VB.Frame fraACCR327 
      BackColor       =   &H00C0FFFF&
      Height          =   2355
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   5745
      Begin VB.CommandButton cmdDate 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Index           =   1
         Left            =   4380
         Style           =   1  'Graphical
         TabIndex        =   14
         TabStop         =   0   'False
         Top             =   1327
         Width           =   375
      End
      Begin VB.CommandButton cmdDate 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Index           =   0
         Left            =   2280
         Style           =   1  'Graphical
         TabIndex        =   13
         TabStop         =   0   'False
         Top             =   1327
         Width           =   375
      End
      Begin VB.ComboBox cboType 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   1080
         Style           =   2  'Dropdown List
         TabIndex        =   7
         Top             =   480
         Width           =   1575
      End
      Begin VB.CommandButton cmdOrgLookup 
         Caption         =   "..."
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   1890
         TabIndex        =   1
         Top             =   900
         Width           =   375
      End
      Begin EMS.SmartTextBox txtOrgName 
         Height          =   315
         Left            =   2310
         TabIndex        =   2
         TabStop         =   0   'False
         Top             =   900
         Width           =   2610
         _ExtentX        =   4604
         _ExtentY        =   556
         BackColor       =   14737632
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         MaxValue        =   0
         MaxLength       =   0
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   "ศูนย์สร้างทางลำปาง"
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
      Begin MSMask.MaskEdBox mskOrgCode 
         Height          =   315
         Left            =   1080
         TabIndex        =   3
         Top             =   900
         Width           =   780
         _ExtentX        =   1376
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtBudgetYear 
         Height          =   315
         Left            =   1080
         TabIndex        =   5
         Top             =   1740
         Width           =   1005
         _ExtentX        =   1773
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         InputStyle      =   1
         MaxValue        =   0
         MaxLength       =   4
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
         Height          =   315
         Index           =   0
         Left            =   1080
         TabIndex        =   9
         Top             =   1320
         Width           =   1170
         _ExtentX        =   2064
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   315
         Index           =   1
         Left            =   3165
         TabIndex        =   10
         Top             =   1320
         Width           =   1185
         _ExtentX        =   2090
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin VB.Label lblTo 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   2895
         TabIndex        =   12
         Top             =   1380
         Width           =   180
      End
      Begin VB.Label lblDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   690
         TabIndex        =   11
         Top             =   1380
         Width           =   315
      End
      Begin VB.Label lblType 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ประเภท"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   450
         TabIndex        =   8
         Top             =   510
         Width           =   555
      End
      Begin VB.Label lblBudgetYear 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ปีงบประมาณ"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   135
         TabIndex        =   6
         Top             =   1800
         Width           =   870
      End
      Begin VB.Label lblOrg 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00C0FFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "หน่วยงาน"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   315
         TabIndex        =   4
         Top             =   960
         Width           =   690
      End
   End
End
Attribute VB_Name = "uRptACCR327"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME = "uRptACCR327"
Private mLock       As clsLockUI

Private mOrgId      As String
Private mOrgCode    As String
Private mOrgName    As String
Private mDateFr     As String
Private mDateTo     As String
Private mRefType    As String
Private mBudgetYear As String
Private mCboIndex As Integer
Private mOrgCenter  As String

Public Property Let P_ORG_CENTER(pValue As String)
   mOrgCenter = pValue
End Property

Public Property Get P_ORG_CODE() As String
   P_ORG_CODE = mskOrgCode.Text
End Property

Public Property Let P_ORG_CODE(pValue As String)
   mOrgCode = pValue
   If Not Me Is Nothing Then
      mskOrgCode.Text = Format_OrgAddress(mOrgCode)
   End If
End Property

Public Property Let P_CBO_INDEX(pValue As Integer)
   mCboIndex = pValue
   If Not Me Is Nothing Then
      cboType.listindex = mCboIndex
   End If
End Property

Public Property Get P_ORG_NAME() As String
   P_ORG_NAME = txtOrgName.Text
End Property

Public Property Let P_ORG_NAME(pValue As String)
   mOrgName = pValue
   If Not Me Is Nothing Then
      txtOrgName.Text = mOrgName
   End If
End Property

Public Property Let Visible(pValue As Boolean)
   fraACCR327.Visible = pValue
End Property

Public Property Get P_BUDGET_YEAR() As String
   P_BUDGET_YEAR = txtBudgetYear.Text
End Property

Public Property Let P_BUDGET_YEAR(pValue As String)
   mBudgetYear = pValue
   If Not Me Is Nothing Then
      txtBudgetYear.Text = mBudgetYear
   End If
End Property

Public Property Get P_DATE_FR() As String
   P_DATE_FR = DateDMY2YMD(mskDate(0).Text)
End Property

Public Property Let P_DATE_FR(pValue As String)
   mDateFr = pValue
   If Not Me Is Nothing Then
      mskDate(0).Text = mDateFr
   Else
      mskDate(0).Text = gConstMskDate
   End If
End Property

Public Property Get P_DATE_TO() As String
   P_DATE_TO = DateDMY2YMD(mskDate(1).Text)
End Property

Public Property Let P_DATE_TO(pValue As String)
   mDateTo = pValue
   If Not Me Is Nothing Then
      mskDate(1).Text = mDateTo
   Else
      mskDate(1).Text = gConstMskDate
   End If
End Property

Public Property Get P_ORG_ID() As String
   P_ORG_ID = mskOrgCode.tag
End Property

Public Property Let P_ORG_ID(pValue As String)
   mOrgId = pValue
   If Not Me Is Nothing Then
      mskOrgCode.tag = mOrgId
   End If
End Property

Public Property Get P_REF_TYPE() As String
   P_REF_TYPE = mRefType
End Property

Public Property Set gClsLockUI(pValue As clsLockUI)
   Set mLock = pValue
End Property


Public Sub InitUsercontrolStyle()
   On Error GoTo ErrHandle
   Dim ctrl As control
   
   For Each ctrl In UserControl
      If TypeOf ctrl Is CommandButton Then
         ctrl.MousePointer = 99
         ctrl.MouseIcon = LoadResPicture(102, vbResIcon)
      End If
   Next ctrl
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Init_Usercontrol_Style")
   Err.Raise gErrhandler.LastErrNo, "Init_Usercontrol_Style", gErrhandler.LastErrMsg
End Sub

Private Sub InitControlsProperty()
   On Error GoTo ErrHandle
   Dim index As Integer

   Call SetCtrlProperty(cboType, index)
   Call SetCtrlProperty(mskOrgCode, index)
   Call SetCtrlProperty(cmdOrgLookup, index)
   Call SetSmartTextBoxProperty(txtOrgName, index, True)

   Call SetCtrlProperty(mskDate(0), index)
   Call SetCtrlProperty(cmdDate(0), index)
   
   Call SetCtrlProperty(mskDate(1), index)
   Call SetCtrlProperty(cmdDate(1), index)
   
   Call SetSmartTextBoxProperty(txtBudgetYear, index, , eNumberOnly, 4, Align_Center)
     
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetControlsProperty")
   Err.Raise gErrhandler.LastErrNo, "SetControlsProperty", gErrhandler.LastErrMsg
End Sub

Public Function ValidateCondition()
   On Error GoTo ErrHandle
   Dim eERR As Enum_ErrorType
   
   If Not Global_Validate_OrgCode(mskOrgCode, txtOrgName, "หน่วยงาน", True) Then
      mLock.UnlockUI
      mskOrgCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Len(txtBudgetYear.Text) <> 4 Then
      mLock.UnlockUI
      If Len(txtBudgetYear.Text) = 0 Then
         Call GetResMsg(0, GetMsg(Missing_Data, "ปีงบประมาณ", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      ElseIf Len(txtBudgetYear.Text) <> 4 Then
         Call GetResMsg(0, GetMsg(Invalid_Lenght, "ปีงบประมาณ", "4"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      End If
      txtBudgetYear.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date_FromTo(mskDate(0), mskDate(1), "วันที่จาก", "วันที่ถึง", True, False, , eERR) Then
      mLock.UnlockUI
      Select Case eERR
         Case Enum_ErrorType.ERR_TYPE_FROM
            mskDate(0).SetFocus
            
         Case Enum_ErrorType.ERR_TYPE_TO
            mskDate(1).SetFocus
            
      End Select
      GoTo BEFORE_EXIT
   End If
   
   ValidateCondition = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadComboItems")
   Err.Raise gErrhandler.LastErrNo, "LoadComboItems", gErrhandler.LastErrMsg
End Function

Private Sub LoadComboItems()
   On Error GoTo ErrHandle

   cboType.Clear
   cboType.AddItem "ทั้งหมด"
   cboType.AddItem "นำส่งรายได้"
   cboType.AddItem "นำส่งเบิกเกินส่งคืน"
   
   cboType.listindex = 0

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadComboItems")
   Err.Raise gErrhandler.LastErrNo, "LoadComboItems", gErrhandler.LastErrMsg
End Sub

Private Sub mskDate_GotFocus(index As Integer)
   Call SetHighLightMaskEdBox(mskDate(index))
End Sub

Private Sub mskOrgCode_Change()
   txtOrgName.Text = ""
   mskOrgCode.tag = ""
End Sub

Private Sub mskOrgCode_GotFocus()
   Call SetHighLightMaskEdBox(mskOrgCode)
End Sub

Private Sub mskOrgCode_KeyPress(KeyAscii As Integer)
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If KeyAscii = 13 Then
      If Not Global_Validate_OrgCode(mskOrgCode, txtOrgName, "หน่วยงาน", True) Then
         mLock.UnlockUI
         mskOrgCode.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub UserControl_Initialize()
   Set mLock = New clsLockUI
   mskOrgCode.Mask = "###-##"
   txtBudgetYear.Text = ""
   mskOrgCode.Text = gConstOrgAddressFormat
   txtOrgName.Text = ""
   mRefType = "1"
   
   If mOrgCenter = "Y" Then
      mskOrgCode.Enabled = False
      cmdOrgLookup.Enabled = False
   End If
   
   Call InitControlsProperty
   Call InitUsercontrolStyle
   Call LoadComboItems
End Sub

Private Sub UserControl_Resize()
   If UserControl.Width > 5775 Then
      UserControl.Width = 5775
   End If
   If UserControl.Height > 2355 Then
      UserControl.Height = 2355
   End If
End Sub

Private Sub UserControl_Terminate()
   Set mLock = Nothing
End Sub

Private Sub cboType_Change()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   mRefType = cboType.listindex + 1
   
BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboType_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboType_Click()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   mRefType = cboType.listindex + 1
   
BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboType_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDate_Click(index As Integer)
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskDate.Item(index))
   If Not mLock Is Nothing Then mLock.UnlockUI
   If mskDate.Item(index).Enabled Then mskDate.Item(index).SetFocus

BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDate_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdOrgLookup_Click()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim frm As frmACCL002
   Set frm = New frmACCL002
   
   frm.SearchOptions = WHERE_ALL_ORG  'IIf(sSearchOptions = "", WHERE_ALL_ORG, sSearchOptions)
   
   Load frm
   frm.Show vbModal, UserControl.Parent
   
   If frm.Cancel Then GoTo BEFORE_EXIT
   
   mskOrgCode.Text = frm.gORG_CODE
   mskOrgCode.tag = frm.gORG_ID
   txtOrgName.Text = frm.gORG_NAME

BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrgLookup_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
