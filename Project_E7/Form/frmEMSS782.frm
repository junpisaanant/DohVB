VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS782 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   9345
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   14145
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   9345
   ScaleWidth      =   14145
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame fraMain 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   6555
      Left            =   0
      TabIndex        =   16
      Top             =   0
      Width           =   11700
      Begin VB.Frame fraCondition 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงื่อนไขการค้นหา"
         Height          =   1545
         Left            =   90
         TabIndex        =   17
         Top             =   240
         Width           =   11535
         Begin VB.CheckBox chkCloseFlag 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ใบเบิกที่ยังไม่ได้ปิด"
            Height          =   285
            Left            =   4590
            TabIndex        =   11
            Top             =   1065
            Width           =   1665
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   1
            Left            =   5145
            Style           =   1  'Graphical
            TabIndex        =   9
            Top             =   690
            Width           =   315
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   0
            Left            =   2985
            Style           =   1  'Graphical
            TabIndex        =   7
            Top             =   690
            Width           =   315
         End
         Begin VB.CommandButton cmdOrg 
            Caption         =   "..."
            Height          =   300
            Index           =   0
            Left            =   2595
            TabIndex        =   1
            TabStop         =   0   'False
            Top             =   330
            Width           =   315
         End
         Begin VB.CommandButton cmdSearch 
            Caption         =   "ค้นหา"
            Height          =   300
            Left            =   10260
            TabIndex        =   12
            Top             =   360
            Width           =   1100
         End
         Begin VB.CommandButton cmdClear 
            Caption         =   "ล้างเงื่อนไข"
            Height          =   300
            Left            =   10260
            TabIndex        =   13
            Top             =   720
            Width           =   1100
         End
         Begin VB.PictureBox Picture1 
            Height          =   0
            Left            =   0
            ScaleHeight     =   0
            ScaleWidth      =   0
            TabIndex        =   19
            Top             =   0
            Width           =   0
         End
         Begin VB.PictureBox Picture2 
            Height          =   0
            Left            =   0
            ScaleHeight     =   0
            ScaleWidth      =   0
            TabIndex        =   18
            Top             =   0
            Width           =   0
         End
         Begin VB.CommandButton cmdOrg 
            Caption         =   "..."
            Height          =   300
            Index           =   1
            Left            =   6690
            TabIndex        =   4
            TabStop         =   0   'False
            Top             =   345
            Width           =   315
         End
         Begin EMS.SmartTextBox txtOrgNameFrom 
            Height          =   315
            Left            =   2955
            TabIndex        =   2
            TabStop         =   0   'False
            Top             =   330
            Width           =   2505
            _ExtentX        =   4419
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
         Begin EMS.SmartTextBox txtOrgNameTo 
            Height          =   315
            Left            =   7050
            TabIndex        =   5
            TabStop         =   0   'False
            Top             =   345
            Width           =   2505
            _ExtentX        =   4419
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
         Begin MSMask.MaskEdBox mskOrgCodeFrom 
            Height          =   300
            Left            =   1830
            TabIndex        =   0
            Top             =   345
            Width           =   720
            _ExtentX        =   1270
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskOrgCodeTo 
            Height          =   300
            Left            =   5925
            TabIndex        =   3
            Top             =   345
            Width           =   720
            _ExtentX        =   1270
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   1
            Left            =   3975
            TabIndex        =   8
            Top             =   690
            Width           =   1140
            _ExtentX        =   2011
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            BackColor       =   16777215
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   0
            Left            =   1815
            TabIndex        =   6
            Top             =   690
            Width           =   1140
            _ExtentX        =   2011
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            BackColor       =   16777215
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtF104No 
            Height          =   315
            Left            =   1800
            TabIndex        =   10
            Top             =   1050
            Width           =   2505
            _ExtentX        =   4419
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
         Begin VB.Label lblF104 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00000000&
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่เอกสาร พ.1-04"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   330
            TabIndex        =   24
            Top             =   1110
            Width           =   1395
         End
         Begin VB.Label lblPayDateTo 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   3750
            TabIndex        =   23
            Top             =   720
            Width           =   180
         End
         Begin VB.Label lblPayDateFrom 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ยืนยันการจ่าย"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   465
            TabIndex        =   22
            Top             =   720
            Width           =   1305
         End
         Begin VB.Label lblOrgCodeFrom 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00000000&
            BackStyle       =   0  'Transparent
            Caption         =   "ศูนย์เครื่องจักรกล"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   510
            TabIndex        =   21
            Top             =   330
            Width           =   1260
         End
         Begin VB.Label lblOrgCodeTo 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00000000&
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   5685
            TabIndex        =   20
            Top             =   345
            Width           =   180
         End
      End
      Begin GridEX20.GridEX grdData 
         Height          =   4575
         Left            =   90
         TabIndex        =   14
         Top             =   1875
         Width           =   11505
         _ExtentX        =   20294
         _ExtentY        =   8070
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         HeaderStyle     =   2
         MethodHoldFields=   -1  'True
         BorderStyle     =   3
         GroupByBoxVisible=   0   'False
         DataMode        =   99
         ColumnHeaderHeight=   285
         IntProp1        =   0
         ColumnsCount    =   2
         Column(1)       =   "frmEMSS782.frx":0000
         Column(2)       =   "frmEMSS782.frx":00C8
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmEMSS782.frx":016C
         FormatStyle(2)  =   "frmEMSS782.frx":02C8
         FormatStyle(3)  =   "frmEMSS782.frx":0378
         FormatStyle(4)  =   "frmEMSS782.frx":042C
         FormatStyle(5)  =   "frmEMSS782.frx":0504
         FormatStyle(6)  =   "frmEMSS782.frx":05BC
         ImageCount      =   0
         PrinterProperties=   "frmEMSS782.frx":069C
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   435
      Left            =   10395
      TabIndex        =   15
      Top             =   6600
      Width           =   1170
   End
   Begin EMS.uEMSPrintSearch ctlPrintFile 
      Height          =   495
      Left            =   30
      TabIndex        =   25
      Top             =   6585
      Width           =   8115
      _ExtentX        =   14314
      _ExtentY        =   873
   End
   Begin VB.Image ImgBorderRight 
      Height          =   8250
      Left            =   11940
      Top             =   450
      Width           =   75
   End
End
Attribute VB_Name = "frmEMSS782"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI

Private Const MODULE_NAME = "frmEMSS782"
Private Const FORM_TITLE = "สืบค้นการรับ-จ่ายอะไหล่"
Private Const SCREEN_ID = "EMSS782"

Private mCGridEx As CGridEX
Private mCArray As CGrdArray
Private mClsReport As clsReport

Private Const CONST_COL_COUNT = 22

Private Const CONST_SEQUENCE = 0
Private Const CONST_PAY_DATE = 1
Private Const CONST_F104_NO = 2
Private Const CONST_EQ_SYSTEM_CODE = 3
Private Const CONST_MAKE_CODE = 4
Private Const CONST_PART_CODE = 5
Private Const CONST_PART_NAME = 6
Private Const CONST_PART_TYPE_CODE = 7
Private Const CONST_UNIT_SHORT_NAME = 8
Private Const CONST_QUANTITY = 9
Private Const CONST_PAY_QUANTITY_S = 10
Private Const CONST_PAY_QUANTITY_P = 11
Private Const CONST_UNIT_PRICE = 12
Private Const CONST_TOTAL_PRICE = 13
Private Const CONST_ORG_ID = 14
Private Const CONST_ORG_CODE = 15
Private Const CONST_ORG_SUBCODE = 16
Private Const CONST_ORG_NAME = 17
Private Const CONST_EQ_SYSTEM_NAME = 18
Private Const CONST_MAKE_NAME = 19
Private Const CONST_PART_TYPE_NAME = 20
Private Const CONST_UNIT_CODE = 21

Private Const CONST_O_ORG_CODE_FROM = 0
Private Const CONST_O_ORG_CODE_TO = 1

Private Const CONST_D_PAY_DATE_FROM = 0
Private Const CONST_D_PAY_DATE_TO = 1

Private Const CONST_CLOSE_FLAG_ALL = "A"
Private Const CONST_CLOSE_FLAG_YES = "Y"

Private mOrgCodeFrom As String
Private mOrgCodeTo As String
Private mPayDateFrom As String
Private mPayDateTo As String
Private mF104No As String
Private mCloseFlag As String


'###############################################
'##                                              Property                                                    ##
'###############################################

'###############################################
'##                                          Form Event                                                  ##
'###############################################

Private Sub Form_Activate()
On Error GoTo ErrHandle

   frmMain.cStatusBar1.FormNo = Me.tag
   frmMain.lblScreenName.Caption = FORM_TITLE
   Call Refresh_Tab_Control(Me)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Activate")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
    
   Set mLock = New clsLockUI
   Call mLock.Init(Me)
   
   Me.tag = SCREEN_ID
   Call InitForm_Style(Me)
   
   Call InitGrid
   Call SetTabIndex
   Call SetInitControlProperty
   Call InitData
   

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   Err.Raise gErrhandler.LastErrNo, "SetUI", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mCArray = Nothing
   Set mCGridEx = Nothing
   Set frmEMSS782 = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub

'###############################################
'##                                Command Button Event                                    ##
'###############################################

Private Sub cmdDate_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskDate(Index))
   
   Me.Enabled = True
   If mskDate(Index).Enabled Then
      mskDate(Index).SetFocus
   End If
   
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

   Dim frm As frmEMSS728
   
   Set frm = New frmEMSS728
   frm.show vbModal
   
   If Not frm.SelectCancel Then
      Select Case Index
         Case 0
            mskOrgCodeFrom.Text = Format_Org(frm.gORG_CODE & frm.gORG_SUBCODE)
            txtOrgNameFrom.Text = frm.gOrg_Name
         Case 1
            mskOrgCodeTo.Text = Format_Org(frm.gORG_CODE & frm.gORG_SUBCODE)
            txtOrgNameTo.Text = frm.gOrg_Name
      End Select
   End If
   
   
BEFORE_EXIT:
   Set frm = Nothing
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

   If Not ValidateData Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SearchPartPay Then
      GoTo BEFORE_EXIT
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

Private Sub cmdClear_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClearData
   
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

'###############################################
'##                                     Common Event                                               ##
'###############################################

Private Sub mskOrgCodeFrom_Change()
On Error GoTo ErrHandle
   
   txtOrgNameFrom.Text = ""
   mskOrgCodeFrom.tag = ""
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCodeFrom_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCodeFrom_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightMaskEdBox(mskOrgCodeFrom)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCodeFrom_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCodeFrom_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If KeyAscii <> vbKeyReturn Then
      GoTo BEFORE_EXIT
   End If
   
   Dim OrgCode As String
   Dim OrgSubCode As String
   Dim OrgID As String
   Dim OrgName As String
   
   If Not Validate_Org(mskOrgCodeFrom, True, "ศูนย์เครื่องจักรกล (จาก)") Then
      GoTo BEFORE_EXIT
   End If
   
   If Not getOrg(OrgCode, OrgSubCode, OrgID, OrgName, mskOrgCodeFrom.Text) Then
      txtOrgNameFrom.Text = ""
      GoTo BEFORE_EXIT
   End If
   
   txtOrgNameFrom.Text = OrgName
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCodeFrom_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCodeTo_Change()
On Error GoTo ErrHandle

   txtOrgNameTo.Text = ""
   mskOrgCodeTo.tag = ""
   Call ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCodeTo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCodeTo_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightMaskEdBox(mskOrgCodeTo)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCodeTo_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCodeTo_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If KeyAscii <> vbKeyReturn Then
      GoTo BEFORE_EXIT
   End If
   
   Dim OrgCode As String
   Dim OrgSubCode As String
   Dim OrgID As String
   Dim OrgName As String
   
   If Not Validate_Org(mskOrgCodeTo, True, "ศูนย์เครื่องจักรกล (ถึง)") Then
      GoTo BEFORE_EXIT
   End If
   
   If Not getOrg(OrgCode, OrgSubCode, OrgID, OrgName, mskOrgCodeTo.Text) Then
      txtOrgNameTo.Text = ""
      GoTo BEFORE_EXIT
   End If
   
   txtOrgNameTo.Text = OrgName
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCodeTo_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub chkCloseFlag_Click()
On Error GoTo ErrHandle
      
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "chkCloseFlag_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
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
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtF104No_Change()
On Error GoTo ErrHandle
      
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtF104No_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtF104No_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtF104No)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtF104No_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ctlPrintFile_BeforePrint()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim pCondition As String
   Dim separateChar As String
   
   separateChar = ""
   If GetLenght(mOrgCodeFrom) > 0 Then
      pCondition = pCondition & separateChar & "ศูนย์เครื่องจักรกล " & Format_Org(mOrgCodeFrom)
      If GetLenght(mOrgCodeTo) > 0 Then
         pCondition = pCondition & " ถึง " & Format_Org(mOrgCodeTo)
      End If
      separateChar = ", "
   End If
   
   If GetLenght(mPayDateFrom) > 0 Then
      pCondition = pCondition & separateChar & "วันที่ยืนยันการจ่าย " & ThaiDate(mPayDateFrom)
      If GetLenght(mPayDateTo) > 0 Then
         pCondition = pCondition & " ถึง " & ThaiDate(mPayDateTo)
      End If
      separateChar = ", "
   End If
   
   If GetLenght(mF104No) > 0 Then
      pCondition = pCondition & separateChar & "เลขที่ พ.1-04 " & mF104No
      separateChar = ", "
   End If
   
   If mCloseFlag = CONST_CLOSE_FLAG_YES Then
      pCondition = pCondition & separateChar & "ใบเบิกที่ยังไม่ปิด"
      separateChar = ", "
   End If
   
   ctlPrintFile.ReportCondition = pCondition
   ctlPrintFile.UseDefault = True

   ctlPrintFile.GridData = grdData
   ctlPrintFile.DGrd = mCGridEx
   ctlPrintFile.GridArr = mCArray
   ctlPrintFile.ReportName = FORM_TITLE
   ctlPrintFile.SCREEN_NO = SCREEN_ID
   ctlPrintFile.PrintColumn = CONST_COL_COUNT
   ctlPrintFile.HeaderFormat = "^3|^5|^7|^3|^3|^6|^7|^3|^4|^4|^5|^5|^5|^4;"
   ctlPrintFile.DataFormat = "^3|^5|<7|^3|^3|<6|<7|^3|^4|>4|>5|>5|>5|>4;"
   Call ctlPrintFile.ReadyPrint
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "ctlPrintFile_BeforePrint")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'###############################################
'##                                         Sub & Function                                            ##
'###############################################

Private Sub InitData()
On Error GoTo ErrHandle
   
   Dim i As Integer
   
   For i = 0 To cmdDate.count - 1
      cmdDate(i).Picture = LoadResPicture("CALENDAR", 0)
   Next i
   
   ctlPrintFile.ReportName = FORM_TITLE
   ctlPrintFile.SCREEN_NO = SCREEN_ID
   Call SetPrintMode(False)
   
   mskOrgCodeFrom.Text = Format_Org(gUser.ORG_FULLCODE)
   txtOrgNameFrom.Text = gUser.Org_Name
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitData")
   Err.Raise gErrhandler.LastErrNo, "InitData", gErrhandler.LastErrMsg
End Sub

Private Sub SetTabIndex()
On Error GoTo ErrHandle
   
   Dim Index As Integer
   
   Index = 0
   mskOrgCodeFrom.TabIndex = Index
   Index = Index + 1
   cmdOrg(CONST_O_ORG_CODE_FROM).TabIndex = Index
   Index = Index + 1
   mskOrgCodeTo.TabIndex = Index
   Index = Index + 1
   cmdOrg(CONST_O_ORG_CODE_TO).TabIndex = Index
   Index = Index + 1
   mskDate(CONST_D_PAY_DATE_FROM).TabIndex = Index
   Index = Index + 1
   cmdDate(CONST_D_PAY_DATE_FROM).TabIndex = Index
   Index = Index + 1
   mskDate(CONST_D_PAY_DATE_TO).TabIndex = Index
   Index = Index + 1
   cmdDate(CONST_D_PAY_DATE_TO).TabIndex = Index
   Index = Index + 1
   txtF104No.TabIndex = Index
   Index = Index + 1
   chkCloseFlag.TabIndex = Index
   Index = Index + 1
   cmdSearch.TabIndex = Index
   Index = Index + 1
   cmdClear.TabIndex = Index
   Index = Index + 1
   grdData.TabIndex = Index
   Index = Index + 1
   ctlPrintFile.TabIndex = Index
   Index = Index + 1
   cmdExit.TabIndex = Index
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabIndex")
   Err.Raise gErrhandler.LastErrNo, "SetTabIndex", gErrhandler.LastErrMsg
End Sub

Private Sub SetInitControlProperty()
On Error GoTo ErrHandle
   
   Dim obj As control
   
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.InputStyle = eNormal
         obj.maxLength = 0
         obj.MaxValue = 0
         obj.TabStop = True
      ElseIf TypeOf obj Is MaskEdBox Then
         obj.TabStop = True
      ElseIf TypeOf obj Is CommandButton Then
         obj.TabStop = True
      ElseIf TypeOf obj Is CheckBox Then
         obj.TabStop = True
      End If
   Next
   
   txtF104No.InputStyle = eNormal
   txtF104No.maxLength = 20
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetInitControlProperty")
   Err.Raise gErrhandler.LastErrNo, "SetInitControlProperty", gErrhandler.LastErrMsg
End Sub

Private Sub InitGrid()
On Error GoTo ErrHandle

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Set mCGridEx = New CGridEX
   Set mCArray = New CGrdArray

   Call Grid_Init_Default(grdData, True, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับ", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่จ่าย", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ พ.1-04", 6, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสระบบ", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสยี่ห้อ", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขพัสดุ", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อพัสดุ", 6, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสประเภท", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยนับ", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนที่เบิก", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนที่จ่าย จากคลัง", 5, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนที่จ่าย โดยซื้อใหม่", 5, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาต่อหน่วย", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคารวม", 4, jgexAlignRight)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ORG_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ORG_CODE", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ORG_SUBCODE", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ORG_NAME", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "EQ_SYSTEM_NAME", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "MAKE_NAME", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "PART_TYPE_NAME", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "UNIT_CODE", 0, jgexAlignCenter, , , False)

   m_TotalWidth = 20

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   Call mCArray.Init(CONST_COL_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , True)

   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitgrdData")
   Err.Raise gErrhandler.LastErrNo, "InitgrdData", gErrhandler.LastErrMsg
End Sub

Private Sub ClearData()
On Error GoTo ErrHandle

   Dim obj As control
   
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.Text = ""
      ElseIf TypeOf obj Is MaskEdBox Then
         If obj.name = "mskDate" Then
            obj.Text = gConstMskDate
         Else
            obj.Text = gConstOrgFormat
            obj.tag = ""
         End If
      ElseIf TypeOf obj Is CheckBox Then
         obj.value = 0
      End If
   Next
   
   Call ClearGrid
   
   mLock.UnlockUI
   Call CtrlSetFocus(mskOrgCodeFrom)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearData")
   Err.Raise gErrhandler.LastErrNo, "ClearData", gErrhandler.LastErrMsg
End Sub

Private Sub ClearGrid()
On Error GoTo ErrHandle
   
   If mCArray.ItemCount = 0 Then
      GoTo BEFORE_EXIT
   End If
   
   mCArray.Clear
   mCGridEx.Rebind
   ctlPrintFile.ClearField
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   Err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Sub

Private Function SearchPartPay() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim i As Long
   Dim lngRowCount As Long
   Dim lngColCount As Long
   Dim strTmp As String
   
   Dim pData() As String
   Dim cls As clsPipeData
   
   SearchPartPay = False
   
   strServiceName = "E7_SrhPartPay"
   
   mCArray.Clear
   mCGridEx.Rebind
'   Call SetPrintMode(True)
   
   lngSin = gSASc.SASDAlloc
   If Not SASDClear(gSASc, lngSin) Then GoTo BEFORE_EXIT
   
   mOrgCodeFrom = SmartIIf(mskOrgCodeFrom.Text <> gConstOrgFormat, Format_Org(mskOrgCodeFrom.Text, False), "")
   mOrgCodeTo = SmartIIf(mskOrgCodeTo.Text <> gConstOrgFormat, Format_Org(mskOrgCodeTo.Text, False), "")
   mPayDateFrom = DateDMY2YMD(mskDate(CONST_D_PAY_DATE_FROM).Text)
   mPayDateTo = DateDMY2YMD(mskDate(CONST_D_PAY_DATE_TO).Text)
   mF104No = Trim$(txtF104No.Text)
   mCloseFlag = EncodeCloseFlag(chkCloseFlag.value)
   
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.Org_ID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_TYPE", gCurrBudgetType) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "ORG_CODE_FROM", mOrgCodeFrom) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "ORG_CODE_TO", mOrgCodeTo) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "PAY_DATE_FROM", mPayDateFrom) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "PAY_DATE_TO", mPayDateTo) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "F104_NO", mF104No) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "CLOSE_FLAG", mCloseFlag) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_List(gSASc, lngSout, lngRetCode, strRetMsg, True) Then
      GoTo BEFORE_EXIT
   End If
   
   If lngRetCode = RET_OVER_MAX_LIMIT_ROW Then
      'Show Result
   ElseIf lngRetCode <> RET_OK Then
      GoTo BEFORE_EXIT
   End If
   
   lngRowCount = val(SASDGetValue(gSASc, lngSout, "ROW_COUNT"))
   lngColCount = val(SASDGetValue(gSASc, lngSout, "COL_COUNT"))
   ReDim pData(CONST_COL_COUNT) As String
   Set cls = New clsPipeData
   
   With cls
      If Not .Init(gSASc, ColumnPipe, lngRowCount, CONST_COL_COUNT, lngSout) Then
         GoTo BEFORE_EXIT
      End If
      
      Call .SetValue(CONST_PAY_DATE, "PAY_DATE")
      Call .SetValue(CONST_F104_NO, "F104_NO")
      Call .SetValue(CONST_EQ_SYSTEM_CODE, "EQ_SYSTEM_CODE")
      Call .SetValue(CONST_MAKE_CODE, "MAKE_CODE")
      Call .SetValue(CONST_PART_CODE, "PART_CODE")
      Call .SetValue(CONST_PART_NAME, "PART_NAME")
      Call .SetValue(CONST_PART_TYPE_CODE, "PART_TYPE_CODE")
      Call .SetValue(CONST_UNIT_SHORT_NAME, "UNIT_SHORT_NAME")
      Call .SetValue(CONST_QUANTITY, "QUANTITY")
      Call .SetValue(CONST_PAY_QUANTITY_S, "PAY_QUANTITY_S")
      Call .SetValue(CONST_PAY_QUANTITY_P, "PAY_QUANTITY_P")
      Call .SetValue(CONST_UNIT_PRICE, "UNIT_PRICE")
      Call .SetValue(CONST_TOTAL_PRICE, "TOTAL_PRICE")
      Call .SetValue(CONST_ORG_ID, "ORG_ID")
      Call .SetValue(CONST_ORG_CODE, "ORG_CODE")
      Call .SetValue(CONST_ORG_SUBCODE, "ORG_SUBCODE")
      Call .SetValue(CONST_ORG_NAME, "ORG_NAME")
      Call .SetValue(CONST_EQ_SYSTEM_NAME, "EQ_SYSTEM_NAME")
      Call .SetValue(CONST_MAKE_NAME, "MAKE_NAME")
      Call .SetValue(CONST_PART_TYPE_NAME, "PART_TYPE_NAME")
      Call .SetValue(CONST_UNIT_CODE, "UNIT_CODE")
      
      For i = 1 To lngRowCount
         pData(CONST_SEQUENCE) = i
         pData(CONST_PAY_DATE) = ThaiDate(.GetValue(CONST_PAY_DATE))
         pData(CONST_F104_NO) = .GetValue(CONST_F104_NO)
         pData(CONST_EQ_SYSTEM_CODE) = .GetValue(CONST_EQ_SYSTEM_CODE)
         pData(CONST_MAKE_CODE) = .GetValue(CONST_MAKE_CODE)
         pData(CONST_PART_CODE) = .GetValue(CONST_PART_CODE)
         pData(CONST_PART_NAME) = .GetValue(CONST_PART_NAME)
         pData(CONST_PART_TYPE_CODE) = .GetValue(CONST_PART_TYPE_CODE)
         pData(CONST_UNIT_SHORT_NAME) = .GetValue(CONST_UNIT_SHORT_NAME)
         pData(CONST_QUANTITY) = Format_Number(.GetValue(CONST_QUANTITY), 0, True)
         pData(CONST_PAY_QUANTITY_S) = Format_Number(.GetValue(CONST_PAY_QUANTITY_S), 0, True)
         pData(CONST_PAY_QUANTITY_P) = Format_Number(.GetValue(CONST_PAY_QUANTITY_P), 0, True)
         pData(CONST_UNIT_PRICE) = Format_Number(.GetValue(CONST_UNIT_PRICE), 2, True)
         pData(CONST_TOTAL_PRICE) = Format_Number(.GetValue(CONST_TOTAL_PRICE), 2, True)
         pData(CONST_ORG_ID) = .GetValue(CONST_ORG_ID)
         pData(CONST_ORG_CODE) = .GetValue(CONST_ORG_CODE)
         pData(CONST_ORG_SUBCODE) = .GetValue(CONST_ORG_SUBCODE)
         pData(CONST_ORG_NAME) = .GetValue(CONST_ORG_NAME)
         pData(CONST_EQ_SYSTEM_NAME) = .GetValue(CONST_EQ_SYSTEM_NAME)
         pData(CONST_MAKE_NAME) = .GetValue(CONST_MAKE_NAME)
         pData(CONST_PART_TYPE_NAME) = .GetValue(CONST_PART_TYPE_NAME)
         pData(CONST_UNIT_CODE) = .GetValue(CONST_UNIT_CODE)
         
         mCArray.Add (pData)
      Next i
   End With
   
   mCGridEx.Rebind
   
   Call SetPrintMode(True)
   
   SearchPartPay = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "SearchPartPay")
   Err.Raise gErrhandler.LastErrNo, "SearchPartPay", gErrhandler.LastErrMsg
End Function

Private Function EncodeCloseFlag(chkValue As Integer) As String
On Error GoTo ErrHandle
   
   Select Case chkValue
      Case 0
         EncodeCloseFlag = CONST_CLOSE_FLAG_ALL
      Case 1
         EncodeCloseFlag = CONST_CLOSE_FLAG_YES
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EncodeCloseFlag")
   Err.Raise gErrhandler.LastErrNo, "EncodeCloseFlag", gErrhandler.LastErrMsg
End Function

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
   
'   Dim OrgCode As String
'   Dim OrgSubCode As String
'   Dim OrgID As String
'   Dim OrgName As String
   Dim enErrorType As Enum_ErrorType
   
   ValidateData = False
   
'   If mskOrgCodeFrom.Text = gConstOrgFormat _
'   And mskOrgCodeTo.Text = gConstOrgFormat _
'   And mskDate(CONST_D_PAY_DATE_FROM).Text = gConstMskDate _
'   And mskDate(CONST_D_PAY_DATE_TO).Text = gConstMskDate _
'   And GetLenght(txtF104No.Text) = 0 Then
'      MsgBox GetMsg(Require_Condition), vbExclamation, MSG_TITLE_EXCLAMATION
'      Me.Enabled = True
'      If mskOrgCodeFrom.Enabled Then
'         mskOrgCodeFrom.SetFocus
'      End If
'      GoTo BEFORE_EXIT
'   End If
'
'   If Not Global_Validate_OrgCode_FromTo(mskOrgCodeFrom, mskOrgCodeTo, txtOrgNameFrom, txtOrgNameTo, True, True, "ศูนย์เครื่องจักรกล จาก", "ศูนย์เครื่องจักรกล ถึง") Then
'      GoTo BEFORE_EXIT
'   End If
'
'   If Not Validate_Date(mskDate(CONST_D_PAY_DATE_FROM).Text, False, , "วันที่ยืนยันการจ่าย (จาก)", , False) Then
'      Me.Enabled = True
'      If mskDate(CONST_D_PAY_DATE_FROM).Enabled Then
'         mskDate(CONST_D_PAY_DATE_FROM).SetFocus
'      End If
'      GoTo BEFORE_EXIT
'   End If
'
'   If mskDate(CONST_D_PAY_DATE_TO).Text = gConstMskDate Then
'      mskDate(CONST_D_PAY_DATE_TO).Text = mskDate(CONST_D_PAY_DATE_FROM).Text
'   End If
'
'   If Not Validate_Date(mskDate(CONST_D_PAY_DATE_TO).Text, False, , "วันที่ยืนยันการจ่าย (ถึง)", , False) Then
'      Me.Enabled = True
'      If mskDate(CONST_D_PAY_DATE_TO).Enabled Then
'         mskDate(CONST_D_PAY_DATE_TO).SetFocus
'      End If
'      GoTo BEFORE_EXIT
'   End If
'
'   If Not CheckDateFromTo(mskDate(CONST_D_PAY_DATE_FROM).Text, mskDate(CONST_D_PAY_DATE_TO).Text, "วันที่ยืนยันการจ่าย (จาก)", "วันที่ยืนยันการจ่าย (ถึง)") Then
'      Me.Enabled = True
'      If mskDate(CONST_D_PAY_DATE_FROM).Enabled Then
'         mskDate(CONST_D_PAY_DATE_FROM).SetFocus
'      End If
'      GoTo BEFORE_EXIT
'   End If

   If Not EmsValidate_Org_FromTo_Ex(mskOrgCodeFrom, txtOrgNameFrom, mskOrgCodeTo, txtOrgNameTo, "ศูนย์เครื่องจักรกล (จาก)", "ศูนย์เครื่องจักรกล (ถึง)", False, False, enErrorType) Then
      mLock.UnlockUI
      Call CtrlSetFocusFromTo(mskOrgCodeFrom, mskOrgCodeTo, enErrorType)
      GoTo BEFORE_EXIT
   End If
   
   If Not EmsValidate_Date_FromTo_Ex(mskDate(CONST_D_PAY_DATE_FROM), mskDate(CONST_D_PAY_DATE_TO), "วันที่ยืนยันการจ่าย (จาก)", "วันที่ยืนยันการจ่าย (ถึง)", False, False, enErrorType) Then
      mLock.UnlockUI
      Call CtrlSetFocusFromTo(mskDate(CONST_D_PAY_DATE_FROM), mskDate(CONST_D_PAY_DATE_TO), enErrorType)
      GoTo BEFORE_EXIT
   End If
   
   ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub SetPrintMode(ByVal isReadyToPrint As Boolean)
On Error GoTo ErrHandle
   
   Select Case isReadyToPrint
      Case True
         ctlPrintFile.Enabled = True
         
      Case False
         ctlPrintFile.Enabled = False
         ctlPrintFile.ClearField
         
   End Select
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetPrintMode")
   Err.Raise gErrhandler.LastErrNo, "SetPrintMode", gErrhandler.LastErrMsg
End Sub
