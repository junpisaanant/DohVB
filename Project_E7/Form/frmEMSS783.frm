VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS783 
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
      TabIndex        =   17
      Top             =   0
      Width           =   11700
      Begin GridEX20.GridEX grdData 
         Height          =   4545
         Left            =   90
         TabIndex        =   15
         Top             =   1905
         Width           =   11505
         _ExtentX        =   20294
         _ExtentY        =   8017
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
         Column(1)       =   "frmEMSS783.frx":0000
         Column(2)       =   "frmEMSS783.frx":00C8
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmEMSS783.frx":016C
         FormatStyle(2)  =   "frmEMSS783.frx":02C8
         FormatStyle(3)  =   "frmEMSS783.frx":0378
         FormatStyle(4)  =   "frmEMSS783.frx":042C
         FormatStyle(5)  =   "frmEMSS783.frx":0504
         FormatStyle(6)  =   "frmEMSS783.frx":05BC
         ImageCount      =   0
         PrinterProperties=   "frmEMSS783.frx":069C
      End
      Begin VB.Frame fraCondition 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงื่อนไขการค้นหา"
         Height          =   1605
         Left            =   90
         TabIndex        =   18
         Top             =   240
         Width           =   11535
         Begin VB.CommandButton cmdPartType 
            Caption         =   "..."
            Height          =   300
            Index           =   1
            Left            =   6660
            TabIndex        =   12
            TabStop         =   0   'False
            Top             =   1057
            Width           =   315
         End
         Begin VB.CommandButton cmdPartType 
            Caption         =   "..."
            Height          =   300
            Index           =   0
            Left            =   2565
            TabIndex        =   9
            TabStop         =   0   'False
            Top             =   1057
            Width           =   315
         End
         Begin VB.CommandButton cmdOrg 
            Caption         =   "..."
            Height          =   300
            Index           =   0
            Left            =   2565
            TabIndex        =   3
            TabStop         =   0   'False
            Top             =   705
            Width           =   315
         End
         Begin VB.CommandButton cmdSearch 
            Caption         =   "ค้นหา"
            Height          =   300
            Left            =   10200
            TabIndex        =   13
            Top             =   270
            Width           =   1100
         End
         Begin VB.CommandButton cmdClear 
            Caption         =   "ล้างเงื่อนไข"
            Height          =   300
            Left            =   10200
            TabIndex        =   14
            Top             =   630
            Width           =   1100
         End
         Begin VB.PictureBox Picture1 
            Height          =   0
            Left            =   0
            ScaleHeight     =   0
            ScaleWidth      =   0
            TabIndex        =   20
            Top             =   0
            Width           =   0
         End
         Begin VB.PictureBox Picture2 
            Height          =   0
            Left            =   0
            ScaleHeight     =   0
            ScaleWidth      =   0
            TabIndex        =   19
            Top             =   0
            Width           =   0
         End
         Begin VB.CommandButton cmdOrg 
            Caption         =   "..."
            Height          =   300
            Index           =   1
            Left            =   6660
            TabIndex        =   6
            TabStop         =   0   'False
            Top             =   705
            Width           =   315
         End
         Begin VB.ComboBox cboMonth 
            Height          =   315
            ItemData        =   "frmEMSS783.frx":0874
            Left            =   3270
            List            =   "frmEMSS783.frx":0876
            Style           =   2  'Dropdown List
            TabIndex        =   1
            Top             =   330
            Width           =   2145
         End
         Begin EMS.SmartTextBox txtOrgNameFrom 
            Height          =   315
            Left            =   2895
            TabIndex        =   4
            TabStop         =   0   'False
            Top             =   690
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
            Left            =   6990
            TabIndex        =   7
            TabStop         =   0   'False
            Top             =   705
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
            TabIndex        =   2
            Top             =   705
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
            TabIndex        =   5
            Top             =   705
            Width           =   720
            _ExtentX        =   1270
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtPartTypeCodeFrom 
            Height          =   315
            Left            =   1830
            TabIndex        =   8
            Top             =   1050
            Width           =   720
            _ExtentX        =   1270
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   1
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
         Begin EMS.SmartTextBox txtBudgetYear 
            Height          =   315
            Left            =   1830
            TabIndex        =   0
            Top             =   330
            Width           =   705
            _ExtentX        =   1244
            _ExtentY        =   556
            Alignment       =   2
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
         Begin EMS.SmartTextBox txtPartTypeNameFrom 
            Height          =   315
            Left            =   2895
            TabIndex        =   10
            TabStop         =   0   'False
            Top             =   1050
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
         Begin EMS.SmartTextBox txtPartTypeCodeTo 
            Height          =   315
            Left            =   5925
            TabIndex        =   11
            Top             =   1050
            Width           =   720
            _ExtentX        =   1270
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   1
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
         Begin EMS.SmartTextBox txtPartTypeNameTo 
            Height          =   315
            Left            =   6990
            TabIndex        =   27
            TabStop         =   0   'False
            Top             =   1050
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
         Begin VB.Label lblPartTypeTo 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00000000&
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   5685
            TabIndex        =   26
            Top             =   1050
            Width           =   180
         End
         Begin VB.Label lblBudgetYear 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00000000&
            BackStyle       =   0  'Transparent
            Caption         =   "ปีงบประมาณ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   870
            TabIndex        =   25
            Top             =   330
            Width           =   870
         End
         Begin VB.Label lblPartTypeFrom 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00000000&
            BackStyle       =   0  'Transparent
            Caption         =   "รหัสประเภทพัสดุ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   600
            TabIndex        =   24
            Top             =   1050
            Width           =   1155
         End
         Begin VB.Label lblOrgCodeFrom 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00000000&
            BackStyle       =   0  'Transparent
            Caption         =   "ศูนย์เครื่องจักรกล"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   495
            TabIndex        =   23
            Top             =   705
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
            TabIndex        =   22
            Top             =   705
            Width           =   180
         End
         Begin VB.Label lblMonth 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00000000&
            BackStyle       =   0  'Transparent
            Caption         =   "เดือน"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   2820
            TabIndex        =   21
            Top             =   390
            Width           =   390
         End
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   435
      Left            =   10395
      TabIndex        =   16
      Top             =   6600
      Width           =   1170
   End
   Begin EMS.uEMSPrintSearch ctlPrintFile 
      Height          =   495
      Left            =   30
      TabIndex        =   28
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
Attribute VB_Name = "frmEMSS783"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI

Private Const MODULE_NAME = "frmEMSS783"
Private Const FORM_TITLE = "สืบค้นพัสดุคงเหลือประจำเดือน"
Private Const SCREEN_ID = "EMSS783"

Private mCGridEx As CGridEX
Private mCArray As CGrdArray
Private mClsReport As clsReport

Private Const CONST_COL_COUNT = 18

Private Const CONST_SEQUENCE = 0
Private Const CONST_ORG_FULLCODE = 1
Private Const CONST_MAKE_CODE = 2
Private Const CONST_PART_TYPE_CODE = 3
Private Const CONST_PART_CODE = 4
Private Const CONST_PART_NAME = 5
Private Const CONST_LAST_REC_DATE = 6
Private Const CONST_UNIT_SHORT_NAME = 7
Private Const CONST_UNIT_PRICE = 8
Private Const CONST_QUANTITY = 9
Private Const CONST_TOTAL_PRICE = 10
Private Const CONST_ORG_ID = 11
Private Const CONST_ORG_CODE = 12
Private Const CONST_ORG_SUBCODE = 13
Private Const CONST_ORG_NAME = 14
Private Const CONST_MAKE_NAME = 15
Private Const CONST_PART_TYPE_NAME = 16
Private Const CONST_UNIT_CODE = 17

Private Const CONST_X_ORG_FROM = 0
Private Const CONST_X_ORG_TO = 1

Private Const CONST_X_PART_TYPE_FROM = 0
Private Const CONST_X_PART_TYPE_TO = 1

Private Const CONST_MONTH_JANUARY = "01"
Private Const CONST_MONTH_FEBRUARY = "02"
Private Const CONST_MONTH_MARCH = "03"
Private Const CONST_MONTH_APRIL = "04"
Private Const CONST_MONTH_MAY = "05"
Private Const CONST_MONTH_JUNE = "06"
Private Const CONST_MONTH_JULY = "07"
Private Const CONST_MONTH_AUGUST = "08"
Private Const CONST_MONTH_SEPTEMBER = "09"
Private Const CONST_MONTH_OCTOBER = "10"
Private Const CONST_MONTH_NOVEMBER = "11"
Private Const CONST_MONTH_DECEMBER = "12"

Private Const CONST_MONTH_DESC_JANUARY = "มกราคม"
Private Const CONST_MONTH_DESC_FEBRUARY = "กุมภาพันธ์"
Private Const CONST_MONTH_DESC_MARCH = "มีนาคม"
Private Const CONST_MONTH_DESC_APRIL = "เมษายน"
Private Const CONST_MONTH_DESC_MAY = "พฤษภาคม"
Private Const CONST_MONTH_DESC_JUNE = "มิถุนายน"
Private Const CONST_MONTH_DESC_JULY = "กรกฎาคม"
Private Const CONST_MONTH_DESC_AUGUST = "สิงหาคม"
Private Const CONST_MONTH_DESC_SEPTEMBER = "กันยายน"
Private Const CONST_MONTH_DESC_OCTOBER = "ตุลาคม"
Private Const CONST_MONTH_DESC_NOVEMBER = "พฤศจิกายน"
Private Const CONST_MONTH_DESC_DECEMBER = "ธันวาคม"

Private mBudgetYear As String
Private mMonth As String
Private mOrgCodeFrom As String
Private mOrgCodeTo As String
Private mPartTypeCodeFrom As String
Private mPartTypeCodeTo As String
Private mCurrentMonth As Long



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
   Call SetInitControlProperty
   Call SetTabIndex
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
   Set frmEMSS783 = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub

'###############################################
'##                                Command Button Event                                    ##
'###############################################

Private Sub cmdOrg_Click(index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim frm As frmEMSS728
   
   Set frm = New frmEMSS728
   frm.show vbModal
   
   If Not frm.SelectCancel Then
      Select Case index
         Case CONST_X_ORG_FROM
            mskOrgCodeFrom.Text = Format_Org(frm.gORG_CODE & frm.gORG_SUBCODE)
            txtOrgNameFrom.Text = frm.gOrg_Name
         Case CONST_X_ORG_TO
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

Private Sub cmdPartType_Click(index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim frm As frmEMSS726
   
   Set frm = New frmEMSS726
   frm.show vbModal
   
   If Not frm.Choose Then
      GoTo BEFORE_EXIT
   End If
   
   Select Case index
      Case CONST_X_PART_TYPE_FROM
         txtPartTypeCodeFrom.Text = frm.TypeCode
         txtPartTypeNameFrom.Text = frm.TypeName
      Case CONST_X_PART_TYPE_TO
         txtPartTypeCodeTo.Text = frm.TypeCode
         txtPartTypeNameTo.Text = frm.TypeName
   End Select
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdPartType_Click")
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
   
   If Not SearchMonthRemain Then
      GoTo BEFORE_EXIT
   End If
   
   Call SetPrintMode(True)
   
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

Private Sub txtBudgetYear_Click()
On Error GoTo ErrHandle
   
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtBudgetYear_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboMonth_Click()
On Error GoTo ErrHandle
   
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboMonth_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPartTypeCodeFrom_Change()
On Error GoTo ErrHandle
   
   txtPartTypeNameFrom.Text = ""
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPartTypeCodeFrom_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function PartTypeCode_Validate(txtPartTypeCode As SmartTextBox) As Boolean
On Error GoTo ErrHandle

   PartTypeCode_Validate = False

   If GetLenght(txtPartTypeCode.Text) = 0 Then
      MsgBox GetMsg(Missing_Data, "รหัสประเภทพัสดุ (จาก)"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtPartTypeCodeFrom.Enabled Then
         txtPartTypeCodeFrom.SetFocus
      End If
      GoTo BEFORE_EXIT
   ElseIf GetLenght(txtPartTypeCode.Text) <> 2 Then
      MsgBox GetMsg(Invalid_Data, "รหัสประเภทพัสดุ (จาก)"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtPartTypeCodeFrom.Enabled Then
         txtPartTypeCodeFrom.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   PartTypeCode_Validate = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PartTypeCode_Validate")
   Err.Raise gErrhandler.LastErrNo, "PartTypeCode_Validate", gErrhandler.LastErrMsg
End Function

Private Sub txtPartTypeCodeFrom_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If KeyAscii <> vbKeyReturn Then
      GoTo BEFORE_EXIT
   End If
   
   Dim PartTypeName As String
   
   If Not PartTypeCode_Validate(txtPartTypeCodeFrom) Then GoTo BEFORE_EXIT
   
   If Not GetPartType(PartTypeName, txtPartTypeCodeFrom.Text) Then
      Me.Enabled = True
      If txtPartTypeCodeFrom.Enabled Then
         txtPartTypeCodeFrom.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   txtPartTypeNameFrom.Text = PartTypeName

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtPartTypeCodeFrom_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPartTypeCodeTo_Change()
On Error GoTo ErrHandle
   
   txtPartTypeNameTo.Text = ""
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPartTypeCodeTo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPartTypeCodeTo_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyAscii <> vbKeyReturn Then
      GoTo BEFORE_EXIT
   End If
   
   Dim PartTypeName As String
   
   If Not PartTypeCode_Validate(txtPartTypeCodeFrom) Then GoTo BEFORE_EXIT
   
   If Not GetPartType(PartTypeName, txtPartTypeCodeTo.Text) Then
      Me.Enabled = True
      If txtPartTypeCodeTo.Enabled Then
         txtPartTypeCodeTo.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   txtPartTypeNameTo.Text = PartTypeName
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtPartTypeCodeTo_KeyPress")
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
   If GetLenght(mBudgetYear) > 0 Then
      pCondition = pCondition & separateChar & "ปีงบประมาณ " & mBudgetYear
      separateChar = ", "
   End If
   
   If GetLenght(mMonth) > 0 Then
      pCondition = pCondition & separateChar & "เดือน " & mMonth
      separateChar = ", "
   End If
   
   If GetLenght(mOrgCodeFrom) > 0 Then
      pCondition = pCondition & separateChar & "ศูนย์เครื่องจักรกล " & Format_Org(mOrgCodeFrom)
      If GetLenght(mOrgCodeTo) > 0 Then
         pCondition = pCondition & " ถึง " & Format_Org(mOrgCodeTo)
      End If
      separateChar = ", "
   End If
   
   If GetLenght(mPartTypeCodeFrom) > 0 Then
      pCondition = pCondition & separateChar & "รหัสประเภทพัสดุ " & mPartTypeCodeFrom
      If GetLenght(mPartTypeCodeTo) > 0 Then
         pCondition = pCondition & " ถึง " & mPartTypeCodeTo
      End If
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
   ctlPrintFile.HeaderFormat = "^2|^5|^3|^4|^6|^7|^5|^3|^4|^4|^5;"
   ctlPrintFile.DataFormat = "^2|^5|^3|^4|<6|<7|^5|^3|>4|>4|>5;"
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
   
   cboMonth.Clear
   cboMonth.AddItem CONST_MONTH_DESC_JANUARY
   cboMonth.AddItem CONST_MONTH_DESC_FEBRUARY
   cboMonth.AddItem CONST_MONTH_DESC_MARCH
   cboMonth.AddItem CONST_MONTH_DESC_APRIL
   cboMonth.AddItem CONST_MONTH_DESC_MAY
   cboMonth.AddItem CONST_MONTH_DESC_JUNE
   cboMonth.AddItem CONST_MONTH_DESC_JULY
   cboMonth.AddItem CONST_MONTH_DESC_AUGUST
   cboMonth.AddItem CONST_MONTH_DESC_SEPTEMBER
   cboMonth.AddItem CONST_MONTH_DESC_OCTOBER
   cboMonth.AddItem CONST_MONTH_DESC_NOVEMBER
   cboMonth.AddItem CONST_MONTH_DESC_DECEMBER
   cboMonth.listindex = 0
   
   ctlPrintFile.ReportName = FORM_TITLE
   ctlPrintFile.SCREEN_NO = SCREEN_ID
   Call SetPrintMode(False)
   
   txtBudgetYear.Text = gUser.Default_Budget_Year
   mskOrgCodeFrom.Text = Format_Org(gUser.ORG_FULLCODE)
   txtOrgNameFrom.Text = gUser.Org_Name
   
   mCurrentMonth = val(mID$((Left$(gCurrentDateTime, 10)), 6, 2))
   cboMonth.listindex = mCurrentMonth - 1
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitData")
   Err.Raise gErrhandler.LastErrNo, "InitData", gErrhandler.LastErrMsg
End Sub

Private Sub SetTabIndex()
On Error GoTo ErrHandle
   
   Dim index As Integer
   
   index = 0
   txtBudgetYear.TabIndex = index
   index = index + 1
   cboMonth.TabIndex = index
   index = index + 1
   mskOrgCodeFrom.TabIndex = index
   index = index + 1
   cmdOrg(CONST_X_ORG_FROM).TabIndex = index
   index = index + 1
   mskOrgCodeTo.TabIndex = index
   index = index + 1
   cmdOrg(CONST_X_ORG_TO).TabIndex = index
   index = index + 1
   txtPartTypeCodeFrom.TabIndex = index
   index = index + 1
   cmdPartType(CONST_X_PART_TYPE_FROM).TabIndex = index
   index = index + 1
   txtPartTypeCodeTo.TabIndex = index
   index = index + 1
   cmdPartType(CONST_X_PART_TYPE_TO).TabIndex = index
   index = index + 1
   cmdSearch.TabIndex = index
   index = index + 1
   cmdClear.TabIndex = index
   index = index + 1
   grdData.TabIndex = index
   index = index + 1
   ctlPrintFile.TabIndex = index
   index = index + 1
   cmdExit.TabIndex = index
   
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
      ElseIf TypeOf obj Is ComboBox Then
         obj.TabStop = True
      End If
   Next
   
   txtBudgetYear.InputStyle = eNumberOnly
   txtBudgetYear.MaxValue = 9999
   
   txtPartTypeCodeFrom.InputStyle = eNumberOnly
   txtPartTypeCodeFrom.MaxValue = 99
   
   txtPartTypeCodeTo.InputStyle = eNumberOnly
   txtPartTypeCodeTo.MaxValue = 99
   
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

   Call Grid_Init_Default(grdData, False, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับ", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสศูนย์เครื่องจักรกล", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสยี่ห้อ", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสประเภทพัสดุ", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขพัสดุ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อพัสดุ", 6, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่รับครั้งหลังสุด", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยนับ", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาต่อหน่วย", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวน", 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคารวม", 3, jgexAlignRight)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ORG_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ORG_CODE", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ORG_SUBCODE", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ORG_NAME", 0, jgexAlignCenter, , , False)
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
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub ClearData()
On Error GoTo ErrHandle

   Dim obj As control
   
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.Text = ""
      ElseIf TypeOf obj Is MaskEdBox Then
         obj.Text = gConstOrgFormat
         obj.tag = ""
      ElseIf TypeOf obj Is ComboBox Then
         obj.listindex = 0
      End If
   Next
   
   Call ClearGrid
   
   mLock.UnlockUI
   Call CtrlSetFocus(txtBudgetYear)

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
   Call SetPrintMode(False)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   Err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
   
   Dim PartTypeName As String
   Dim enErrorType As Enum_ErrorType
   
   ValidateData = False
   
   If Not EmsValidate_BudgetYear(txtBudgetYear.Text, , True) Then
      mLock.UnlockUI
      Call CtrlSetFocus(txtBudgetYear)
      GoTo BEFORE_EXIT
   End If
   
   If Not EmsValidate_Org_FromTo_Ex(mskOrgCodeFrom, txtOrgNameFrom, mskOrgCodeTo, txtOrgNameTo, "ศูนย์เครื่องจักรกล (จาก)", "ศูนย์เครื่องจักรกล (ถึง)", False, False, enErrorType) Then
      mLock.UnlockUI
      Call CtrlSetFocusFromTo(mskOrgCodeFrom, mskOrgCodeTo, enErrorType)
      GoTo BEFORE_EXIT
   End If
   
   If GetLenght(txtPartTypeCodeFrom.Text) > 0 Then
      If GetLenght(txtPartTypeCodeFrom.Text) <> 2 Then
         MsgBox GetMsg(Invalid_Data, "รหัสประเภทพัสดุ (จาก)"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If txtPartTypeCodeFrom.Enabled Then
            txtPartTypeCodeFrom.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      
      If GetLenght(txtPartTypeNameFrom.Text) = 0 Then
         If Not GetPartType(PartTypeName, txtPartTypeCodeFrom.Text) Then
            Me.Enabled = True
            If txtPartTypeCodeFrom.Enabled Then
               txtPartTypeCodeFrom.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         txtPartTypeNameFrom.Text = PartTypeName
      End If
   End If
   
   If GetLenght(txtPartTypeCodeTo.Text) > 0 Then
      If GetLenght(txtPartTypeCodeTo.Text) <> 2 Then
         MsgBox GetMsg(Invalid_Data, "รหัสประเภทพัสดุ (ถึง)"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If txtPartTypeCodeTo.Enabled Then
            txtPartTypeCodeTo.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      
      If GetLenght(txtPartTypeNameTo.Text) = 0 Then
         If Not GetPartType(PartTypeName, txtPartTypeCodeTo.Text) Then
            Me.Enabled = True
            If txtPartTypeCodeTo.Enabled Then
               txtPartTypeCodeTo.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         txtPartTypeNameTo.Text = PartTypeName
      End If
   Else
      If GetLenght(txtPartTypeCodeFrom.Text) <> 0 Then
         txtPartTypeCodeTo.Text = txtPartTypeCodeFrom.Text
         txtPartTypeNameTo.Text = txtPartTypeNameFrom.Text
      End If
   End If
   
   If Not CheckPartTypeFromTo(txtPartTypeCodeFrom.Text, txtPartTypeCodeTo.Text, "รหัสประเภทพัสดุ (จาก)", "รหัสประเภทพัสดุ (ถึง)") Then
      mLock.UnlockUI
      If txtPartTypeCodeFrom.Enabled Then
         txtPartTypeCodeFrom.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Function EncodeMonth(index As Integer) As String
On Error GoTo ErrHandle
   
   Select Case index
      Case 0
         EncodeMonth = CONST_MONTH_JANUARY
      Case 1
         EncodeMonth = CONST_MONTH_FEBRUARY
      Case 2
         EncodeMonth = CONST_MONTH_MARCH
      Case 3
         EncodeMonth = CONST_MONTH_APRIL
      Case 4
         EncodeMonth = CONST_MONTH_MAY
      Case 5
         EncodeMonth = CONST_MONTH_JUNE
      Case 6
         EncodeMonth = CONST_MONTH_JULY
      Case 7
         EncodeMonth = CONST_MONTH_AUGUST
      Case 8
         EncodeMonth = CONST_MONTH_SEPTEMBER
      Case 9
         EncodeMonth = CONST_MONTH_OCTOBER
      Case 10
         EncodeMonth = CONST_MONTH_NOVEMBER
      Case 11
         EncodeMonth = CONST_MONTH_DECEMBER
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EncodeMonth")
   Err.Raise gErrhandler.LastErrNo, "EncodeMonth", gErrhandler.LastErrMsg
End Function

Private Function SearchMonthRemain() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim i As Integer
   Dim lngRowCount As Long
   Dim lngColCount As Long
   Dim strTmp As String
   
   Dim pData() As String
   Dim cls As clsPipeData
   
   SearchMonthRemain = False
   
   strServiceName = "E7_SrhMonthRemain"
   
   mCArray.Clear
   mCGridEx.Rebind
   
   lngSin = gSASc.SASDAlloc
   If Not SASDClear(gSASc, lngSin) Then GoTo BEFORE_EXIT
   
   mBudgetYear = Trim$(txtBudgetYear.Text)
   mMonth = EncodeMonth(cboMonth.listindex)
   mOrgCodeFrom = SmartIIf(mskOrgCodeFrom.Text <> gConstOrgFormat, Format_Org(mskOrgCodeFrom.Text, False), "")
   mOrgCodeTo = SmartIIf(mskOrgCodeTo.Text <> gConstOrgFormat, Format_Org(mskOrgCodeTo.Text, False), "")
   mPartTypeCodeFrom = Trim$(txtPartTypeCodeFrom.Text)
   mPartTypeCodeTo = Trim$(txtPartTypeCodeTo.Text)
   
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.Org_ID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_TYPE", gCurrBudgetType) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_YEAR", mBudgetYear) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "MONTH", mMonth) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "ORG_CODE_FROM", mOrgCodeFrom) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "ORG_CODE_TO", mOrgCodeTo) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "PART_TYPE_FROM", mPartTypeCodeFrom) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "PART_TYPE_TO", mPartTypeCodeTo) Then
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
      
      Call .SetValue(CONST_ORG_ID, "ORG_ID")
      Call .SetValue(CONST_ORG_CODE, "ORG_CODE")
      Call .SetValue(CONST_ORG_SUBCODE, "ORG_SUBCODE")
      Call .SetValue(CONST_ORG_NAME, "ORG_NAME")
      Call .SetValue(CONST_MAKE_CODE, "MAKE_CODE")
      Call .SetValue(CONST_MAKE_NAME, "MAKE_NAME")
      Call .SetValue(CONST_PART_TYPE_CODE, "PART_TYPE_CODE")
      Call .SetValue(CONST_PART_TYPE_NAME, "PART_TYPE_NAME")
      Call .SetValue(CONST_PART_CODE, "PART_CODE")
      Call .SetValue(CONST_PART_NAME, "PART_NAME")
      Call .SetValue(CONST_LAST_REC_DATE, "LAST_REC_DATE")
      Call .SetValue(CONST_UNIT_CODE, "UNIT_CODE")
      Call .SetValue(CONST_UNIT_SHORT_NAME, "UNIT_SHORT_NAME")
      Call .SetValue(CONST_UNIT_PRICE, "UNIT_PRICE")
      Call .SetValue(CONST_QUANTITY, "QUANTITY")
      Call .SetValue(CONST_TOTAL_PRICE, "TOTAL_PRICE")
      
      For i = 1 To lngRowCount
         pData(CONST_SEQUENCE) = i
         pData(CONST_ORG_ID) = .GetValue(CONST_ORG_ID)
         pData(CONST_ORG_CODE) = .GetValue(CONST_ORG_CODE)
         pData(CONST_ORG_SUBCODE) = .GetValue(CONST_ORG_SUBCODE)
         pData(CONST_ORG_NAME) = .GetValue(CONST_ORG_NAME)
         pData(CONST_MAKE_CODE) = .GetValue(CONST_MAKE_CODE)
         pData(CONST_MAKE_NAME) = .GetValue(CONST_MAKE_NAME)
         pData(CONST_PART_TYPE_CODE) = .GetValue(CONST_PART_TYPE_CODE)
         pData(CONST_PART_TYPE_NAME) = .GetValue(CONST_PART_TYPE_NAME)
         pData(CONST_PART_CODE) = .GetValue(CONST_PART_CODE)
         pData(CONST_PART_NAME) = .GetValue(CONST_PART_NAME)
         pData(CONST_LAST_REC_DATE) = ThaiDate(.GetValue(CONST_LAST_REC_DATE))
         pData(CONST_UNIT_CODE) = .GetValue(CONST_UNIT_CODE)
         pData(CONST_UNIT_SHORT_NAME) = .GetValue(CONST_UNIT_SHORT_NAME)
         pData(CONST_UNIT_PRICE) = Format_Number(.GetValue(CONST_UNIT_PRICE), 2, True)
         pData(CONST_QUANTITY) = Format_Number(.GetValue(CONST_QUANTITY), 0, True)
         pData(CONST_TOTAL_PRICE) = Format_Number(.GetValue(CONST_TOTAL_PRICE), 2, True)
         
         pData(CONST_ORG_FULLCODE) = Format_Org(pData(CONST_ORG_CODE) & pData(CONST_ORG_SUBCODE), True)
         
         mCArray.Add (pData)
      Next i
   End With
   
   mCGridEx.Rebind
   
   SearchMonthRemain = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "SearchMonthRemain")
   Err.Raise gErrhandler.LastErrNo, "SearchMonthRemain", gErrhandler.LastErrMsg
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
