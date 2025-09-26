VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS304s 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ข้อมูลเงินยืมทดรองจ่าย [frmACCS304s]"
   ClientHeight    =   7110
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   11715
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7110
   ScaleWidth      =   11715
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame fraCondition 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   2325
      Left            =   52
      TabIndex        =   19
      Top             =   30
      Width           =   11580
      Begin VB.ComboBox cboBorrowStatus 
         Height          =   315
         Left            =   5850
         Style           =   2  'Dropdown List
         TabIndex        =   34
         Top             =   1440
         Width           =   2145
      End
      Begin VB.CommandButton cmdOrg 
         Caption         =   "..."
         Height          =   315
         Left            =   1815
         TabIndex        =   1
         TabStop         =   0   'False
         Top             =   315
         Width           =   375
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   315
         Left            =   9900
         TabIndex        =   16
         Top             =   315
         Width           =   1500
      End
      Begin VB.CommandButton cmdDate 
         Height          =   315
         Index           =   1
         Left            =   8885
         Style           =   1  'Graphical
         TabIndex        =   8
         TabStop         =   0   'False
         Top             =   690
         Width           =   375
      End
      Begin VB.CommandButton cmdDate 
         Height          =   315
         Index           =   0
         Left            =   6980
         Style           =   1  'Graphical
         TabIndex        =   6
         TabStop         =   0   'False
         Top             =   690
         Width           =   375
      End
      Begin VB.CommandButton cmdClear 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   315
         Left            =   9900
         TabIndex        =   17
         Top             =   660
         Width           =   1500
      End
      Begin VB.CommandButton cmdDate 
         Height          =   315
         Index           =   2
         Left            =   2255
         Style           =   1  'Graphical
         TabIndex        =   12
         TabStop         =   0   'False
         Top             =   1440
         Width           =   375
      End
      Begin VB.CommandButton cmdDate 
         Height          =   315
         Index           =   3
         Left            =   4235
         Style           =   1  'Graphical
         TabIndex        =   14
         TabStop         =   0   'False
         Top             =   1440
         Width           =   375
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   315
         Index           =   0
         Left            =   5850
         TabIndex        =   5
         Top             =   690
         Width           =   1100
         _ExtentX        =   1931
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   315
         Index           =   1
         Left            =   7755
         TabIndex        =   7
         Top             =   690
         Width           =   1100
         _ExtentX        =   1931
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtOrgName 
         Height          =   315
         Left            =   2220
         TabIndex        =   2
         TabStop         =   0   'False
         Top             =   315
         Width           =   7035
         _ExtentX        =   12409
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
         Left            =   1125
         TabIndex        =   0
         Top             =   315
         Width           =   660
         _ExtentX        =   1164
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtDocNoTo 
         Height          =   315
         Left            =   3105
         TabIndex        =   4
         Top             =   690
         Width           =   1505
         _ExtentX        =   2646
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxLength       =   20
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
      Begin EMS.SmartTextBox txtApproveAmtFrom 
         Height          =   315
         Left            =   1125
         TabIndex        =   9
         Top             =   1065
         Width           =   1505
         _ExtentX        =   2646
         _ExtentY        =   556
         Alignment       =   1
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         InputStyle      =   2
         MaxLength       =   16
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
         Index           =   2
         Left            =   1125
         TabIndex        =   11
         Top             =   1440
         Width           =   1100
         _ExtentX        =   1931
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   315
         Index           =   3
         Left            =   3105
         TabIndex        =   13
         Top             =   1440
         Width           =   1100
         _ExtentX        =   1931
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtApproveAmtTo 
         Height          =   315
         Left            =   3105
         TabIndex        =   10
         Top             =   1065
         Width           =   1505
         _ExtentX        =   2646
         _ExtentY        =   556
         Alignment       =   1
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         InputStyle      =   2
         MaxLength       =   16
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
      Begin EMS.SmartTextBox txtBorrowDesc 
         Height          =   315
         Left            =   1125
         TabIndex        =   15
         Top             =   1815
         Width           =   8145
         _ExtentX        =   14367
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxLength       =   250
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
      Begin EMS.SmartTextBox txtDocNoFrom 
         Height          =   315
         Left            =   1110
         TabIndex        =   3
         Top             =   690
         Width           =   1500
         _ExtentX        =   2646
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxLength       =   20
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
      Begin EMS.ComboSelect cboBorrowName 
         Height          =   315
         Left            =   5850
         TabIndex        =   33
         Top             =   1065
         Width           =   3435
         _ExtentX        =   6059
         _ExtentY        =   556
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         RoleName        =   "ผู้ยืม"
      End
      Begin VB.Label lblBorrowStatus 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "สถานะ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   5340
         TabIndex        =   35
         Top             =   1440
         Width           =   465
      End
      Begin VB.Label lblBorrowDesc 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "รายละเอียด"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   255
         TabIndex        =   32
         Top             =   1815
         Width           =   810
      End
      Begin VB.Label lblApproveAmtFrom 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "จำนวนเงิน "
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   255
         TabIndex        =   31
         Top             =   1065
         Width           =   810
      End
      Begin VB.Label lblOrg 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "หน่วยงาน"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   375
         TabIndex        =   30
         Top             =   315
         Width           =   690
      End
      Begin VB.Label lblDocNoFrom 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "เลขที่สัญญา"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   270
         TabIndex        =   29
         Top             =   690
         Width           =   795
      End
      Begin VB.Label lblDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   1
         Left            =   7515
         TabIndex        =   28
         Top             =   690
         Width           =   180
      End
      Begin VB.Label lblDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่สัญญา"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   0
         Left            =   5055
         TabIndex        =   27
         Top             =   690
         Width           =   750
      End
      Begin VB.Label lblDocNoTo 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   2865
         TabIndex        =   26
         Top             =   690
         Width           =   180
      End
      Begin VB.Label lblDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   3
         Left            =   2865
         TabIndex        =   25
         Top             =   1440
         Width           =   180
      End
      Begin VB.Label lblDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "กำหนดส่งคืน"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   2
         Left            =   165
         TabIndex        =   24
         Top             =   1440
         Width           =   900
      End
      Begin VB.Label lblApproveAmtTo 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   2865
         TabIndex        =   23
         Top             =   1065
         Width           =   180
      End
      Begin VB.Label lblOfficer 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ผู้ยืม "
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   5445
         TabIndex        =   22
         Top             =   1065
         Width           =   360
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10340
      TabIndex        =   21
      Top             =   6690
      Width           =   1300
   End
   Begin VB.CommandButton cmdChoose 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   60
      TabIndex        =   20
      Top             =   6690
      Width           =   1300
   End
   Begin GridEX20.GridEX grdData 
      Height          =   4215
      Left            =   60
      TabIndex        =   18
      Top             =   2415
      Width           =   11580
      _ExtentX        =   20426
      _ExtentY        =   7435
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      HeaderStyle     =   3
      MethodHoldFields=   -1  'True
      AllowEdit       =   0   'False
      BorderStyle     =   3
      GroupByBoxVisible=   0   'False
      RowHeaders      =   -1  'True
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmACCS304s.frx":0000
      FormatStyle(2)  =   "frmACCS304s.frx":015C
      FormatStyle(3)  =   "frmACCS304s.frx":020C
      FormatStyle(4)  =   "frmACCS304s.frx":02C0
      FormatStyle(5)  =   "frmACCS304s.frx":0398
      FormatStyle(6)  =   "frmACCS304s.frx":0450
      ImageCount      =   0
      PrinterProperties=   "frmACCS304s.frx":0530
   End
End
Attribute VB_Name = "frmACCS304s"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS304s"
Private Const SCREEN_ID = "ACCS304s"
Private Const TITLE_NAME = "ข้อมูลเงินยืมทดรองจ่าย"

Private Enum GCOL
   C_DOC_DATE
   C_DOC_NO
   C_BORROW_NAME
   C_BORROW_POS
   C_APPROVE_AMT
   C_DUE_DATE
   C_STATUS
   C_ORG_ID
   C_ORG_FULLCODE
   C_ORG_NAME
   C_BORROW_ID
   C_BORROW_DESC
   C_REC_AMT
   C_BORROW_AMT
   C_COMPLETE_FLAG
   C_OVER_DUE
   C_COUNT
End Enum

Private Const CA_DOC_DATE_FROM As Integer = 0
Private Const CA_DOC_DATE_TO As Integer = 1
Private Const CA_DUE_DATE_FROM As Integer = 2
Private Const CA_DUE_DATE_TO As Integer = 3

Private Const CBO_BORROW_STATUS_ARREARS_FLAG As Integer = 0
Private Const CBO_BORROW_STATUS_ELAPSE_FLAG As Integer = 1
Private Const CBO_BORROW_STATUS_COMPLETE_FLAG As Integer = 2
Private Const CBO_BORROW_STATUS_CANCEL_FLAG As Integer = 3
Private Const CBO_BORROW_STATUS_ALL As Integer = 4

Private Const SVO_FOR_RV As String = "1"

Private mCArray As CgrdArray
Private mCGridEX As CGridEX

Private mSelected As Boolean
Private mBorrowID As String
Private mDocNo As String
Private mDocDate As String
Private mOrgID As String
Private mOrgFullCode As String
Private mOrgName As String
Private mOfficerID As String
Private mBorrowName As String
Private mBorrowPos As String
Private mBorrowDesc As String
Private mApproveAmt As String
Private mBorrowAmt As String
Private mDueDate As String
Private mRecAmt As String
Private mLockOrg As Boolean
Private mFromSearch As Boolean
Private mCompleteFlag As Boolean
Private mFlagFromRV As Boolean


'###############################################
'##                                              Property                                                    ##
'###############################################

Public Property Get P_SELECTED() As Boolean
   P_SELECTED = mSelected
End Property

Public Property Get P_BORROW_ID() As String
   P_BORROW_ID = mBorrowID
End Property

Public Property Get P_DOC_NO() As String
   P_DOC_NO = mDocNo
End Property

Public Property Get P_DOC_DATE() As String
   P_DOC_DATE = mDocDate
End Property

Public Property Get P_ORG_ID() As String
   P_ORG_ID = mOrgID
End Property

Public Property Get P_ORG_FULLCODE() As String
   P_ORG_FULLCODE = mOrgFullCode
End Property

Public Property Get P_ORG_NAME() As String
   P_ORG_NAME = mOrgName
End Property

Public Property Get P_BORROW_NAME() As String
   P_BORROW_NAME = mBorrowName
End Property

Public Property Get P_BORROW_POS() As String
   P_BORROW_POS = mBorrowPos
End Property

Public Property Get P_BORROW_DESC() As String
   P_BORROW_DESC = mBorrowDesc
End Property

Public Property Get P_BORROW_AMT() As String
   P_BORROW_AMT = mBorrowAmt
End Property

Public Property Get P_APPROVE_AMT() As String
   P_APPROVE_AMT = mApproveAmt
End Property

Public Property Get P_DUE_DATE() As String
   P_DUE_DATE = mDueDate
End Property

Public Property Get P_REC_AMT() As String
   P_REC_AMT = mRecAmt
End Property

Public Property Let P_LOCK_ORG(value As Boolean)
   mLockOrg = value
End Property

Public Property Let P_ORG_CODE(value As String)
   mskOrgCode.Text = value
End Property

Public Property Let P_ORG_ID(value As String)
   mOrgID = value
End Property

Public Property Let P_ORG_NAME(value As String)
   txtOrgName.Text = value
End Property

Public Property Let P_COMPLETE_FLAG(value As Boolean)
   mCompleteFlag = value
End Property

Public Property Let P_FLAG_FROM_RV(value As Boolean)
   mFlagFromRV = value
End Property


'###############################################
'##                                          Form Event                                                  ##
'###############################################

Private Sub Form_Load()
On Error GoTo ErrHandle

   Set mLock = New clsLockUI
   Call mLock.Init(Me)
   
   Call InitForm_Style(Me, blnSetGrid:=True)
   Call InitialGrid
   Call SetControlProperty
   Call SetTabIndex
   Call InitialData

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   Err.Raise gErrhandler.LastErrNo, "Form_Load", gErrhandler.LastErrMsg
End Sub


'###############################################
'##                                Command Button Event                                    ##
'###############################################

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If Not ValidateCondition Then
      GoTo BEFORE_EXIT
   End If
   
   If Not ListBorrow Then
      GoTo BEFORE_EXIT
   End If
   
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

Private Sub cmdClear_Click()
On Error GoTo ErrHandle
   
   Call ClearCondition
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdClear_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdChoose_Click()
On Error GoTo ErrHandle
   
   Call ChooseClick
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdChoose_Click")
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

Private Sub cmdOrg_Click()
On Error GoTo ErrHandle
   
   Call OnCmdOrgClick(mskOrgCode, txtOrgName)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrg_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDate_Click(Index As Integer)
On Error GoTo ErrHandle
   
   Call ClickCalendar(mskDate(Index))
   
   mLock.UnlockUI
   If mskDate(Index).Enabled Then
      mskDate(Index).SetFocus
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDate_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


'###############################################
'##                                     Common Event                                               ##
'###############################################

Private Sub cboBorrowName_Change()
On Error GoTo ErrHandle
   
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboBorrowName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboBorrowName_Click()
On Error GoTo ErrHandle
   
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboBorrowName_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboBorrowStatus_Click()
On Error GoTo ErrHandle
   
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboBorrowStatus_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_DblClick()
On Error GoTo ErrHandle
   
   Call ChooseClick
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_DblClick")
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

Private Sub mskOrgCode_Change()
On Error GoTo ErrHandle
   
   txtOrgName.Text = ""
   mskOrgCode.tag = ""
   
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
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
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Dim clsOrg As clsOrg
   
   If KeyAscii <> vbKeyReturn Then
      GoTo BEFORE_EXIT
   End If
   
   Set clsOrg = New clsOrg
   If Not GetOrg_Acc(clsOrg, mskOrgCode) Then
      GoTo BEFORE_EXIT
   End If
   
   mskOrgCode.Text = clsOrg.ORG_FULLCODE
   txtOrgName.Text = clsOrg.ORG_NAME
   mskOrgCode.tag = clsOrg.ORG_ID
   
BEFORE_EXIT:
   Set clsOrg = Nothing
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

Private Sub txtApproveAmtFrom_Change()
On Error GoTo ErrHandle
   
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtApproveAmtFrom_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtApproveAmtFrom_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtApproveAmtFrom)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtApproveAmtFrom_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtApproveAmtTo_Change()
On Error GoTo ErrHandle
   
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtApproveAmtTo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtApproveAmtTo_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtApproveAmtTo)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtApproveAmtTo_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtBorrowDesc_Change()
On Error GoTo ErrHandle
   
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtBorrowDesc_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtBorrowDesc_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtBorrowDesc)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtBorrowDesc_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDocNoFrom_Change()
On Error GoTo ErrHandle
   
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNoFrom_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDocNoFrom_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtDocNoFrom)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNoFrom_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDocNoTo_Change()
On Error GoTo ErrHandle
   
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNoTo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDocNoTo_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtDocNoTo)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNoTo_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


'###############################################
'##                                         Sub & Function                                            ##
'###############################################

Private Sub InitialGrid()
On Error GoTo ErrHandle
   
   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, True, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่", 11, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่", 15, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้ยืม", 18, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ตำแหน่ง", 20, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงิน", 14, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "กำหนดส่งคืน", 12, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 10, jgexAlignCenter)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ORG_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ORG_FULLCODE", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ORG_NAME", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "BORROW_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "BORROW_DESC", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "REC_AMT", 0, jgexAlignCenter, , , False)

   m_TotalWidth = 100

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   Call mCArray.Init(GCOL.C_COUNT)
   Call mCGridEX.InitObject(grdData, mCArray, , False)

   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitialGrid")
   Err.Raise gErrhandler.LastErrNo, "InitialGrid", gErrhandler.LastErrMsg
End Sub

Private Sub SetControlProperty()
On Error GoTo ErrHandle
   
   Dim i As Integer
   
   Call ResetControlProperty(Me)
   
   For i = 0 To cmdDate.count - 1
      cmdDate(i).Picture = LoadResPicture("CALENDAR", 0)
   Next i
   
   cboBorrowName.Clone = gCboOfficer
   cboBorrowName.LockLevel = cbsOffice
   
   txtDocNoFrom.maxLength = 20
   txtDocNoTo.maxLength = 20
   txtBorrowDesc.maxLength = 250
   
   txtApproveAmtFrom.InputStyle = eCurrency
   txtApproveAmtTo.InputStyle = eCurrency
   
   txtApproveAmtFrom.MaxValue = 9999999999999.99
   txtApproveAmtTo.MaxValue = 9999999999999.99
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetControlProperty")
   Err.Raise gErrhandler.LastErrNo, "SetControlProperty", gErrhandler.LastErrMsg
End Sub

Private Sub SetTabIndex()
On Error GoTo ErrHandle
   
   Dim Index As Integer
   
   Index = 0
   mskOrgCode.tabIndex = Index
   Index = Index + 1
   cmdOrg.tabIndex = Index
   Index = Index + 1
   txtOrgName.tabIndex = Index
   Index = Index + 1
   txtDocNoFrom.tabIndex = Index
   Index = Index + 1
   txtDocNoTo.tabIndex = Index
   Index = Index + 1
   mskDate(CA_DOC_DATE_FROM).tabIndex = Index
   Index = Index + 1
   cmdDate(CA_DOC_DATE_FROM).tabIndex = Index
   Index = Index + 1
   mskDate(CA_DOC_DATE_TO).tabIndex = Index
   Index = Index + 1
   cmdDate(CA_DOC_DATE_TO).tabIndex = Index
   Index = Index + 1
   txtApproveAmtFrom.tabIndex = Index
   Index = Index + 1
   txtApproveAmtTo.tabIndex = Index
   Index = Index + 1
   cboBorrowName.tabIndex = Index
   Index = Index + 1
   mskDate(CA_DUE_DATE_FROM).tabIndex = Index
   Index = Index + 1
   cmdDate(CA_DUE_DATE_FROM).tabIndex = Index
   Index = Index + 1
   mskDate(CA_DUE_DATE_TO).tabIndex = Index
   Index = Index + 1
   cmdDate(CA_DUE_DATE_TO).tabIndex = Index
   Index = Index + 1
   cboBorrowStatus.tabIndex = Index
   Index = Index + 1
   txtBorrowDesc.tabIndex = Index
   Index = Index + 1
   cmdSearch.tabIndex = Index
   Index = Index + 1
   cmdClear.tabIndex = Index
   Index = Index + 1
   grdData.tabIndex = Index
   Index = Index + 1
   cmdChoose.tabIndex = Index
   Index = Index + 1
   cmdExit.tabIndex = Index
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabIndex")
   Err.Raise gErrhandler.LastErrNo, "SetTabIndex", gErrhandler.LastErrMsg
End Sub

Private Sub InitialData()
On Error GoTo ErrHandle
   
   Me.Caption = TITLE_NAME & " [" & SCREEN_ID & "]"
   Screen.MousePointer = vbDefault
   
   mSelected = False
   cmdChoose.Enabled = False
   
   If mLockOrg Then
      mskOrgCode.Enabled = False
      cmdOrg.Enabled = False
   ElseIf gUser.ORG_CENTER = gOrgCenter.Org_Center_Y_Code Then
      mskOrgCode.Enabled = True
      cmdOrg.Enabled = True
   Else
      mskOrgCode.Enabled = False
      cmdOrg.Enabled = False
   End If
   
   mskOrgCode.Text = Format_Org(gUser.ORG_FULLCODE)
   txtOrgName.Text = gUser.ORG_NAME
   mskOrgCode.tag = gUser.ORG_ID
   
   cboBorrowStatus.Clear
   cboBorrowStatus.AddItem BORROW_STATUS_ARREARS_FLAG_DESC
   cboBorrowStatus.AddItem BORROW_STATUS_ELAPSE_FLAG_DESC
   cboBorrowStatus.AddItem BORROW_STATUS_COMPLETE_FLAG_DESC
   If Not mFlagFromRV Then
      cboBorrowStatus.AddItem BORROW_STATUS_CANCEL_FLAG_DESC
   End If
   cboBorrowStatus.AddItem ALL_DESC
   If Not mFlagFromRV Then
      cboBorrowStatus.listindex = CBO_BORROW_STATUS_ALL
   Else
      cboBorrowStatus.listindex = CBO_BORROW_STATUS_ARREARS_FLAG
      cboBorrowStatus.Enabled = False
   End If
   
   If mCompleteFlag Then
      cboBorrowStatus.listindex = CBO_BORROW_STATUS_COMPLETE_FLAG
      cboBorrowStatus.Enabled = False
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitialData")
   Err.Raise gErrhandler.LastErrNo, "InitialData", gErrhandler.LastErrMsg
End Sub

Private Sub ClearCondition()
On Error GoTo ErrHandle
   
   Dim obj As control
   
   For Each obj In Me
      
      If TypeOf obj Is SmartTextBox Then
         If obj.name = txtOrgName.name And mskOrgCode.Enabled = False Then
            ' Do Nothing
         Else
            obj.Text = ""
            obj.tag = ""
         End If
      ElseIf TypeOf obj Is MaskEdBox Then
         If obj.name = mskOrgCode.name And mskOrgCode.Enabled = False Then
            ' Do Nothing
         Else
            obj.Text = ClearMskEd(obj)
            obj.tag = ""
         End If
      ElseIf TypeOf obj Is ComboBox Then
         If Not mCompleteFlag Then
            If Not mFlagFromRV Then
               obj.listindex = CBO_BORROW_STATUS_ALL
            Else
               obj.listindex = CBO_BORROW_STATUS_ALL - 1
            End If
         Else
            obj.listindex = CBO_BORROW_STATUS_COMPLETE_FLAG
         End If
      ElseIf TypeOf obj Is ComboSelect Then
         obj.listindex = -1
         obj.Text = ""
      End If
   Next
   
   mOfficerID = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearCondition")
   Err.Raise gErrhandler.LastErrNo, "ClearCondition", gErrhandler.LastErrMsg
End Sub

Private Sub ClearGrid()
On Error GoTo ErrHandle
   
   If mCArray.ItemCount = 0 Then
      GoTo BEFORE_EXIT
   End If
   
   mCArray.Clear
   mCGridEX.Rebind
   
   cmdChoose.Enabled = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   Err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Sub

Private Sub ChooseClick()
On Error GoTo ErrHandle
   
   If grdData.Row <= 0 Then
      GoTo BEFORE_EXIT
   End If
   
   mSelected = True
   mBorrowID = mCArray(grdData.Row, GCOL.C_BORROW_ID)
   mDocNo = mCArray(grdData.Row, GCOL.C_DOC_NO)
   mDocDate = mCArray(grdData.Row, GCOL.C_DOC_DATE)
   mOrgID = mCArray(grdData.Row, GCOL.C_ORG_ID)
   mOrgFullCode = mCArray(grdData.Row, GCOL.C_ORG_FULLCODE)
   mOrgName = mCArray(grdData.Row, GCOL.C_ORG_NAME)
   mBorrowName = mCArray(grdData.Row, GCOL.C_BORROW_NAME)
   mBorrowPos = mCArray(grdData.Row, GCOL.C_BORROW_POS)
   mBorrowDesc = mCArray(grdData.Row, GCOL.C_BORROW_DESC)
   mApproveAmt = mCArray(grdData.Row, GCOL.C_APPROVE_AMT)
   mDueDate = mCArray(grdData.Row, GCOL.C_DUE_DATE)
   mRecAmt = mCArray(grdData.Row, GCOL.C_REC_AMT)
   mBorrowAmt = mCArray(grdData.Row, GCOL.C_BORROW_AMT)
   
   Unload Me
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ChooseClick")
   Err.Raise gErrhandler.LastErrNo, "ChooseClick", gErrhandler.LastErrMsg
End Sub

Private Function EncodeBorrowStatus(Index As Integer) As String
On Error GoTo ErrHandle
   
   If Not mFlagFromRV Then
      Select Case Index
         Case CBO_BORROW_STATUS_ARREARS_FLAG
            EncodeBorrowStatus = BORROW_STATUS_ARREARS_FLAG
         Case CBO_BORROW_STATUS_ELAPSE_FLAG
            EncodeBorrowStatus = BORROW_STATUS_ELAPSE_FLAG
         Case CBO_BORROW_STATUS_COMPLETE_FLAG
            EncodeBorrowStatus = BORROW_STATUS_COMPLETE_FLAG
         Case CBO_BORROW_STATUS_CANCEL_FLAG
            EncodeBorrowStatus = BORROW_STATUS_CANCEL_FLAG
         Case CBO_BORROW_STATUS_ALL
            EncodeBorrowStatus = ""
      End Select
      
   Else
      Select Case Index
         Case CBO_BORROW_STATUS_ARREARS_FLAG
            EncodeBorrowStatus = BORROW_STATUS_ARREARS_FLAG
         Case CBO_BORROW_STATUS_ELAPSE_FLAG
            EncodeBorrowStatus = BORROW_STATUS_ELAPSE_FLAG
         Case CBO_BORROW_STATUS_COMPLETE_FLAG
            EncodeBorrowStatus = BORROW_STATUS_COMPLETE_FLAG
         Case CBO_BORROW_STATUS_ALL
            EncodeBorrowStatus = ""
      End Select
      
   End If
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EncodeBorrowStatus")
   Err.Raise gErrhandler.LastErrNo, "EncodeBorrowStatus", gErrhandler.LastErrMsg
End Function

Private Function DecodeStatus(status As String, completeFlag As String, overDue As String) As String
On Error GoTo ErrHandle
   
'Public Const BORROW_STATUS_ARREARS_FLAG_DESC As String = "สัญญาที่ยังส่งคืนไม่ครบ"
'Public Const BORROW_STATUS_ELAPSE_FLAG_DESC As String = "สัญญาที่เกินกำหนดส่งคืน"
'Public Const BORROW_STATUS_COMPLETE_FLAG_DESC As String = "สัญญาที่คืนเงินครบแล้ว"
'Public Const BORROW_STATUS_CANCEL_FLAG_DESC As String = "สัญญาที่ถูกยกเลิก"
   
   If status = STATUS_NORMAL And completeFlag = STATUS_CANCEL Then
      DecodeStatus = BORROW_STATUS_ARREARS_FLAG_DESC
   ElseIf status = STATUS_NORMAL And completeFlag = STATUS_NORMAL Then
      DecodeStatus = BORROW_STATUS_COMPLETE_FLAG_DESC
   ElseIf status = STATUS_NORMAL And completeFlag = STATUS_CANCEL And overDue = STATUS_NORMAL Then
      DecodeStatus = BORROW_STATUS_ELAPSE_FLAG_DESC
   ElseIf status = STATUS_CANCEL Then
      DecodeStatus = BORROW_STATUS_CANCEL_FLAG_DESC
   End If
   
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DecodeStatus")
   Err.Raise gErrhandler.LastErrNo, "DecodeStatus", gErrhandler.LastErrMsg
End Function

Private Function ValidateCondition() As Boolean
On Error GoTo ErrHandle
   
   Dim enErrType As Enum_ErrorType
   
   ValidateCondition = False
   
   If Not AccValidate_Org_Ex(mskOrgCode, txtOrgName, lblOrg.Caption, True) Then
      mLock.UnlockUI
      If mskOrgCode.Enabled Then
         mskOrgCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_TextBox_FromTo(txtDocNoFrom, txtDocNoTo, "เลขที่สัญญา (จาก)", "เลขที่สัญญา (ถึง)", False, False, TextBoxStyle_String, enErrType) Then
      mLock.UnlockUI
      Select Case enErrType
         Case ERR_TYPE_FROM
            If txtDocNoFrom.Enabled Then
               txtDocNoFrom.SetFocus
            End If
         Case ERR_TYPE_TO
            If txtDocNoTo.Enabled Then
               txtDocNoTo.SetFocus
            End If
      End Select
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date_FromTo_Ex(mskDate(CA_DOC_DATE_FROM), mskDate(CA_DOC_DATE_TO), "วันที่สัญญา (จาก)", "วันที่สัญญา (ถึง)", False, False, False, enErrType) Then
      mLock.UnlockUI
      Select Case enErrType
         Case ERR_TYPE_FROM
            If mskDate(CA_DOC_DATE_FROM).Enabled Then
               mskDate(CA_DOC_DATE_FROM).SetFocus
            End If
         Case ERR_TYPE_TO
            If mskDate(CA_DOC_DATE_TO).Enabled Then
               mskDate(CA_DOC_DATE_TO).SetFocus
            End If
      End Select
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_TextBox_FromTo(txtApproveAmtFrom, txtApproveAmtTo, "จำนวนเงิน (จาก)", "จำนวนเงิน (ถึง)", False, False, TextBoxStyle_Number, enErrType) Then
      mLock.UnlockUI
      Select Case enErrType
         Case ERR_TYPE_FROM
            If txtApproveAmtFrom.Enabled Then
               txtApproveAmtFrom.SetFocus
            End If
         Case ERR_TYPE_TO
            If txtApproveAmtTo.Enabled Then
               txtApproveAmtTo.SetFocus
            End If
      End Select
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date_FromTo_Ex(mskDate(CA_DUE_DATE_FROM), mskDate(CA_DUE_DATE_TO), "กำหนดส่งคืน (จาก)", "กำหนดส่งคืน (ถึง)", False, False, False, enErrType) Then
      mLock.UnlockUI
      Select Case enErrType
         Case ERR_TYPE_FROM
            If mskDate(CA_DUE_DATE_FROM).Enabled Then
               mskDate(CA_DUE_DATE_FROM).SetFocus
            End If
         Case ERR_TYPE_TO
            If mskDate(CA_DUE_DATE_TO).Enabled Then
               mskDate(CA_DUE_DATE_TO).SetFocus
            End If
      End Select
      GoTo BEFORE_EXIT
   End If
   
   ValidateCondition = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateCondition")
   Err.Raise gErrhandler.LastErrNo, "ValidateCondition", gErrhandler.LastErrMsg
End Function

Private Function ListBorrow() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim i As Integer
   Dim lngRowCount As Long
   Dim lngColCount As Long
   Dim strData() As String
   Dim cls As clsPipeData
   
   Dim strServiceOption As String
   Dim strOrgID As String
   Dim strDocNoFrom As String
   Dim strDocNoTo As String
   Dim strDocDateFrom As String
   Dim strDocDateTo As String
   Dim strApproveAmtFrom As String
   Dim strApproveAmtTo As String
   Dim strBorrowName As String
   Dim strDueDateFrom As String
   Dim strDueDateTo As String
   Dim strBorrowDesc As String
   Dim strBorrowStatus As String
   Dim strDocStatus As String

   ListBorrow = False
   
   strServiceName = "A3_LstBorrow"
   
   mCArray.Clear
   mCGridEX.Rebind

   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   strServiceOption = IIf(mFlagFromRV = True, SVO_FOR_RV, "")
   strOrgID = mskOrgCode.tag
   strDocNoFrom = txtDocNoFrom.Text
   strDocNoTo = txtDocNoTo.Text
   strDocDateFrom = DateDMY2YMD(mskDate(CA_DOC_DATE_FROM).Text)
   strDocDateTo = DateDMY2YMD(mskDate(CA_DOC_DATE_TO).Text)
   strApproveAmtFrom = IIf(Len(txtApproveAmtFrom.Text) = 0, "", Format_Number(txtApproveAmtFrom.Text, 2, False))
   strApproveAmtTo = IIf(Len(txtApproveAmtTo.Text) = 0, "", Format_Number(txtApproveAmtTo.Text, 2, False))
   strBorrowName = cboBorrowName.Text
   strDueDateFrom = DateDMY2YMD(mskDate(CA_DUE_DATE_FROM).Text)
   strDueDateTo = DateDMY2YMD(mskDate(CA_DUE_DATE_TO).Text)
   strBorrowDesc = txtBorrowDesc.Text
   strBorrowStatus = EncodeBorrowStatus(cboBorrowStatus.listindex)
   strDocStatus = IIf(mCompleteFlag, FLAG_N, "")
   
   If Not SASDAddVar(gSaSc, lngSin, "SERVICE_OPTION", strServiceOption) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", strOrgID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "DOC_NO_FROM", strDocNoFrom) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "DOC_NO_TO", strDocNoTo) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "DOC_DATE_FROM", strDocDateFrom) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "DOC_DATE_TO", strDocDateTo) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "APPROVE_AMT_FROM", strApproveAmtFrom) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "APPROVE_AMT_TO", strApproveAmtTo) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "BORROW_NAME", strBorrowName) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "DUE_DATE_FROM", strDueDateFrom) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "DUE_DATE_TO", strDueDateTo) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "BORROW_DESC", strBorrowDesc) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "BORROW_STATUS", strBorrowStatus) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "DOC_STATUS", strDocStatus) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
      
   If Not SASDShow_Return_Get(gSaSc, lngSout, lngRetCode, strRetMsg, True) Then
      GoTo BEFORE_EXIT
   End If

   lngRowCount = val(SASDGetValue(gSaSc, lngSout, "ROW_COUNT"))
   lngColCount = val(SASDGetValue(gSaSc, lngSout, "COL_COUNT"))
   ReDim strData(GCOL.C_COUNT) As String
   Set cls = New clsPipeData
   
   With cls
      If Not .Init(gSaSc, ColumnPipe, lngRowCount, GCOL.C_COUNT, lngSout) Then
         GoTo BEFORE_EXIT
      End If
      
      Call .SetValue(GCOL.C_BORROW_ID, "BORROW_ID")
      Call .SetValue(GCOL.C_ORG_ID, "ORG_ID")
      Call .SetValue(GCOL.C_ORG_FULLCODE, "ORG_FULLCODE")
      Call .SetValue(GCOL.C_ORG_NAME, "ORG_NAME")
      Call .SetValue(GCOL.C_DOC_NO, "DOC_NO")
      Call .SetValue(GCOL.C_DOC_DATE, "DOC_DATE")
      Call .SetValue(GCOL.C_BORROW_NAME, "BORROW_NAME")
      Call .SetValue(GCOL.C_BORROW_POS, "BORROW_POS")
      Call .SetValue(GCOL.C_APPROVE_AMT, "APPROVE_AMT")
      Call .SetValue(GCOL.C_DUE_DATE, "DUE_DATE")
      Call .SetValue(GCOL.C_BORROW_DESC, "BORROW_DESC")
      Call .SetValue(GCOL.C_REC_AMT, "REC_AMT")
      Call .SetValue(GCOL.C_STATUS, "STATUS")
      Call .SetValue(GCOL.C_BORROW_AMT, "BORROW_AMT")
      Call .SetValue(GCOL.C_COMPLETE_FLAG, "COMPLETE_FLAG")
      Call .SetValue(GCOL.C_OVER_DUE, "OVER_DUE")
      
      For i = 1 To lngRowCount
         strData(GCOL.C_BORROW_ID) = .GetValue(GCOL.C_BORROW_ID)
         strData(GCOL.C_ORG_ID) = .GetValue(GCOL.C_ORG_ID)
         strData(GCOL.C_ORG_FULLCODE) = .GetValue(GCOL.C_ORG_FULLCODE)
         strData(GCOL.C_ORG_NAME) = .GetValue(GCOL.C_ORG_NAME)
         strData(GCOL.C_DOC_NO) = .GetValue(GCOL.C_DOC_NO)
         strData(GCOL.C_DOC_DATE) = ThaiDate(.GetValue(GCOL.C_DOC_DATE))
         strData(GCOL.C_BORROW_NAME) = .GetValue(GCOL.C_BORROW_NAME)
         strData(GCOL.C_BORROW_POS) = .GetValue(GCOL.C_BORROW_POS)
         strData(GCOL.C_APPROVE_AMT) = Format_Number(.GetValue(GCOL.C_APPROVE_AMT))
         strData(GCOL.C_BORROW_AMT) = Format_Number(.GetValue(GCOL.C_BORROW_AMT))
         strData(GCOL.C_DUE_DATE) = ThaiDate(.GetValue(GCOL.C_DUE_DATE))
         strData(GCOL.C_BORROW_DESC) = .GetValue(GCOL.C_BORROW_DESC)
         strData(GCOL.C_REC_AMT) = Format_Number(.GetValue(GCOL.C_REC_AMT))
         strData(GCOL.C_STATUS) = DecodeStatus(.GetValue(GCOL.C_STATUS), .GetValue(GCOL.C_COMPLETE_FLAG), .GetValue(GCOL.C_OVER_DUE))
         
         If Not mCArray.Add(strData) Then
            GoTo BEFORE_EXIT
         End If
      Next i
   End With
   
   mCGridEX.Rebind
   
   ListBorrow = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "ListBorrow")
   Err.Raise gErrhandler.LastErrNo, "ListBorrow", gErrhandler.LastErrMsg
End Function

