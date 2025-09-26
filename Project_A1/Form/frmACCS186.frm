VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS186 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ข้อมูลเงินยืมทดรองจ่าย [frmACCS186]"
   ClientHeight    =   6555
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   11415
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6555
   ScaleWidth      =   11415
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame fraCondition 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   1940
      Left            =   52
      TabIndex        =   19
      Top             =   30
      Width           =   11340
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
         Height          =   375
         Left            =   9780
         TabIndex        =   16
         Top             =   315
         Width           =   1380
      End
      Begin VB.CommandButton cmdDate 
         Height          =   315
         Index           =   1
         Left            =   9120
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
         Height          =   375
         Left            =   9780
         TabIndex        =   17
         Top             =   700
         Width           =   1380
      End
      Begin VB.CommandButton cmdDate 
         Height          =   315
         Index           =   2
         Left            =   6980
         Style           =   1  'Graphical
         TabIndex        =   12
         TabStop         =   0   'False
         Top             =   1065
         Width           =   375
      End
      Begin VB.CommandButton cmdDate 
         Height          =   315
         Index           =   3
         Left            =   9120
         Style           =   1  'Graphical
         TabIndex        =   14
         TabStop         =   0   'False
         Top             =   1065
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
         Left            =   7995
         TabIndex        =   7
         Top             =   690
         Width           =   1095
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
         Width           =   7275
         _ExtentX        =   12832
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
         Left            =   1110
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
         Left            =   5850
         TabIndex        =   11
         Top             =   1065
         Width           =   1095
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
         Left            =   7995
         TabIndex        =   13
         Top             =   1065
         Width           =   1095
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
         Left            =   5850
         TabIndex        =   15
         Top             =   1440
         Width           =   3675
         _ExtentX        =   6482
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
         Left            =   1110
         TabIndex        =   33
         Top             =   1440
         Width           =   3520
         _ExtentX        =   6218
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
      Begin VB.Label lblBorrowDesc 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "รายละเอียด"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   4995
         TabIndex        =   32
         Top             =   1500
         Width           =   810
      End
      Begin VB.Label lblApproveAmtFrom 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "จำนวนเงิน "
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   255
         TabIndex        =   31
         Top             =   1125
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
         Top             =   375
         Width           =   690
      End
      Begin VB.Label lblDocNoFrom 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "เลขที่สัญญา"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   270
         TabIndex        =   29
         Top             =   750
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
         Left            =   7755
         TabIndex        =   28
         Top             =   750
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
         Top             =   750
         Width           =   750
      End
      Begin VB.Label lblDocNoTo 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   2865
         TabIndex        =   26
         Top             =   750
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
         Left            =   7755
         TabIndex        =   25
         Top             =   1125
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
         Left            =   4905
         TabIndex        =   24
         Top             =   1125
         Width           =   900
      End
      Begin VB.Label lblApproveAmtTo 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   2865
         TabIndex        =   23
         Top             =   1125
         Width           =   180
      End
      Begin VB.Label lblOfficer 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้ยืม "
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   705
         TabIndex        =   22
         Top             =   1500
         Width           =   360
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10092
      TabIndex        =   21
      Top             =   6140
      Width           =   1300
   End
   Begin VB.CommandButton cmdChoose 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   60
      TabIndex        =   20
      Top             =   6140
      Width           =   1300
   End
   Begin GridEX20.GridEX grdData 
      Height          =   4043
      Left            =   52
      TabIndex        =   18
      Top             =   2025
      Width           =   11340
      _ExtentX        =   20003
      _ExtentY        =   7144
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
      FormatStyle(1)  =   "frmACCS186.frx":0000
      FormatStyle(2)  =   "frmACCS186.frx":015C
      FormatStyle(3)  =   "frmACCS186.frx":020C
      FormatStyle(4)  =   "frmACCS186.frx":02C0
      FormatStyle(5)  =   "frmACCS186.frx":0398
      FormatStyle(6)  =   "frmACCS186.frx":0450
      ImageCount      =   0
      PrinterProperties=   "frmACCS186.frx":0530
   End
End
Attribute VB_Name = "frmACCS186"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS186"
Private Const SCREEN_ID = "ACCS186"
Private Const TITLE_NAME = "ข้อมูลเงินยืมทดรองจ่าย"

Private Enum GCOL
   C_DOC_DATE
   C_DOC_NO
   C_BORROW_NAME
   C_BORROW_POS
   C_APPROVE_AMT
   C_DUE_DATE
   C_ORG_ID
   C_ORG_FULLCODE
   C_ORG_NAME
   C_BORROW_ID
   C_BORROW_DESC
   C_REC_AMT
   C_COUNT
End Enum

Private Const CA_DOC_DATE_FROM As Integer = 0
Private Const CA_DOC_DATE_TO As Integer = 1
Private Const CA_DUE_DATE_FROM As Integer = 2
Private Const CA_DUE_DATE_TO As Integer = 3

Private Const CBO_BORROW_STATUS_ARREARS_FLAG As Integer = 0
Private Const CBO_BORROW_STATUS_ELAPSE_FLAG As Integer = 1
Private Const CBO_BORROW_STATUS_COMPLETE_FLAG As Integer = 2
Private Const CBO_BORROW_STATUS_ALL As Integer = 3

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
Private mDueDate As String
Private mRecAmt As String
Private mLockOrg As Boolean
Private mFromSearch As Boolean
Private mCompleteFlag As Boolean
Private mFlagFromBorrow As Boolean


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
   mskOrgCode.text = value
End Property

Public Property Let P_ORG_ID(value As String)
   mOrgID = value
End Property

Public Property Let P_ORG_NAME(value As String)
   txtOrgName.text = value
End Property

Public Property Let P_COMPLETE_FLAG(value As Boolean)
   mCompleteFlag = value
End Property

Public Property Let P_FLAG_FROM_BORROW(value As Boolean)
   mFlagFromBorrow = value
End Property


'###############################################
'##                                          Form Event                                                  ##
'###############################################

Private Sub Form_Load()
On Error GoTo ErrHandle
    
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   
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
   If Not mLock.LockUI Then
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

Private Sub cmdDate_Click(index As Integer)
On Error GoTo ErrHandle
   
   Call ClickCalendar(mskDate(index))
   
   mLock.UnlockUI
   If mskDate(index).Enabled Then
      mskDate(index).SetFocus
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

Private Sub mskDate_Change(index As Integer)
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

Private Sub mskDate_GotFocus(index As Integer)
On Error GoTo ErrHandle
   
   Call SetHighLightMaskEdBox(mskDate(index))
   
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
   
   txtOrgName.text = ""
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
   If Not mLock.LockUI Then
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
   
   mskOrgCode.text = clsOrg.ORG_FULLCODE
   txtOrgName.text = clsOrg.Org_Name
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

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่", 12, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่", 15, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้ยืม", 20, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ตำแหน่ง", 25, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงิน", 14, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "กำหนดส่งคืน", 14, jgexAlignCenter)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ORG_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ORG_FULLCODE", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ORG_NAME", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "BORROW_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "BORROW_DESC", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "REC_AMT", 0, jgexAlignCenter, , , False)

   m_TotalWidth = 100

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   Call mCArray.init(GCOL.C_COUNT)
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
   
   Dim obj As control
   Dim i As Integer
   
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.alignment = vbLeftJustify
         obj.InputStyle = eNormal
         obj.MaxLength = 0
         obj.MaxValue = 0
         obj.TabStop = True
      ElseIf TypeOf obj Is MaskEdBox Then
         obj.TabStop = True
      ElseIf TypeOf obj Is CommandButton Then
         obj.TabStop = True
      ElseIf TypeOf obj Is ComboBox Then
         obj.TabStop = True
      ElseIf TypeOf obj Is OptionButton Then
         obj.TabStop = True
      ElseIf TypeOf obj Is CheckBox Then
         obj.TabStop = True
      End If
   Next
   
   For i = 0 To cmdDate.count - 1
      cmdDate(i).Picture = LoadResPicture("CALENDAR", 0)
   Next i
   
   cboBorrowName.Clone = gCboOfficer
   cboBorrowName.LockLevel = cbsOffice
   
   txtDocNoFrom.MaxLength = 20
   txtDocNoTo.MaxLength = 20
   txtBorrowDesc.MaxLength = 250
   
   txtApproveAmtFrom.InputStyle = eCurrency
   txtApproveAmtTo.InputStyle = eCurrency
   
   txtApproveAmtFrom.MaxValue = 100000000000000#
   txtApproveAmtTo.MaxValue = 100000000000000#
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetControlProperty")
   Err.Raise gErrhandler.LastErrNo, "SetControlProperty", gErrhandler.LastErrMsg
End Sub

Private Sub SetTabIndex()
On Error GoTo ErrHandle
   
   Dim index As Integer
   
   index = 0
   mskOrgCode.tabIndex = index
   index = index + 1
   cmdOrg.tabIndex = index
   index = index + 1
   txtOrgName.tabIndex = index
   
   index = index + 1
   txtDocNoFrom.tabIndex = index
   index = index + 1
   txtDocNoTo.tabIndex = index
   
   index = index + 1
   txtApproveAmtFrom.tabIndex = index
   index = index + 1
   txtApproveAmtTo.tabIndex = index
   
   index = index + 1
   cboBorrowName.tabIndex = index
   
   index = index + 1
   mskDate(CA_DOC_DATE_FROM).tabIndex = index
   index = index + 1
   cmdDate(CA_DOC_DATE_FROM).tabIndex = index
   index = index + 1
   mskDate(CA_DOC_DATE_TO).tabIndex = index
   index = index + 1
   cmdDate(CA_DOC_DATE_TO).tabIndex = index

   index = index + 1
   mskDate(CA_DUE_DATE_FROM).tabIndex = index
   index = index + 1
   cmdDate(CA_DUE_DATE_FROM).tabIndex = index
   index = index + 1
   mskDate(CA_DUE_DATE_TO).tabIndex = index
   index = index + 1
   cmdDate(CA_DUE_DATE_TO).tabIndex = index
   
   index = index + 1
   txtBorrowDesc.tabIndex = index
   
   index = index + 1
   cmdSearch.tabIndex = index
   index = index + 1
   cmdClear.tabIndex = index
   index = index + 1
   grdData.tabIndex = index
   index = index + 1
   cmdChoose.tabIndex = index
   index = index + 1
   cmdExit.tabIndex = index
   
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
   
   mskOrgCode.text = Format_Org(gUser.ORG_FULLCODE)
   txtOrgName.text = gUser.Org_Name
   mskOrgCode.tag = gUser.ORG_ID
      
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
            obj.text = ""
            obj.tag = ""
         End If
      ElseIf TypeOf obj Is MaskEdBox Then
         If obj.name = mskOrgCode.name And mskOrgCode.Enabled = False Then
            ' Do Nothing
         Else
            obj.text = ClearMskEd(obj)
            obj.tag = ""
         End If
      ElseIf TypeOf obj Is ComboBox Then
         If Not mCompleteFlag Then
            obj.listindex = CBO_BORROW_STATUS_ALL
         Else
            obj.listindex = CBO_BORROW_STATUS_COMPLETE_FLAG
         End If
      ElseIf TypeOf obj Is ComboSelect Then
         obj.listindex = -1
         obj.text = ""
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
   
   If grdData.row <= 0 Then
      GoTo BEFORE_EXIT
   End If
   
   mSelected = True
   mBorrowID = mCArray(grdData.row, GCOL.C_BORROW_ID)
   mDocNo = mCArray(grdData.row, GCOL.C_DOC_NO)
   mDocDate = mCArray(grdData.row, GCOL.C_DOC_DATE)
   mOrgID = mCArray(grdData.row, GCOL.C_ORG_ID)
   mOrgFullCode = mCArray(grdData.row, GCOL.C_ORG_FULLCODE)
   mOrgName = mCArray(grdData.row, GCOL.C_ORG_NAME)
   mBorrowName = mCArray(grdData.row, GCOL.C_BORROW_NAME)
   mBorrowPos = mCArray(grdData.row, GCOL.C_BORROW_POS)
   mBorrowDesc = mCArray(grdData.row, GCOL.C_BORROW_DESC)
   mApproveAmt = mCArray(grdData.row, GCOL.C_APPROVE_AMT)
   mDueDate = mCArray(grdData.row, GCOL.C_DUE_DATE)
   mRecAmt = mCArray(grdData.row, GCOL.C_REC_AMT)
   
   Unload Me
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ChooseClick")
   Err.Raise gErrhandler.LastErrNo, "ChooseClick", gErrhandler.LastErrMsg
End Sub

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

   ListBorrow = False
   
   strServiceName = "A1_LstBorrow"
   
   mCArray.Clear
   mCGridEX.Rebind

   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   strOrgID = mskOrgCode.tag
   strDocNoFrom = txtDocNoFrom.text
   strDocNoTo = txtDocNoTo.text
   strDocDateFrom = DateDMY2YMD(mskDate(CA_DOC_DATE_FROM).text)
   strDocDateTo = DateDMY2YMD(mskDate(CA_DOC_DATE_TO).text)
   strApproveAmtFrom = IIf(Len(txtApproveAmtFrom.text) = 0, "", Format_Number(txtApproveAmtFrom.text, 2, False))
   strApproveAmtTo = IIf(Len(txtApproveAmtTo.text) = 0, "", Format_Number(txtApproveAmtTo.text, 2, False))
   strBorrowName = cboBorrowName.text
   strDueDateFrom = DateDMY2YMD(mskDate(CA_DUE_DATE_FROM).text)
   strDueDateTo = DateDMY2YMD(mskDate(CA_DUE_DATE_TO).text)
   strBorrowDesc = txtBorrowDesc.text
      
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
      If Not .init(gSaSc, columnpipe, lngRowCount, GCOL.C_COUNT, lngSout) Then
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
         strData(GCOL.C_DUE_DATE) = ThaiDate(.GetValue(GCOL.C_DUE_DATE))
         strData(GCOL.C_BORROW_DESC) = .GetValue(GCOL.C_BORROW_DESC)
         strData(GCOL.C_REC_AMT) = Format_Number(.GetValue(GCOL.C_REC_AMT))
         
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

