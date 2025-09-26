VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmACCS216 
   BackColor       =   &H80000005&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7575
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   12315
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7575
   ScaleWidth      =   12315
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdDetailAccount 
      Caption         =   "รายละเอียดการลงบัญชี"
      Height          =   375
      Left            =   8520
      TabIndex        =   41
      Top             =   6720
      Width           =   1885
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   8970
      TabIndex        =   32
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   3850
      TabIndex        =   21
      Top             =   6720
      Width           =   1250
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2570
      TabIndex        =   20
      Top             =   6720
      Width           =   1250
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1280
      TabIndex        =   19
      Top             =   6720
      Width           =   1250
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   0
      TabIndex        =   18
      Top             =   6720
      Width           =   1250
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6660
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   11715
      Begin EMS.ACCU214 usrACCU2141 
         Height          =   4455
         Left            =   90
         TabIndex        =   30
         Top             =   1650
         Width           =   11505
         _ExtentX        =   20294
         _ExtentY        =   7858
      End
      Begin VB.Frame Frame4 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "ข้อมูลผู้ใช้"
         Height          =   435
         Left            =   120
         TabIndex        =   5
         Top             =   6140
         Width           =   11535
         Begin EMS.SmartTextBox txtUpdateDate 
            Height          =   315
            Left            =   9480
            TabIndex        =   6
            TabStop         =   0   'False
            Top             =   120
            Width           =   1935
            _ExtentX        =   3413
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   14737632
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
         Begin EMS.SmartTextBox txtUpdateUser 
            Height          =   315
            Left            =   6360
            TabIndex        =   7
            TabStop         =   0   'False
            Top             =   120
            Width           =   1935
            _ExtentX        =   3413
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   16777215
            DisableForeColor=   0
            Enabled         =   0   'False
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   "ADMIN"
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
         Begin EMS.SmartTextBox txtCreateDate 
            Height          =   315
            Left            =   3480
            TabIndex        =   8
            TabStop         =   0   'False
            Top             =   120
            Width           =   1935
            _ExtentX        =   3413
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   16777215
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
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   600
            TabIndex        =   9
            TabStop         =   0   'False
            Top             =   120
            Width           =   1935
            _ExtentX        =   3413
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   16777215
            DisableForeColor=   0
            Enabled         =   0   'False
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   "ADMIN"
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
         Begin VB.Label lblUpdateUser 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            Height          =   195
            Left            =   5640
            TabIndex        =   13
            Top             =   120
            Width           =   675
         End
         Begin VB.Label lblUpdateDate 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   195
            Left            =   8550
            TabIndex        =   12
            Top             =   135
            Width           =   885
         End
         Begin VB.Label lblCreateDate 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   195
            Left            =   2790
            TabIndex        =   11
            Top             =   120
            Width           =   645
         End
         Begin VB.Label lblCreateUser 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   195
            Left            =   120
            TabIndex        =   10
            Top             =   120
            Width           =   435
         End
      End
      Begin VB.Frame Frame 
         BackColor       =   &H00FFFFFF&
         Height          =   1380
         Index           =   0
         Left            =   115
         TabIndex        =   1
         Top             =   120
         Width           =   11510
         Begin VB.CommandButton cmdDocType 
            Caption         =   "..."
            Height          =   320
            Left            =   10980
            TabIndex        =   27
            Top             =   180
            Width           =   375
         End
         Begin VB.CommandButton cmdWDDocNo 
            Caption         =   "..."
            Height          =   320
            Left            =   4620
            TabIndex        =   24
            Top             =   180
            Width           =   375
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Left            =   4620
            Style           =   1  'Graphical
            TabIndex        =   22
            TabStop         =   0   'False
            Top             =   570
            Width           =   375
         End
         Begin VB.ComboBox cboSendType 
            Height          =   315
            Left            =   6975
            Style           =   2  'Dropdown List
            TabIndex        =   16
            Top             =   563
            Width           =   2940
         End
         Begin EMS.SmartTextBox txtWDDocNo 
            Height          =   315
            Left            =   2040
            TabIndex        =   2
            Top             =   180
            Width           =   2535
            _ExtentX        =   4471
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
            Left            =   3480
            TabIndex        =   23
            Top             =   570
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            AllowPrompt     =   -1  'True
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtDocTypeName 
            Height          =   315
            Left            =   6975
            TabIndex        =   26
            TabStop         =   0   'False
            Top             =   180
            Width           =   3975
            _ExtentX        =   7011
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
         Begin EMS.SmartTextBox txtBudgetYear 
            Height          =   315
            Left            =   2040
            TabIndex        =   28
            Top             =   570
            Width           =   570
            _ExtentX        =   1005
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
         Begin EMS.SmartTextBox txtDocNO 
            Height          =   315
            Left            =   6975
            TabIndex        =   34
            TabStop         =   0   'False
            Top             =   930
            Width           =   2645
            _ExtentX        =   4657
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
         Begin EMS.SmartTextBox txtDocDate 
            Height          =   315
            Left            =   10295
            TabIndex        =   35
            TabStop         =   0   'False
            Top             =   930
            Width           =   1060
            _ExtentX        =   1879
            _ExtentY        =   556
            Alignment       =   2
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
         Begin EMS.SmartTextBox txtWdBgYear 
            Height          =   315
            Left            =   3480
            TabIndex        =   42
            TabStop         =   0   'False
            Top             =   930
            Width           =   570
            _ExtentX        =   1005
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Locked          =   -1  'True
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
         Begin VB.Label lblWdBgYear 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ปีงบประมาณที่ได้รับเงินคืน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1560
            TabIndex        =   43
            Top             =   990
            Width           =   1860
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ลงวันที่"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   9720
            TabIndex        =   36
            Top             =   990
            Width           =   480
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "เลขที่หนังสือ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   6090
            TabIndex        =   33
            Top             =   990
            Width           =   840
         End
         Begin VB.Label lblBgYear 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ปีงบประมาณ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   1080
            TabIndex        =   29
            Top             =   630
            Width           =   870
         End
         Begin VB.Label lblSendType 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ประเภทการนำส่งคืน"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   5520
            TabIndex        =   15
            Top             =   630
            Width           =   1410
         End
         Begin VB.Label lblMoneyType 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ประเภทรายรับที่ขอถอนคืน"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   5085
            TabIndex        =   14
            Top             =   240
            Width           =   1845
         End
         Begin VB.Label lblDocument_NO 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "เอกสารขอถอนคืนเลขที่"
            ForeColor       =   &H000000FF&
            Height          =   195
            Left            =   340
            TabIndex        =   4
            Top             =   240
            Width           =   1605
         End
         Begin VB.Label lblDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "วันที่จัดทำ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   2730
            TabIndex        =   3
            Top             =   630
            Width           =   690
         End
      End
      Begin VB.Label lblStatus 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "เอกสารขอถอนคืนเลขที่"
         ForeColor       =   &H000000FF&
         Height          =   195
         Left            =   8340
         TabIndex        =   40
         Top             =   1680
         Width           =   3225
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10465
      TabIndex        =   17
      Top             =   6720
      Width           =   1250
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10465
      TabIndex        =   31
      Top             =   6720
      Width           =   1250
   End
   Begin VB.CommandButton cmdCancelApprove 
      Caption         =   "ยกเลิกอนุมัติ"
      Height          =   375
      Left            =   5160
      TabIndex        =   39
      Top             =   6720
      Width           =   1605
   End
   Begin VB.CommandButton cmdSend 
      Caption         =   "ส่งส่วนกลาง"
      Height          =   375
      Left            =   5160
      TabIndex        =   37
      Top             =   6720
      Width           =   1605
   End
   Begin VB.CommandButton cmdCancelSend 
      Caption         =   "ยกเลิกส่งส่วนกลาง"
      Height          =   375
      Left            =   5160
      TabIndex        =   38
      Top             =   6720
      Width           =   1605
   End
   Begin VB.CommandButton cmdTransWithdraw 
      Caption         =   "บันทึกโอนเงิน"
      Height          =   375
      Left            =   6800
      TabIndex        =   44
      Top             =   6720
      Width           =   1620
   End
   Begin VB.CommandButton cmdCancelTransWithdraw 
      Caption         =   "ยกเลิกบันทึกโอนเงิน"
      Height          =   375
      Left            =   6800
      TabIndex        =   45
      Top             =   6720
      Width           =   1620
   End
   Begin VB.CommandButton cmdApprove 
      Caption         =   "บันทึกอนุมัติ"
      Height          =   375
      Left            =   5160
      TabIndex        =   25
      Top             =   6720
      Width           =   1605
   End
End
Attribute VB_Name = "frmACCS216"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmACCS216"
Private Const SCREEN_ID = "ACCS216"
Private Const TITLE_NAME = "การขอถอนคืนเงิน"

Private mLock As ClsLockUI

Private iMode As Enum_ScrMode
Private mClsJournal As clsAccJournal

Private Declare Function SetParent Lib "user32" (ByVal hWndChild As Long, ByVal hWndNewParent As Long) As Long
Private mCurrentForm As String
Private mRevenueTypeId As String
Private mRefDocType As String
Private mFlagExit As Boolean
Private mStepFlag As String
Private mApproveFlag As String
Private mDocOrgId As String
Private mDocOrgCenter As String
Private mWDDocNo As String
Private bFromS215 As Boolean
Private bFromS251 As Boolean
Private mBudgetYear As String
Private bFromM201 As Boolean
Private mTransDate As String
Private mRefDocID As String
Private mWarnType As String
Private mRefDocNo As String
Private mWdBudgetYear As String

Private mRecName As String
Private mRecPos As String
Private mSignatoryName As String
Private mSignatoryPos1 As String
Private mSignatoryPos2 As String
Private mSignatoryPos3 As String

Private Enum TransServiceOption
   EN_TRANS = 1
   EN_CANCEL_TRANS
End Enum

Public Property Let pFrom201(val As Boolean)
   bFromM201 = val
End Property

Public Property Let pBudgetYear(sVal As String)
   mBudgetYear = sVal
End Property

Public Property Let pFrom251(val As Boolean)
   bFromS251 = val
End Property

Public Property Let pFrom215(val As Boolean)
   bFromS215 = val
End Property

Public Property Let pRevenueTypeId(sVal As String)
   mRevenueTypeId = sVal
End Property

Public Property Let pOrgID(sVal As String)
   mDocOrgId = sVal
End Property

Public Property Let pWD_DOC_NO(val As String)
   mWDDocNo = val
End Property

Public Property Let pRefDocID(sVal As String)
   mRefDocID = sVal
End Property

Public Property Let pWarnType(sVal As String)
   mWarnType = sVal
End Property

Public Property Let pRefDocNo(sVal As String)
   mRefDocNo = sVal
End Property

Private Sub ClearField(Optional bClearHeader As Boolean = True, Optional bClearBudgetYear As Boolean = True)
On Error GoTo ErrHandle
Dim obj As control

   For Each obj In Me
      If obj.name = txtWDDocNo.name Then
         If bClearHeader Then
            Call ClearControlData(obj)
         End If
      ElseIf obj.name = txtBudgetYear.name Then
         If bClearBudgetYear Then
            Call ClearControlData(obj)
         End If
      Else
      
         Call ClearControlData(obj)
      End If
   Next obj
   
   Call usrACCU2141.ResetForm
   Call usrACCU2141.ClearField(True)
   Call DisableButton
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Function A2_GetDefaultPSName() As Boolean
On Error GoTo ErrHandle
   
   Dim pSASD As Long
   Dim rcode As Long
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A2_GetDefaultPSName", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   mRecName = gSaSc.SASDGetValue(rcode, "REC_NAME")
   mRecPos = gSaSc.SASDGetValue(rcode, "REC_POS")
   mSignatoryName = gSaSc.SASDGetValue(rcode, "SIGNATORY_NAME")
   mSignatoryPos1 = gSaSc.SASDGetValue(rcode, "SIGNATORY_POS1")
   mSignatoryPos2 = gSaSc.SASDGetValue(rcode, "SIGNATORY_POS2")
   mSignatoryPos3 = gSaSc.SASDGetValue(rcode, "SIGNATORY_POS3")
   
   A2_GetDefaultPSName = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "A2_GetDefaultPSName")
   err.Raise gErrhandler.LastErrNo, "A2_GetDefaultPSName", gErrhandler.LastErrMsg
End Function

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call A2_GetDefaultPSName
   Call SetIMode(Add)
   lblBgYear.Caption = "ปีงบประมาณ"
   txtBudgetYear.Text = gUser.Default_Budget_Year
   mLock.UnlockUI
   txtBudgetYear.SetFocus

   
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

Private Sub SetModeApprove()
On Error GoTo ErrHandle

   iMode = accept
   Call SetMode(Me, edit)
   Call EnableControl(False)
   Call DisableButton(False)
   txtWDDocNo.Locked = True
   cmdWDDocNo.Enabled = False
   cmdApprove.Enabled = False
   cmdApprove.Visible = True
   cmdEdit.Visible = False
   Call usrACCU2141.SetModeApprove
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetModeApprove")
   err.Raise gErrhandler.LastErrNo, "SetModeApprove", gErrhandler.LastErrMsg
End Sub

Private Sub SetModeTrans()
On Error GoTo ErrHandle

   iMode = Except
   Call SetMode(Me, edit)
   Call EnableControl(False)
   Call DisableButton(False)
   
   txtWDDocNo.Locked = True
   cmdWDDocNo.Enabled = False
   cmdTransWithdraw.Enabled = False
   cmdTransWithdraw.Visible = True
   cmdEdit.Visible = False
   Call usrACCU2141.SetModeTrans
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetModeTrans")
   err.Raise gErrhandler.LastErrNo, "SetModeTrans", gErrhandler.LastErrMsg
End Sub

Private Sub cmdApprove_Click()
On Error GoTo ErrHandle
   
   Call SetModeApprove
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdApprove_Click")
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

   If iMode = Add Then
      Call SetIMode(Initial)
   Else
      Call GetData
      Call SetIMode(Ready)
   End If
   mLock.UnlockUI
   txtWDDocNo.SetFocus
   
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

Private Function A2_DelWithDraw() As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   pSASD = gSaSc.SASDAlloc
   
   If Not AddVar(pSASD) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "A2_DelWithDraw", pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Delete(gSaSc, rcode, , , False) Then GoTo BEFORE_EXIT
  A2_DelWithDraw = True
  
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "A2_DelWithDraw")
   err.Raise gErrhandler.LastErrNo, "A2_DelWithDraw", gErrhandler.LastErrMsg
End Function

Private Sub cmdCancelApprove_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If MsgBox(GetMsg(Confirmation, cmdCancelApprove.Caption), vbYesNo + vbQuestion + vbDefaultButton2, "ยืนยัน") = vbNo Then GoTo BEFORE_EXIT
   
   If Not A2_AppWithDraw("2") Then GoTo BEFORE_EXIT
   Call GetData


BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancelApprove_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancelSend_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

    If MsgBox(GetMsg(Confirmation, cmdCancelSend.Caption), vbYesNo + vbQuestion + vbDefaultButton2, "ยืนยัน") = vbNo Then GoTo BEFORE_EXIT
   
   If Not A2_SendWithdraw Then GoTo BEFORE_EXIT
   Call GetData


BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancelSend_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDelete_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If MsgBox(GetMsg(Delete_Data_Confirm, TITLE_NAME), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) <> vbYes Then
      GoTo BEFORE_EXIT
   End If
   
   If Not A2_DelWithDraw Then GoTo BEFORE_EXIT
   
   Call SetIMode(Initial)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDelete_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDetailAccount_Click()
On Error GoTo ErrHandle
Dim frm2 As frmJournalTracking
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Set frm2 = New frmJournalTracking
  If Not frm2.SelectCancel Then
      
         frm2.P_ORG_ID = gUser.ORG_ID
         frm2.P_ORG_CENTER = gUser.ORG_CENTER
         frm2.P_DOC_TYPE = "A207"
         frm2.P_DOC_ID = txtWDDocNo.tag
         frm2.P_SERVICE_OPTION = "T"
         frm2.P_APP_CODE = "A2"
         Load frm2
         Call Openform_Child(frm2, frmMain.hwnd, True)
   End If
 
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDetailAccount_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDocType_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim frm As frmACCS224d
   Set frm = New frmACCS224d
   
   If Not AccValidate_Lengh(txtBudgetYear.Text, lblBgYear.Caption, 4, 4, True) Then
      mLock.UnlockUI
      txtBudgetYear.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date(mskDate.Text, lblDate.Caption, True, True) Then
      mLock.UnlockUI
      mskDate.SetFocus
      GoTo BEFORE_EXIT
   End If
   
'   frm.pSendFlag = "Y"
   frm.pServiceOption = "5"
   frm.pBudgetYear = GetBudgetYear(mskDate.Text)
   Load frm
   frm.Show vbModal
   
   If frm.Cancel Then GoTo BEFORE_EXIT
   
   'txtDocTypeName.Text = frm.pDocTypeName
   'txtDocTypeName.tag = frm.pDocTypeCode
   'mRevenueTypeId = frm.pRevenueTypeId
   'mRefDocType = frm.pRefDocType
   
   txtDocTypeName.Text = frm.pDocTypeName
   txtDocTypeName.tag = frm.pRevenueTypeId
   mRevenueTypeId = frm.pRevenueTypeId
   
   
   Call OnDocTypeChange
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDocType_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub OnDocTypeChange()
On Error GoTo ErrHandle

'IN = ใบแจ้งหนี้ค่าเช่า
'DN = ใบเพิ่มหนี้ค่าเช่า
'CN = ใบลดหนี้ค่าเช่า
'EQ = ใบบันทึกข้อตกลงขายทอดตลาดเครื่องจักร
'pt = ใบบันทึกข้อตกลงขายทอดตลาดพัสดุ
'CB = เงินประกันสัญญา
'EB = เงินประกันตัวลูกจ้าง
'DI = ดอกเบี้ยเงินฝากธนาคาร
'AT = กรณีขอถอนคืนเงินอื่น ๆ
'EM = เงินประกันตัวลูกจ้าง

'1  ค่าเช่าเครื่องจักรกล (งานบำรุง)
'2  ค่าเช่าเครื่องจักรกล (งานก่อสร้าง)
'22 รายได้ค่าเช่ารับล่วงหน้า
'3  ค่าขายทอดตลาดเครื่องจักรกล
'4  ค่าขายทอดตลาดพัสดุชำรุด
'5  ค่าอุบัติเหตุ (ชดใช้ค่าเสียหาย)
'6  ค่าปรับผิดสัญญา
'7  รายได้เบ็ดเตล็ดอื่นๆ
'14 ดอกเบี้ยเงินฝากธนาคาร
'15 เงินประกันสัญญาที่ยึดได้
'16 เงินประกันตัวลูกจ้างที่ยึดได้

'1,2,3,4,5,6,7,14,15,16

   Select Case val(mRevenueTypeId)
      Case 1, 2             'ค่าเช่าเครื่องจักรกล
         txtDocTypeName.tag = "1"
         mRefDocType = ""
         lblBgYear.Caption = "ค่าเช่าประจำปีงบประมาณ"
         
      Case 22           'รายได้ค่าเช่ารับล่วงหน้า
         txtDocTypeName.tag = "6"
         mRefDocType = "AT"
          lblBgYear.Caption = "ค่าเช่าประจำปีงบประมาณ"
          
      Case 3, 4, 19, 20, 24    'ค่าขายทอดตลาด
         lblBgYear.Caption = "ปีงบประมาณที่เงินเข้าคลัง"
         txtDocTypeName.tag = "2"
         If val(mRevenueTypeId) = 3 Then
            mRefDocType = "EQ"
         ElseIf val(mRevenueTypeId) = 4 Then
            mRefDocType = "PT"
         ElseIf val(mRevenueTypeId) = 19 Then
            mRefDocType = "ED"
         ElseIf val(mRevenueTypeId) = 20 Then
            mRefDocType = "BD"
         ElseIf val(mRevenueTypeId) = 24 Then
            mRefDocType = "SD"
         End If
         
      Case 5, 6, 7           'ค่าอุบัติเหตุ, ค่าปรับผิดสัญญา , รายได้เบ็ดเตล็ดอื่นๆ
         txtDocTypeName.tag = "5"
         mRefDocType = "AT"
         lblBgYear.Caption = "ปีงบประมาณที่เงินเข้าคลัง"
         
      Case 14
         txtDocTypeName.tag = "6"
         mRefDocType = "DI"
         lblBgYear.Caption = "ปีงบประมาณที่เงินเข้าคลัง"
         
      Case 15, 8, 9, 10, 17, 18, 23           'เงินหลักประกันสู้ราคาขายทอดตลาด, เงินหลักประกันสู้ราคาขายทอดตลาดที่ยึดได้
         txtDocTypeName.tag = "3"
         If val(mRevenueTypeId) = 15 Then
            mRefDocType = "CB"
            lblBgYear.Caption = "ปีงบประมาณที่เงินเข้าคลัง"
         Else
            mRefDocType = "CE"
            lblBgYear.Caption = "ปีงบประมาณที่รับเงิน"
         End If
'         If val(mRevenueTypeId) = 8 Or val(mRevenueTypeId) = 9 Or val(mRevenueTypeId) = 17 Or val(mRevenueTypeId) = 18 Or val(mRevenueTypeId) = 23 Then
'            lblBgYear.Caption = "ปีงบประมาณที่ประกาศขาย"
'         Else
'            lblBgYear.Caption = "ประจำปีงบประมาณ"
'         End If
         
      Case 16, 11   'เงินประกันตัวลูกจ้าง, เงินประกันตัวลูกจ้างที่ยึดได้
'         lblBgYear.Caption = "ประจำปีงบประมาณ"
         txtDocTypeName.tag = "4"
         If val(mRevenueTypeId) = 11 Then
            mRefDocType = "EM"
            lblBgYear.Caption = "ปีงบประมาณที่รับเงิน"
         Else
            mRefDocType = "EB"
            lblBgYear.Caption = "ปีงบประมาณที่เงินเข้าคลัง"
         End If
   End Select
     
   
   usrACCU2141.DocType = txtDocTypeName.tag
   usrACCU2141.revenueTypeId = mRevenueTypeId
   usrACCU2141.budgetYear = txtBudgetYear.Text
   'Call usrACCU2141.SetMode(iMode)
   
   If iMode = Add Then
      usrACCU2141.pRecName = mRecName
      usrACCU2141.pRecPos = mRecPos
      usrACCU2141.pSignName = mSignatoryName
      usrACCU2141.pSignPos1 = mSignatoryPos1
      usrACCU2141.pSignPos2 = mSignatoryPos2
      usrACCU2141.pSignPos3 = mSignatoryPos3
   End If
   
   Call usrACCU2141.Refresh
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OnDocTypeChange")
   err.Raise gErrhandler.LastErrNo, "OnDocTypeChange", gErrhandler.LastErrMsg
End Sub

Private Sub SetUI()
On Error GoTo ErrHandle
Dim i As Integer
   
   Set usrACCU2141.ClsLockUI = mLock
   
   cmdDate.Picture = LoadResPicture("CALENDAR", 0)
   
   cboSendType.Clear
   cboSendType.AddItem ""
   cboSendType.AddItem ("ส่งคืนเข้าบัญชีหน่วยงาน")
   cboSendType.AddItem ("ส่งคืนเข้ารายได้แผ่นดิน")
   cboSendType.AddItem ("ส่งคืนเข้าบัญชีเจ้าหนี้เงินประกันสัญญา")
   cboSendType.listindex = 0
   
   i = 0
   Call SetSmartTextBoxProperty(txtWDDocNo, i, , , 20)
   Call SetCtrlProperty(cmdWDDocNo, i)
   Call SetSmartTextBoxProperty(txtBudgetYear, i, , eNumberOnly, 4)
   Call SetCtrlProperty(mskDate, i)
   Call SetCtrlProperty(cmdDate, i)
   Call SetSmartTextBoxProperty(txtDocTypeName, i, True)
   Call SetCtrlProperty(cmdDocType, i)
   Call SetCtrlProperty(cboSendType, i)
   
   Call SetCtrlProperty(usrACCU2141, i)
   Call SetCtrlProperty(cmdAdd, i)
   Call SetCtrlProperty(cmdEdit, i)
   Call SetCtrlProperty(cmdDelete, i)
   Call SetCtrlProperty(cmdSearch, i)
   Call SetCtrlProperty(cmdApprove, i)
   Call SetCtrlProperty(cmdSave, i)
   Call SetCtrlProperty(cmdCancel, i)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetUI")
   err.Raise gErrhandler.LastErrNo, "SetUI", gErrhandler.LastErrMsg
End Sub

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle

   Call SetIMode(edit)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdEdit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
   Dim wdBudgetYear As String
   Dim wdSendType As String

   If Not AccValidate_BudgetYear(txtBudgetYear.Text, lblBgYear.Caption, True) Then
      mLock.UnlockUI
      If txtBudgetYear.Enabled Then txtBudgetYear.SetFocus
      GoTo BEFORE_EXIT
   End If

'   If Not AccValidate_Date_InBudgetYear(mskDate.Text, txtBudgetYear.Text, lblDate.Caption, True) Then
'      mLock.UnlockUI
'      If mskDate.Enabled Then mskDate.SetFocus
'      GoTo BEFORE_EXIT
'   End If

   If Not AccValidate_Date(mskDate.Text, lblDate.Caption, True, True) Then
      mLock.UnlockUI
      mskDate.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not AccValidate_Lengh(txtDocTypeName.Text, "ประเภทรายรับที่ขอถอนคืน", 1, 250, True) Then
      mLock.UnlockUI
      If cmdDocType.Enabled Then cmdDocType.SetFocus
      GoTo BEFORE_EXIT
   End If

   If cboSendType.Text = "" Then
      MsgBox GetMsg(Missing_Data, "ประเภทการนำส่งคืน"), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If cboSendType.Enabled Then cboSendType.SetFocus
      GoTo BEFORE_EXIT
   End If

   wdSendType = EncodeSendType(cboSendType.listindex)
   If wdSendType = "C" And mRefDocType <> "CE" Then
      MsgBox "ประเภทการนำส่งคืนเข้าบัญชีเจ้าหนี้ ต้องเลือกประเภทรายรับเป็น เงินหลักประกันสู้ราคาหรือเงินประกันสัญญาอื่นๆ เท่านั้น", vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If cboSendType.Enabled Then cboSendType.SetFocus
      GoTo BEFORE_EXIT
   End If

   'ตรวจสอบวันที่จัดทำต้องเป็นวันที่ที่อยู่ในปีงบประมาณที่มากกว่าหรือเท่ากับปีงบประมาณตามเอกสารอ้างอิงที่ระบุ
    wdBudgetYear = GetBudgetYear(mskDate.Text)
   If (val(wdBudgetYear) < val(Trim$(txtBudgetYear.Text))) Then
       MsgBox "ปีงบประมาณตามวันที่จัดทำ (ปีงบประมาณที่ขอถอนคืน) จะน้อยกว่า" & lblBgYear.Caption & " ไม่ได้กรุณาระบุใหม่ (ปีงบประมาณตามวันที่จัดทำ คือ " & wdBudgetYear & ")", vbExclamation, MSG_TITLE_EXCLAMATION
       mLock.UnlockUI
       mskDate.SetFocus
       GoTo BEFORE_EXIT
   End If

   'กรณีเป็นการแก้ไข ตรวจสอบวันที่จัดทำต้องอยู่ในปีงบประมาณเดิม
   If iMode = edit Then
       If (val(mWdBudgetYear) <> val(wdBudgetYear)) Then
            MsgBox "วันที่จัดทำต้องอยู่ในปีงบประมาณ " & mWdBudgetYear & " กรุณาระบุใหม่", vbExclamation, MSG_TITLE_EXCLAMATION
            mLock.UnlockUI
            mskDate.SetFocus
            GoTo BEFORE_EXIT
       End If
   End If

   If Not usrACCU2141.ValidateData Then GoTo BEFORE_EXIT

   ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Function GetRevenueTypeId() As String
On Error GoTo ErrHandle
   
   If val(txtDocTypeName.tag) > 1 Then
      GetRevenueTypeId = mRevenueTypeId
   Else
      GetRevenueTypeId = usrACCU2141.revenueTypeId
   End If
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetRevenueTypeId")
   err.Raise gErrhandler.LastErrNo, "GetRevenueTypeId", gErrhandler.LastErrMsg
End Function

Private Function AddVar(pSASD As Long) As Boolean
On Error GoTo ErrHandle
   
   mWdBudgetYear = GetBudgetYear(mskDate.Text)
   If txtDocTypeName.tag = "1" Then mRefDocType = usrACCU2141.refDocType
   
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mWdBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REF_BUDGET_YEAR", Trim$(txtBudgetYear.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "WD_ID", txtWDDocNo.tag) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "WD_DOC_DATE", DateDMY2YMD(mskDate.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REVENUE_TYPE_NAME", txtDocTypeName.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REVENUE_TYPE_ID", GetRevenueTypeId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REPATRIATE_TYPE", EncodeSendType(cboSendType.listindex)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "WD_AMT", usrACCU2141.wdAmt) Then GoTo BEFORE_EXIT
   If Not usrACCU2141.AddVarInput(pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REF_DOC_TYPE", mRefDocType) Then GoTo BEFORE_EXIT
   

'GET_STRING_ARRAY(in, "P126_ID", in_p126_id, i,nul)
'GET_STRING_ARRAY(in, "PART_P126_ID", in_part_p126_id, i,nul)
'GET_STRING_ARRAY(in, "CRT_BAIL_ID", in_crt_bail_id, i,nul)
'GET_STRING_ARRAY(in, "EMP_BAIL_ID", in_emp_bail_id, i,nul)
'GET_STRING_ARRAY(in, "SEND_TREASURY_ID", in_send_treasury_id, i,nul)
'GET_STRING_ARRAY(in, "BOOK_BANK_ID",in_book_bank_id , i,nul)
'GET_STRING_ARRAY(in, "REF_DOC_NO", in_ref_doc_no, i,nul)
'GET_STRING_ARRAY(in, "REF_DOC_DATE", in_ref_doc_date, i,nul)
'   If Not SASDAddVar(gSaSc, pSASD, "RB_WD_ID", usrACCU2141.RbWdId) Then GoTo BEFORE_EXIT
'   If Not SASDAddVar(gSaSc, pSASD, "P126_ID", usrACCU2141.P126Id) Then GoTo BEFORE_EXIT
'   If Not SASDAddVar(gSaSc, pSASD, "PART_P126_ID", usrACCU2141.PartP126Id) Then GoTo BEFORE_EXIT
'   If Not SASDAddVar(gSaSc, pSASD, "CRT_BAIL_ID", usrACCU2141.CrtBailId) Then GoTo BEFORE_EXIT
'   If Not SASDAddVar(gSaSc, pSASD, "EMP_BAIL_ID", usrACCU2141.EmpBailId) Then GoTo BEFORE_EXIT
'   If Not SASDAddVar(gSaSc, pSASD, "REF_DOC_NO", usrACCU2141.refDocNo) Then GoTo BEFORE_EXIT
'   If Not SASDAddVar(gSaSc, pSASD, "REF_DOC_DATE", usrACCU2141.RefDocDate) Then GoTo BEFORE_EXIT
'   If Not SASDAddVar(gSaSc, pSASD, "WD_AMT", usrACCU2141.WDAmt) Then GoTo BEFORE_EXIT
'   If Not SASDAddVar(gSaSc, pSASD, "SEND_TREASURY_ID", usrACCU2141.SendTreasuryId) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "USER_NAME", gUserName) Then GoTo BEFORE_EXIT
   
   AddVar = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddVar")
   err.Raise gErrhandler.LastErrNo, "AddVar", gErrhandler.LastErrMsg
End Function

Private Function A2_UpdWithDraw() As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long

   pSASD = gSaSc.SASDAlloc
   
   If Not AddVar(pSASD) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A2_UpdWithDraw", pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Update(gSaSc, rcode, , , False) Then GoTo BEFORE_EXIT
  
   A2_UpdWithDraw = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "A2_UpdWithDraw")
   err.Raise gErrhandler.LastErrNo, "A2_UpdWithDraw", gErrhandler.LastErrMsg
End Function

Private Function A2_InsWithDraw() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long

   pSASD = gSaSc.SASDAlloc
   
   If Not AddVar(pSASD) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "A2_InsWithDraw", pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Insert(gSaSc, rcode, , , False) Then GoTo BEFORE_EXIT
   txtWDDocNo.Text = gSaSc.SASDGetValue(rcode, "WD_DOC_NO")
   A2_InsWithDraw = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "A2_InsWithDraw")
   err.Raise gErrhandler.LastErrNo, "A2_InsWithDraw", gErrhandler.LastErrMsg
End Function

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If


BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdPrint_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSave_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   
   If iMode = Add Then
      If Not ValidateData Then GoTo BEFORE_EXIT
      If Not A2_InsWithDraw Then GoTo BEFORE_EXIT
   ElseIf iMode = edit Then
      If Not ValidateData Then GoTo BEFORE_EXIT
      If Not A2_UpdWithDraw Then GoTo BEFORE_EXIT
   ElseIf iMode = accept Then
      If Not A2_AppWithDraw Then GoTo BEFORE_EXIT
   ElseIf iMode = Except Then
      If Not usrACCU2141.ValidateDataTrans Then GoTo BEFORE_EXIT
      If Not A2_TransWithdraw(TransServiceOption.EN_TRANS) Then GoTo BEFORE_EXIT
   End If
   
   Call GetData
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSave_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub OnSearchClick()
On Error GoTo ErrHandle
   Dim frm As frmACCS216s
   Set frm = New frmACCS216s
   
   Load frm
   frm.Show vbModal
   
   If frm.pCancel Then GoTo BEFORE_EXIT
   
   txtWDDocNo.Text = frm.pWDDocNO
   Call GetData
   
BEFORE_EXIT:
   Unload frm
   Set frm = Nothing
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OnSearchClick")
   err.Raise gErrhandler.LastErrNo, "OnSearchClick", gErrhandler.LastErrMsg
End Sub

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call OnSearchClick
   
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

Private Sub cmdSend_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
    If MsgBox(GetMsg(Confirmation, cmdSend.Caption), vbYesNo + vbQuestion + vbDefaultButton2, "ยืนยัน") = vbNo Then GoTo BEFORE_EXIT
   
   If Not A2_SendWithdraw Then GoTo BEFORE_EXIT
   Call GetData

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSend_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdTransWithdraw_Click()
On Error GoTo ErrHandle
   
   Call SetModeTrans
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdTransWithdraw_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancelTransWithdraw_Click()
On Error GoTo ErrHandle
   
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If MsgBox(GetMsg(Confirmation, cmdCancelTransWithdraw.Caption), vbYesNo + vbQuestion + vbDefaultButton2, "ยืนยัน") = vbNo Then GoTo BEFORE_EXIT
   
   If Not A2_TransWithdraw(TransServiceOption.EN_CANCEL_TRANS) Then GoTo BEFORE_EXIT
   Call GetData
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancelTransWithdraw_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdWDDocNo_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call OnSearchClick
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdWDDocNo_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New ClsLockUI
   Call mLock.Init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Me.tag = SCREEN_ID
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   cmdSearch.tag = "SEARCH"
   cmdSend.tag = "SEND"
   cmdCancel.tag = "CANCEL_SEND"
   cmdApprove.tag = "APPROVE"
   cmdCancelApprove.tag = "CANCEL_APPROVE"
   cmdWDDocNo.tag = "SEARCH"
   cmdTransWithdraw.tag = "APPR_TRANS"
   cmdCancelTransWithdraw.tag = "CANCEL_TRANS"
            
   Call InitForm_Style(Me, True, True)
   Call SetUI
   Call SetIMode(Initial)
        
   If bFromS251 And (mWarnType = "4" Or mWarnType = "19") Then
        Call SetIMode(Add)
        mskDate.Text = ThaiDate(gCurrentDate)
        txtBudgetYear.Text = mBudgetYear
        Call A2_LstRevenueTypeForRcp
        Call usrACCU2141.OnListWarning(mRefDocNo, mRefDocID)

'   ElseIf bFromS251 And mWarnType = "4" Then
'      txtDocTypeName.Text = "ค่าเช่าเครื่องจักรกล"
'      txtDocTypeName.tag = "1"
'      mRevenueTypeId = "1"
'      mRefDocType = ""
'      Call OnDocTypeChange
      
   ElseIf bFromS251 Then
      txtWDDocNo.Text = mWDDocNo
      Call GetData
      
   ElseIf bFromS215 Then
      txtWDDocNo.Text = mWDDocNo
      Call GetData
      txtWDDocNo.Locked = True
      cmdWDDocNo.Enabled = False
      cmdAdd.Visible = False
      cmdSearch.Visible = False
      cmdEdit.Visible = False
      cmdDelete.Visible = False
      Call ChkStepFlag
      Call DisableButton(False)
      
   End If
   
   SendKeys "{Tab}"
   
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

Private Sub Form_Activate()
On Error GoTo ErrHandle

   frmMain.lblScreenName.Caption = TITLE_NAME
   frmMain.cStatusBar1.FormNo = SCREEN_ID


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Activate")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDate_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskDate)
   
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

Private Sub cmdExit_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If bFromS251 Then
      frmACCS251.FrmMainMenu = bFromM201
      Call Openform_Child(frmACCS251)
   End If
   Unload Me
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub EnableControl(bVal As Boolean)
On Error GoTo ErrHandle
   
   txtWDDocNo.Locked = bVal
   cmdWDDocNo.Enabled = Not bVal And cBoolTag(cmdWDDocNo.tag)
   
   cmdDocType.Enabled = bVal
   cboSendType.Enabled = bVal
   mskDate.Enabled = bVal
   cmdDate.Enabled = bVal
   txtBudgetYear.Locked = Not bVal
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EnableControl")
   err.Raise gErrhandler.LastErrNo, "EnableControl", gErrhandler.LastErrMsg
End Sub

Private Function SetIMode(sMode As Enum_ScrMode, Optional bClearHearder As Boolean = True)
On Error GoTo ErrHandle
   
   
   iMode = sMode
   Call SetMode(Me, sMode)
   Call usrACCU2141.SetMode(sMode)
   Select Case sMode
      
      Case Initial
         Call ClearField(bClearHearder)
         Call EnableControl(False)
         Call DisableButton
         cmdDetailAccount.Visible = False
         cmdDetailAccount.Enabled = False
      Case Add, edit
         cmdDetailAccount.Visible = False
         cmdDetailAccount.Enabled = False
         Call EnableControl(True)
         If sMode = Add Then
            Call ClearField(bClearHearder)
         Else
            txtBudgetYear.Locked = True
            cmdDocType.Enabled = False
         End If
         Call DisableButton
      Case Ready
         If mStepFlag = 5 Then
              cmdDetailAccount.Visible = True
              cmdDetailAccount.Enabled = True
         Else
              cmdDetailAccount.Visible = False
              cmdDetailAccount.Enabled = False
         End If
         Call EnableControl(False)
         Call ChkStepFlag
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetIMode")
   err.Raise gErrhandler.LastErrNo, "SetIMode", gErrhandler.LastErrMsg
End Function

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
   
   Call usrACCU2141.UnloadCtrl
   Set mLock = Nothing
   Unload Me
   Set frmACCS216 = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_Change()
On Error GoTo ErrHandle
   
   Call SetHighLightMaskEdBox(mskDate)
     
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightMaskEdBox(mskDate)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_LostFocus()
On Error GoTo ErrHandle
      
   If Not AccValidate_Date(mskDate.Text, lblDate.Caption, , , False) Then GoTo BEFORE_EXIT
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_LostFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtBudgetYear_Change()
On Error GoTo ErrHandle

'   Call ClearField(False, False)
    Call usrACCU2141.ClearField(True)
    Call DisableButton
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtBudgetYear_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtBudgetYear_LostFocus()
On Error GoTo ErrHandle

   Call usrACCU2141.OnBudgetYearChange(txtBudgetYear.Text)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtBudgetYear_LostFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtWDDocNo_Change()
On Error GoTo ErrHandle

   If iMode = Add Or iMode = edit Then GoTo BEFORE_EXIT
   Call SetIMode(Initial, False)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtWDDocNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function getDocTypeName(pRevenueTypeId As Long) As String
On Error GoTo ErrHandle
   Dim mDocType As String
   
'   If pRevenueTypeId > 1 Then pRevenueTypeId = pRevenueTypeId - 1
'
'
'   Select Case pRevenueTypeId
'      Case 1: getDocTypeName = "ค่าเช่าเครื่องจักรกล"
'              mDocType = "1"
'      Case 2: getDocTypeName = "ค่าขายทอดตลาดเครื่องจักร"
'              mDocType = "2"
'      Case 3: getDocTypeName = "ค่าขายทอดตลาดพัสดุชำรุด"
'              mDocType = "2"
'      Case 4: getDocTypeName = "ค่าอุบัติเหตุ (ชดใช้ค่าเสียหาย)"
'              mDocType = "5"
'      Case 5: getDocTypeName = "ค่าปรับผิดสัญญา"
'              mDocType = "5"
'      Case 6: getDocTypeName = "รายรับอื่นๆ"
'              mDocType = "5"
'      Case 7: getDocTypeName = "เงินประกันสัญญาขายทอดตลาดเครื่องจักรกล"
'              mDocType = "3"
'      Case 8: getDocTypeName = "เงินประกันสัญญาขายทอดตลาดพัสดุชำรุด"
'              mDocType = "3"
'      Case 9: getDocTypeName = "เงินประกันสัญญาอื่นๆ"
'              mDocType = "3"
'      Case 10: getDocTypeName = "เงินประกันตัวลูกจ้าง"
'              mDocType = "4"
'      Case 13: getDocTypeName = "ดอกเบี้ยเงินฝากธนาคาร"
'              mDocType = "6"
'   End Select
'   txtDocTypeName.Text = getDocTypeName
'   txtDocTypeName.tag = mDocType
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "getDocTypeName")
   err.Raise gErrhandler.LastErrNo, "getDocTypeName", gErrhandler.LastErrMsg
End Function

Private Function A2_SendWithdraw() As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
      
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "WD_ID", txtWDDocNo.tag) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "STEP_FLAG", IIf(mStepFlag <> "2", "2", "3")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mWdBudgetYear) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A2_SendWithdraw", pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Update(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   
   A2_SendWithdraw = True
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "A2_SendWithdraw")
   err.Raise gErrhandler.LastErrNo, "A2_SendWithdraw", gErrhandler.LastErrMsg
End Function

Private Function A2_AppWithDraw(Optional servicOption As String = "1") As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim orgCenter As String
   
   If mDocOrgId <> gUser.ORG_ID Then
        orgCenter = "N"
   Else
        orgCenter = gUser.ORG_CENTER
   End If
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CENTER", orgCenter) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "WD_ID", txtWDDocNo.tag) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", servicOption) Then GoTo BEFORE_EXIT
   
'   If (mStepFlag = "3" And mApproveFlag = "S") Or ((mRevenueTypeId = "8" Or mRevenueTypeId = "9" Or mRevenueTypeId = "10" Or mRevenueTypeId = "11" Or mRevenueTypeId = "17" Or mRevenueTypeId = "18") And mStepFlag = "2") Then
      If servicOption = "1" Then
         If Not usrACCU2141.AddVarApprove(pSASD) Then GoTo BEFORE_EXIT
      End If
'   End If
  
   If Not CallService(gSaSc, "A2_AppWithDraw", pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Update(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   A2_AppWithDraw = True
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "A2_AppWithDraw")
   err.Raise gErrhandler.LastErrNo, "A2_AppWithDraw", gErrhandler.LastErrMsg
End Function

Private Function A2_TransWithdraw(serviceOption As TransServiceOption) As Boolean
On Error GoTo ErrHandle
   
   A2_TransWithdraw = False
   
   Dim pSASD As Long
   Dim rcode As Long
   
   If serviceOption = TransServiceOption.EN_TRANS Then
      If Not ShowLookUPAcc() Then GoTo BEFORE_EXIT
   End If
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", CStr(serviceOption)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CENTER", gUser.ORG_CENTER) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_ORG_CENTER", mDocOrgCenter) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "WD_ID", txtWDDocNo.tag) Then GoTo BEFORE_EXIT
   
   If Not usrACCU2141.AddVarTrans(pSASD) Then GoTo BEFORE_EXIT
   If serviceOption = TransServiceOption.EN_TRANS Then
      If Not mClsJournal.AddVar_InsAcc(pSASD) Then GoTo BEFORE_EXIT
   End If
  
   If Not CallService(gSaSc, "A2_TransWithdraw", pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Update(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   A2_TransWithdraw = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "A2_TransWithdraw")
   err.Raise gErrhandler.LastErrNo, "A2_TransWithdraw", gErrhandler.LastErrMsg
End Function

Private Function ShowLookUPAcc() As Boolean
On Error GoTo ErrHandle
   
   Dim pSASD As Long
   
   ShowLookUPAcc = False
   
   Set mClsJournal = New clsAccJournal
      
   Call mClsJournal.Initialize(A2_LstWithdrawJr)
   Call mClsJournal.AddHeader(mWdBudgetYear, gUser.ORG_ID, DateDMY2YMD(mskDate.Text), "", "EF18")
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "WD_ID", txtWDDocNo.tag) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TRANS_DATE", DateDMY2YMD(usrACCU2141.TransDate)) Then GoTo BEFORE_EXIT
   
   If Not mClsJournal.AddVar_A2_LstWithdrawJr(pSASD) Then GoTo BEFORE_EXIT
   If Not mClsJournal.ShowLookUpAccJR Then GoTo BEFORE_EXIT
   
   ShowLookUPAcc = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowLookUPAcc")
   err.Raise gErrhandler.LastErrNo, "ShowLookUPAcc", gErrhandler.LastErrMsg
End Function

Private Function A2_GetWithdraw() As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CENTER", gUser.ORG_CENTER) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "WD_DOC_NO", txtWDDocNo.Text) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A2_GetWithdraw", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   usrACCU2141.rcode = rcode
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
      
   mDocOrgCenter = ""
   txtWDDocNo.Text = gSaSc.SASDGetValue(rcode, "WD_DOC_NO")
   txtWDDocNo.tag = gSaSc.SASDGetValue(rcode, "WD_ID")
   mWdBudgetYear = gSaSc.SASDGetValue(rcode, "BUDGET_YEAR")
   txtBudgetYear.Text = gSaSc.SASDGetValue(rcode, "REF_BUDGET_YEAR")
   usrACCU2141.budgetYear = gSaSc.SASDGetValue(rcode, "BUDGET_YEAR")
   mskDate.Text = ThaiDate(gSaSc.SASDGetValue(rcode, "WD_DOC_DATE"))
   txtDocTypeName.Text = gSaSc.SASDGetValue(rcode, "REVENUE_TYPE_NAME")
   mRevenueTypeId = gSaSc.SASDGetValue(rcode, "REVENUE_TYPE_ID")
   cboSendType.listindex = DecodeSendType(gSaSc.SASDGetValue(rcode, "REPATRIATE_TYPE"))
   mRefDocType = gSaSc.SASDGetValue(rcode, "REF_DOC_TYPE")
   txtCreateUser.Text = gSaSc.SASDGetValue(rcode, "CREATE_USER")
   txtCreateDate.Text = ThaiDate(gSaSc.SASDGetValue(rcode, "CREATE_DATETIME"))
   txtUpdateDate.Text = ThaiDate(gSaSc.SASDGetValue(rcode, "UPDATE_DATETIME"))
   txtUpdateUser.Text = gSaSc.SASDGetValue(rcode, "UPDATE_USER")
   mStepFlag = gSaSc.SASDGetValue(rcode, "STEP_FLAG")
   mApproveFlag = gSaSc.SASDGetValue(rcode, "APPR_FLAG")
   usrACCU2141.DocType = txtDocTypeName.tag
   txtDocDate.Text = IIf(gSaSc.SASDGetValue(rcode, "DOC_DATE") <> "", ThaiDate(gSaSc.SASDGetValue(rcode, "DOC_DATE")), "")
   txtDocNO.Text = gSaSc.SASDGetValue(rcode, "DOC_NO")
   txtWdBgYear.Text = gSaSc.SASDGetValue(rcode, "WD_BUDGET_YEAR")
   mDocOrgId = gSaSc.SASDGetValue(rcode, "ORG_ID")
   mDocOrgCenter = gSaSc.SASDGetValue(rcode, "ORG_CENTER")
   
   mTransDate = SASDGetValue(gSaSc, rcode, "TRANS_DATE")
   
   Call OnDocTypeChange
   A2_GetWithdraw = True
   
BEFORE_EXIT:
   Call usrACCU2141.Rebine(rcode)
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "A2_GetWithdraw")
   err.Raise gErrhandler.LastErrNo, "A2_GetWithdraw", gErrhandler.LastErrMsg
End Function

Private Sub GetData()
On Error GoTo ErrHandle
   
   If Not A2_GetWithdraw Then
      Call SetIMode(Initial, False)
   Else
      Call SetIMode(Ready)
   End If
   mLock.UnlockUI
   If txtWDDocNo.Enabled And txtWDDocNo.Visible Then txtWDDocNo.SetFocus
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "getdata")
   err.Raise gErrhandler.LastErrNo, "getdata", gErrhandler.LastErrMsg
End Sub

Private Sub txtWDDocNo_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyAscii <> vbKeyReturn Then GoTo BEFORE_EXIT
   If iMode = Add Or iMode = edit Then GoTo BEFORE_EXIT
   
   If Not AccValidate_Lengh(txtWDDocNo.Text, "เอกสารขอถอนคืนเลขที่", 1, 20, True) Then
      mLock.UnlockUI
      txtWDDocNo.SetFocus
      GoTo BEFORE_EXIT
   End If
      
   
   If Not CheckKeyPress_Permission(cmdSearch.tag, 13) Then GoTo BEFORE_EXIT
   
   Call GetData
   
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtWDDocNo_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub usrACCU2141_InvlidPrecondition(ControlName As String)
On Error GoTo ErrHandle
   
   Select Case ControlName
      Case txtBudgetYear.name
         mLock.UnlockUI
         txtBudgetYear.SetFocus
      Case mskDate.name
         mLock.UnlockUI
         mskDate.SetFocus
      
   End Select
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "usrACCU2141_InvlidPrecondition")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub DisableButton(Optional bClearLblStatus As Boolean = True)
On Error GoTo ErrHandle
   
   cmdApprove.Left = cmdSend.Left
   cmdApprove.Visible = False
   cmdApprove.Enabled = False
   cmdSend.Visible = False
   cmdSend.Enabled = False
   cmdCancelSend.Visible = False
   cmdCancelSend.Enabled = False
   cmdCancelApprove.Visible = False
   cmdCancelApprove.Enabled = False
   cmdTransWithdraw.Visible = False
   cmdTransWithdraw.Enabled = False
   cmdCancelTransWithdraw.Visible = False
   cmdCancelTransWithdraw.Enabled = False
   If bClearLblStatus Then lblStatus.Caption = ""
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DisableButton")
   err.Raise gErrhandler.LastErrNo, "DisableButton", gErrhandler.LastErrMsg
End Sub


Private Sub ChkStepFlag()
On Error GoTo ErrHandle
'1 = จัดทำเอกสาร
'2 = ออกเลขแล้ว
'3 = ส่งส่วนกลาง
'4 = กำลังดำเนินการเบิกจ่าย
'5 = ถอนคืนแล้ว
   Dim statusName As String
   statusName = ""
   Select Case val(mStepFlag)
      Case 1
         statusName = "จัดทำเอกสาร"
         Call DisableButton
      Case 2
         statusName = "ออกเลขแล้ว"
         cmdEdit.Enabled = False
         cmdDelete.Enabled = False
         
         cmdCancelApprove.Visible = False
         cmdCancelApprove.Enabled = False
         cmdCancelSend.Visible = False
         cmdCancelSend.Enabled = False
         
         Select Case val(mRevenueTypeId)
            Case 8, 9, 10, 11, 17, 18
               If mApproveFlag = ACTIVE_CODE Then
                  statusName = "อนุมัติ"
               ElseIf mApproveFlag = CANCEL_CODE Then
                  statusName = "ไม่อนุมัติ"
               End If
                
               If mApproveFlag <> "S" Then
                  cmdApprove.Visible = False
                  cmdApprove.Enabled = False
                  cmdSend.Visible = False
                  cmdSend.Enabled = False
                  cmdCancelApprove.Visible = True
                  cmdCancelApprove.Enabled = True
               Else
                  cmdApprove.Visible = True
                  cmdApprove.Enabled = True
                  cmdSend.Visible = False
                  cmdSend.Enabled = False
               End If
               
'               If mDocOrgId = gUser.org_id Then
'                  cmdApprove.Visible = True
'                  cmdApprove.Enabled = cBoolTag(cmdApprove.tag)
'               Else
'                  cmdApprove.Visible = False
'               End If
'               cmdSend.Visible = False
'               cmdSend.Enabled = False
            Case Else
               If mDocOrgId = gUser.ORG_ID And gUser.IsOrgCenter Then
                  If mApproveFlag = ACTIVE_CODE Then
                     statusName = "อนุมัติ"
                  ElseIf mApproveFlag = CANCEL_CODE Then
                     statusName = "ไม่อนุมัติ"
                  End If
                  
                  If mApproveFlag <> "S" Then
                     cmdApprove.Visible = False
                     cmdApprove.Enabled = False
                     cmdSend.Visible = False
                     cmdSend.Enabled = False
                     cmdCancelApprove.Visible = True
                     cmdCancelApprove.Enabled = True
                  Else
                     cmdApprove.Visible = True
                     cmdApprove.Enabled = True
                     cmdSend.Visible = False
                     cmdSend.Enabled = False
                  End If
               Else
                  cmdApprove.Visible = False
                  cmdApprove.Enabled = False
                  cmdSend.Visible = True
                  cmdSend.Enabled = cBoolTag(cmdSend.tag)
               End If
         End Select
         
         If EncodeSendType(cboSendType.listindex) = "P" And mApproveFlag = "Y" And gUser.IsOrgCenter Then
            cmdTransWithdraw.Visible = True
            cmdTransWithdraw.Enabled = cBoolTag(cmdTransWithdraw.tag)
         Else
            cmdTransWithdraw.Visible = False
            cmdTransWithdraw.Enabled = False
         End If
         cmdCancelTransWithdraw.Visible = False
         cmdCancelTransWithdraw.Enabled = False
         
      Case 3
         cmdEdit.Enabled = False
         cmdDelete.Enabled = False
         cmdSend.Visible = False
         cmdSend.Enabled = False
         
         If mApproveFlag = "S" Then
            cmdCancelApprove.Visible = False
            cmdCancelApprove.Enabled = False
            statusName = "ส่งส่วนกลาง"
            cmdApprove.Left = cmdCancelSend.Left
            If mDocOrgId = gUser.ORG_ID Then
               cmdCancelSend.Visible = True
               cmdCancelSend.Enabled = cBoolTag(cmdCancelSend.tag)
               cmdApprove.Visible = False
               cmdApprove.Enabled = False
            Else
               cmdApprove.Visible = gUser.IsOrgCenter
               cmdApprove.Enabled = cBoolTag(cmdApprove.tag)
               cmdCancelSend.Visible = False
               cmdCancelSend.Enabled = False
            End If
         
            If mDocOrgId = gUser.ORG_ID And gUser.IsOrgCenter Then
               cmdApprove.Visible = gUser.IsOrgCenter
               cmdApprove.Enabled = cBoolTag(cmdApprove.tag)
               cmdApprove.Left = cmdCancelSend.Left + cmdCancelSend.Width + 50
            End If
            
         Else
                
            cmdCancelSend.Visible = False
            cmdCancelSend.Enabled = False
            cmdSend.Visible = False
            cmdSend.Enabled = False
            cmdApprove.Visible = False
            cmdApprove.Enabled = False
                  
            Select Case val(mRevenueTypeId)
               Case 8, 9, 10, 11, 17, 18
                  If mApproveFlag = ACTIVE_CODE Then
                      statusName = "อนุมัติ"
                  ElseIf mApproveFlag = CANCEL_CODE Then
                     statusName = "ไม่อนุมัติ"
                  End If
                  
                  If mDocOrgId = gUser.ORG_ID Then
                     cmdCancelApprove.Visible = True
                     cmdCancelApprove.Enabled = cBoolTag(cmdApprove.tag)
                 Else
                     cmdCancelApprove.Visible = False
                 End If
               
               Case Else
                  If mApproveFlag = ACTIVE_CODE Then
                     If mDocOrgId = gUser.ORG_ID And gUser.IsOrgCenter Then
                        statusName = "อนุมัติ"
                        cmdCancelApprove.Visible = True
                        cmdCancelApprove.Enabled = cBoolTag(cmdApprove.tag)
                     Else
                        statusName = "ส่วนกลางอนุมัติ"
                        If mDocOrgId = gUser.ORG_ID Then
                            cmdCancelApprove.Visible = True
                            cmdCancelApprove.Enabled = cBoolTag(cmdApprove.tag)
                        ElseIf gUser.IsOrgCenter Then
                            cmdCancelApprove.Visible = True
                            cmdCancelApprove.Enabled = cBoolTag(cmdApprove.tag)
                        Else
                            cmdCancelApprove.Visible = False
                        End If
                     End If
                  ElseIf mApproveFlag = CANCEL_CODE Then
                      If mDocOrgId = gUser.ORG_ID And gUser.IsOrgCenter Then
                        statusName = "ไม่อนุมัติ"
                        cmdCancelApprove.Visible = True
                        cmdCancelApprove.Enabled = cBoolTag(cmdApprove.tag)
                     Else
                        statusName = "ส่วนกลางไม่อนุมัติ"
                        If mDocOrgId = gUser.ORG_ID Then
                            cmdCancelApprove.Visible = True
                            cmdCancelApprove.Enabled = cBoolTag(cmdApprove.tag)
                        ElseIf gUser.IsOrgCenter Then
                            cmdCancelApprove.Visible = True
                            cmdCancelApprove.Enabled = cBoolTag(cmdApprove.tag)
                        Else
                            cmdCancelApprove.Visible = False
                        End If
                     End If
                  End If
            End Select
            
         End If
         
         If EncodeSendType(cboSendType.listindex) = "P" And mApproveFlag = "Y" And gUser.IsOrgCenter Then
            cmdTransWithdraw.Visible = True
            cmdTransWithdraw.Enabled = cBoolTag(cmdTransWithdraw.tag)
         Else
            cmdTransWithdraw.Visible = False
            cmdTransWithdraw.Enabled = False
         End If
         
         cmdCancelTransWithdraw.Visible = False
         cmdCancelTransWithdraw.Enabled = False
      
      Case 4
         statusName = "กำลังดำเนินการเบิกจ่าย"
         cmdEdit.Enabled = False
         cmdDelete.Enabled = False
         cmdCancelSend.Visible = False
         cmdCancelSend.Enabled = False
         cmdSend.Visible = False
         cmdSend.Enabled = False
         cmdApprove.Visible = gUser.IsOrgCenter
         cmdApprove.Enabled = False
         
         cmdCancelApprove.Visible = gUser.IsOrgCenter
         cmdCancelApprove.Enabled = False
         
         cmdTransWithdraw.Visible = False
         cmdTransWithdraw.Enabled = False
         cmdCancelTransWithdraw.Visible = False
         cmdCancelTransWithdraw.Enabled = False
         
      Case 5
         statusName = "เบิกจ่ายแล้ว"
         cmdEdit.Enabled = False
         cmdDelete.Enabled = False
         cmdCancelSend.Visible = False
         cmdCancelSend.Enabled = False
         cmdSend.Visible = False
         cmdSend.Enabled = False
         
         cmdApprove.Visible = True
         cmdApprove.Enabled = False
         
         cmdCancelApprove.Visible = gUser.IsOrgCenter
         cmdCancelApprove.Enabled = False
         
         cmdTransWithdraw.Visible = False
         cmdTransWithdraw.Enabled = False
         If EncodeSendType(cboSendType.listindex) = "P" And mApproveFlag = "Y" And gUser.IsOrgCenter And Len(mTransDate) <> 0 Then
            statusName = "โอนเงินแล้ว"
            cmdCancelTransWithdraw.Visible = True
            cmdCancelTransWithdraw.Enabled = cBoolTag(cmdCancelTransWithdraw.tag)
         Else
            cmdCancelTransWithdraw.Visible = False
            cmdCancelTransWithdraw.Enabled = False
         End If
   
   End Select
   If statusName <> "" Then statusName = "สถานะ : " & statusName
   lblStatus.Caption = statusName
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ChkStepFlag")
   err.Raise gErrhandler.LastErrNo, "ChkStepFlag", gErrhandler.LastErrMsg
End Sub

Private Function A2_LstRevenueTypeForRcp() As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim revenueType As String
   
   A2_LstRevenueTypeForRcp = False
   pSASD = gSaSc.SASDAlloc
   
   mWdBudgetYear = GetBudgetYear(mskDate.Text)
   
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mWdBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SRH_OPTION", "5") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REVENUE_TYPE_ID", mRevenueTypeId) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, "A2_LstRevenueTypeForRcp", pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   txtDocTypeName.Text = gSaSc.SASDGetValue(rcode, "REVENUE_TYPE_NAME")
   txtDocTypeName.tag = gSaSc.SASDGetValue(rcode, "REVENUE_TYPE_ID")
   mRevenueTypeId = gSaSc.SASDGetValue(rcode, "REVENUE_TYPE_ID")
   
   Call OnDocTypeChange
   
   A2_LstRevenueTypeForRcp = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "A2_LstRevenueTypeForRcp")
   err.Raise gErrhandler.LastErrNo, "A2_LstRevenueTypeForRcp", gErrhandler.LastErrMsg
End Function

Private Function EncodeSendType(Index As Integer) As String
On Error GoTo ErrHandle
   
   Select Case Index
      Case 1
         EncodeSendType = "I"
      Case 2
         EncodeSendType = "P"
      Case 3
         EncodeSendType = "C"
      Case Else
         EncodeSendType = ""
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EncodeSendType")
   err.Raise gErrhandler.LastErrNo, "EncodeSendType", gErrhandler.LastErrMsg
End Function

Private Function DecodeSendType(value As String) As Integer
On Error GoTo ErrHandle
   
   Select Case value
      Case "I"
         DecodeSendType = 1
      Case "P"
         DecodeSendType = 2
      Case "C"
         DecodeSendType = 3
      Case Else
         DecodeSendType = -1
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DecodeSendType")
   err.Raise gErrhandler.LastErrNo, "DecodeSendType", gErrhandler.LastErrMsg
End Function

