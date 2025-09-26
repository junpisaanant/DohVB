VERSION 5.00
Begin VB.Form frmCopyBudgetFrame 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "คัดลอกข้อมูลกำหนดวงเงินการปรับปรุงสภาพ"
   ClientHeight    =   1935
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   4830
   ForeColor       =   &H00000000&
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1935
   ScaleWidth      =   4830
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H00000000&
      Height          =   1335
      Left            =   120
      TabIndex        =   4
      Top             =   90
      Width           =   4605
      Begin EMS.SmartTextBox txtBudgetYearTo 
         Height          =   315
         Left            =   2490
         TabIndex        =   1
         Top             =   750
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         InputStyle      =   1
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
      Begin EMS.SmartTextBox txtBudgetYearFr 
         Height          =   315
         Left            =   2490
         TabIndex        =   0
         Top             =   330
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         InputStyle      =   1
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
      Begin VB.Label lblBYFr 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         Caption         =   "คัดลอกจากปีงบประมาณ :"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   690
         TabIndex        =   6
         Top             =   390
         Width           =   1725
      End
      Begin VB.Label lblBYTo 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         Caption         =   "ไปยังปีงบประมาณ :"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   1080
         TabIndex        =   5
         Top             =   810
         Width           =   1335
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ยกเลิก"
      Height          =   315
      Left            =   3600
      TabIndex        =   3
      Top             =   1530
      Width           =   1150
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "ตกลง"
      Height          =   315
      Left            =   2310
      TabIndex        =   2
      Top             =   1530
      Width           =   1150
   End
End
Attribute VB_Name = "frmCopyBudgetFrame"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME As String = "frmCopyBudgetFrame"
Private Const TITLE_NAME As String = "คัดลอกข้อมูลกำหนดวงเงินการปรับปรุงสภาพ"

Private mLock As clsLockUI
Private mSelectOK As Boolean

Private mBudgetYearFrom As String
Private mBudgetYearTo As String

Public Property Get P_BUDGET_YEAR_FROM() As String
   P_BUDGET_YEAR_FROM = mBudgetYearFrom
End Property

Public Property Get P_BUDGET_YEAR_TO() As String
   P_BUDGET_YEAR_TO = mBudgetYearTo
End Property

Public Property Get P_SELECT_OK() As Boolean
   P_SELECT_OK = mSelectOK
End Property

Private Sub DoExit()
On Error GoTo ErrHandle

   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "doexit")
   err.Raise gErrhandler.LastErrNo, "doexit", gErrhandler.LastErrMsg
End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle

   Call DoExit

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

ValidateData = False

   If Trim$(txtBudgetYearFr.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblBYFr.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtBudgetYearFr.Enabled Then txtBudgetYearFr.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtBudgetYearTo.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblBYTo.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtBudgetYearFr.Enabled Then txtBudgetYearFr.SetFocus
      GoTo BEFORE_EXIT
   End If

ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub cmdOk_Click()
On Error GoTo ErrHandle

   If Not ValidateData() Then GoTo BEFORE_EXIT
   
   mBudgetYearFrom = Trim$(txtBudgetYearFr.Text)
   mBudgetYearTo = Trim$(txtBudgetYearTo.Text)
   
   mSelectOK = True
   
   Call DoExit

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdOk_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call InitForm_Style(Me, False, True, True)
   Call CenterForm(Me)

   Me.Caption = TITLE_NAME & " [" & Me.name & "]"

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

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set frmCopyBudgetFrame = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
