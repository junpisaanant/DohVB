VERSION 5.00
Begin VB.Form frmACCS511_1 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "ข้อมูลสมุดบัญชี  [ACCS511_1] "
   ClientHeight    =   1245
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   7980
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1245
   ScaleWidth      =   7980
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   1635
      Left            =   0
      TabIndex        =   5
      Top             =   -120
      Width           =   7995
      Begin VB.ComboBox cboMonth 
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   1245
         Style           =   2  'Dropdown List
         TabIndex        =   1
         Top             =   750
         Width           =   1485
      End
      Begin VB.CommandButton cmdSelect 
         Caption         =   "เลือก"
         Height          =   375
         Left            =   6450
         TabIndex        =   3
         Top             =   270
         Width           =   1335
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ยกเลิก"
         Height          =   375
         Left            =   6450
         TabIndex        =   4
         Top             =   750
         Width           =   1335
      End
      Begin VB.ComboBox cboBookBank 
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   1245
         Style           =   2  'Dropdown List
         TabIndex        =   0
         Top             =   330
         Width           =   5100
      End
      Begin EMS.SmartTextBox txtYear 
         Height          =   315
         Left            =   3060
         TabIndex        =   2
         Top             =   750
         Width           =   675
         _ExtentX        =   1191
         _ExtentY        =   556
         Alignment       =   2
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         InputStyle      =   1
         MaxValue        =   9999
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
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ปี"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   2820
         TabIndex        =   8
         Top             =   825
         Width           =   105
      End
      Begin VB.Label lblMonth 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "เดือน"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   795
         TabIndex        =   7
         Top             =   780
         Width           =   390
      End
      Begin VB.Label lblBookBank 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ชื่อสมุดบัญชี"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   345
         TabIndex        =   6
         Top             =   360
         Width           =   840
      End
   End
End
Attribute VB_Name = "frmACCS511_1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmACCS511_1"
Private Const SCREEN_ID = "ACCS511_1"
Private Const TITLE_NAME = "ข้อมูลสมุดบัญชี"

Private mLock As clsLockUI
Private m_Cancel As Boolean
Private m_OPTION_STATUS As Boolean
Private mCArrayCbo As CgrdArray
Private mSRH_OPTION As String
Private m_MONTH As String
Private m_YEAR As String
Private m_BOOK_BANK_ID As String
Private m_BOOK_BANK_NAME As String
Private m_BOOK_BANK_NO As String

Public Property Let gSRH_OPTION(val As String)
   mSRH_OPTION = val
End Property

Public Property Get SelectCancel() As Boolean
   SelectCancel = m_Cancel
End Property

Public Property Get gMONTH() As String
   gMONTH = m_MONTH
End Property
Public Property Get gYEAR() As String
   gYEAR = m_YEAR
End Property

Public Property Let gOPTION_STATUS(pData As Boolean)
   m_OPTION_STATUS = pData
End Property

Public Property Get gBOOK_BANK_ID() As String
   gBOOK_BANK_ID = m_BOOK_BANK_ID
End Property

Public Property Get gBOOK_BANK_NAME() As String
   gBOOK_BANK_NAME = m_BOOK_BANK_NAME
End Property

Public Property Get gBOOK_BANK_NO() As String
   gBOOK_BANK_NO = m_BOOK_BANK_NO
End Property

Private Sub DoExit()
On Error GoTo ErrHandle

   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   Err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Sub cmdSelect_Click()
On Error GoTo ErrHandle
      
   If cboMonth.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "เดือน"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If cboMonth.Enabled Then cboMonth.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If txtYear.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ปี"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtYear.Enabled Then txtYear.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Len(txtYear.Text) <> 4 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "ปี", "กรุณาระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtYear.Enabled Then txtYear.SetFocus
      GoTo BEFORE_EXIT
   End If
      
   Call GetIndexOfCboMonth(cboMonth, m_MONTH)
   m_YEAR = txtYear.Text
   m_BOOK_BANK_ID = mCArrayCbo.data(cboBookBank.listindex + 1, COL_BOOK_BANK.BOOK_BANK_ID)
   m_BOOK_BANK_NAME = mCArrayCbo.data(cboBookBank.listindex + 1, COL_BOOK_BANK.BOOK_BANK_NAME)
   m_BOOK_BANK_NO = mCArrayCbo.data(cboBookBank.listindex + 1, COL_BOOK_BANK.BOOK_BANK_NO)
   m_Cancel = False
   Call DoExit
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdSelect_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   
   m_Cancel = True
   Call DoExit

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub Form_Activate()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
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
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Set mCArrayCbo = New CgrdArray
   Call InitForm_Style(Me, True, True, True)
   m_Cancel = True
   Call CenterForm(Me)
   Call mCArrayCbo.Init(COL_BOOK_BANK.count)
   Call LoadComboMonth(cboMonth)
   
   If LoadCboBookBank(cboBookBank, mCArrayCbo, mSRH_OPTION, , False, False) Then
      cboBookBank.listindex = 0
      cmdSelect.Enabled = True
   Else
      cmdSelect.Enabled = False
   End If
   
   cboMonth.Text = LongMonthTH(val(Mid$(gCurrentDateTime, 6, 2)))
   txtYear.Text = val(Mid$(gCurrentDateTime, 1, 4)) + 543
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
   Set mCArrayCbo = Nothing
   Set frmACCS511_1 = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

