VERSION 5.00
Begin VB.Form frmEMSS119p 
   BackColor       =   &H00FFFFFF&
   Caption         =   "พิมพ์ข้อมูลรุ่นเครื่องจักรกล"
   ClientHeight    =   1695
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   5745
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1695
   ScaleWidth      =   5745
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      BackColor       =   &H00EECCAA&
      Height          =   1530
      Left            =   90
      TabIndex        =   5
      Top             =   75
      Width           =   5565
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ยกเลิก"
         Height          =   315
         Left            =   4350
         TabIndex        =   4
         Top             =   870
         Width           =   1005
      End
      Begin VB.CommandButton cmdPrint 
         Caption         =   "ก่อนพิมพ์"
         Height          =   315
         Left            =   4350
         TabIndex        =   3
         Top             =   450
         Width           =   1005
      End
      Begin EMS.SmartTextBox txtToEQ 
         Height          =   315
         Left            =   3210
         TabIndex        =   1
         Top             =   480
         Width           =   945
         _ExtentX        =   1667
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         InputStyle      =   1
         MaxValue        =   0
         MaxLength       =   3
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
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
      Begin EMS.SmartTextBox txtFromEQ 
         Height          =   315
         Left            =   1845
         TabIndex        =   0
         Top             =   495
         Width           =   945
         _ExtentX        =   1667
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         InputStyle      =   1
         MaxValue        =   0
         MaxLength       =   3
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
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
      Begin EMS.SmartTextBox txtEqMODEL 
         Height          =   315
         Left            =   1845
         TabIndex        =   2
         Top             =   885
         Width           =   945
         _ExtentX        =   1667
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         InputStyle      =   1
         MaxValue        =   0
         MaxLength       =   3
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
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
      Begin VB.Label lblEqMODEL 
         BackColor       =   &H00EECCAA&
         Caption         =   "รหัสรุ่นเครื่องจักรกล"
         Height          =   315
         Left            =   60
         TabIndex        =   8
         Top             =   900
         Width           =   1875
      End
      Begin VB.Label lblToEQ 
         BackColor       =   &H00EECCAA&
         Caption         =   "ถึง"
         Height          =   300
         Left            =   2910
         TabIndex        =   7
         Top             =   510
         Width           =   255
      End
      Begin VB.Label lblFromEQ 
         BackColor       =   &H00EECCAA&
         Caption         =   "รหัสยี่ห้อเครื่องจักรกลจาก"
         Height          =   315
         Left            =   60
         TabIndex        =   6
         Top             =   510
         Width           =   1875
      End
   End
End
Attribute VB_Name = "frmEMSS119p"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const TITLE_NAME As String = "พิมพ์ข้อมูลยี่ห้อเครื่องจักร"
Private Const MODULE_NAME As String = "frmEMSS119p"
Private mLock As clsLockUI
Private mSelectPrint As Boolean
Private mMP As Long
Private mFromEQ As String
Private mToEQ As String
Private mEqMODEL As String

Public Property Get FromEQ() As String
   FromEQ = mFromEQ
End Property
Public Property Get ToEQ() As String
   ToEQ = mToEQ
End Property

Public Property Get EqMODEL() As String
   EqMODEL = mEqMODEL
End Property

Public Property Get SelectPrint() As Boolean
   SelectPrint = mSelectPrint
End Property

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   
   mSelectPrint = False
   Me.Hide
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If Not ValidateData Then GoTo BEFORE_EXIT
   mSelectPrint = True
   mFromEQ = Trim$(txtFromEQ.Text)
   mToEQ = Trim$(txtToEQ.Text)
   mEqMODEL = Trim$(txtEqMODEL.Text)
   Me.Hide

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
Private Function ValidateData()
On Error GoTo ErrHandle

   ValidateData = False
   
   If ((Trim$(txtFromEQ.Text) = "") And (Trim$(txtEqMODEL.Text) = "")) Then
      Call GetResMsg(0, GetMsg(Require_Condition), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtFromEQ.Enabled Then txtFromEQ.SetFocus
      GoTo BEFORE_EXIT
   End If
   If txtFromEQ.Text <> "" Then
      If Not IsNumeric(txtFromEQ.Text) Or Len(Trim$(txtFromEQ.Text)) < 3 Then
         Call GetResMsg(0, GetMsg(Invalid_Data), lblFromEQ.Caption & "โปรดระบุเป็นตัวเลข 3 ตำแหน่ง", vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI: If txtFromEQ.Enabled Then txtFromEQ.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   If txtEqMODEL.Text <> "" Then
      If Not IsNumeric(txtEqMODEL.Text) Or Len(Trim$(txtEqMODEL.Text)) < 3 Then
         Call GetResMsg(0, GetMsg(Invalid_Data), lblEqMODEL.Caption & "โปรดระบุเป็นตัวเลข 3 ตำแหน่ง", vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI: If txtEqMODEL.Enabled Then txtEqMODEL.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   If txtToEQ.Text <> "" Then
      If Not IsNumeric(txtToEQ.Text) Or Len(Trim$(txtToEQ.Text)) < 3 Then
         Call GetResMsg(0, GetMsg(Invalid_Data), lblToEQ.Caption & "โปรดระบุเป็นตัวเลข 3 ตำแหน่ง", vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI: If txtToEQ.Enabled Then txtToEQ.SetFocus
         GoTo BEFORE_EXIT
      End If
      If (val(Trim$(txtToEQ.Text)) - val(Trim$(txtFromEQ.Text))) < 0 Then
         Call GetResMsg(0, GetMsg(Invalid_Data), lblFromEQ.Caption & "มากกว่า" & lblToEQ.Caption, vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI: If txtFromEQ.Enabled Then txtFromEQ.SetFocus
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
Private Sub Form_Load()
On Error GoTo ErrHandle

   mMP = Screen.MousePointer

   Set mLock = New clsLockUI
   Call mLock.Init(Me)

   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call InitForm_Style(Me)
   Call CenterForm(Me)
   Screen.MousePointer = vbDefault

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
   Screen.MousePointer = mMP
   Set frmEMSS119p = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub txtFromEQ_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtFromEQ)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtFromEQ_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "txtFromEQ_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub txtFromEQ_LostFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtFromEQ)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtFromEQ_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "txtFromEQ_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub txtToEQ_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtToEQ)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtToEQ_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "txtToEQ_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub txtToEQ_LostFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtToEQ)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtToEQ_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "txtToEQ_GotFocus", gErrhandler.LastErrMsg
End Sub



