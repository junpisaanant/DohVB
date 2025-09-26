VERSION 5.00
Begin VB.Form frmEMSS237p 
   BackColor       =   &H00FFFFFF&
   Caption         =   "พิมพ์กลุ่มค่าเช่า"
   ClientHeight    =   1695
   ClientLeft      =   3750
   ClientTop       =   345
   ClientWidth     =   5745
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1695
   ScaleWidth      =   5745
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   1470
      Left            =   90
      TabIndex        =   4
      Top             =   120
      Width           =   5565
      Begin EMS.SmartTextBox txtToEQ 
         Height          =   315
         Left            =   3210
         TabIndex        =   1
         Top             =   435
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   4210752
         DisableForeColor=   16777215
         InputStyle      =   1
         MaxValue        =   0
         MaxLength       =   2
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
         Left            =   1935
         TabIndex        =   0
         Top             =   435
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   4210752
         DisableForeColor=   16777215
         InputStyle      =   1
         MaxValue        =   0
         MaxLength       =   2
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
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ยกเลิก"
         Height          =   345
         Left            =   4275
         TabIndex        =   3
         Top             =   825
         Width           =   1110
      End
      Begin VB.CommandButton cmdPrint 
         Caption         =   "ก่อนพิมพ์"
         Height          =   345
         Left            =   4275
         TabIndex        =   2
         Top             =   420
         Width           =   1110
      End
      Begin EMS.SmartTextBox txtGROUP_CODE 
         Height          =   315
         Left            =   1935
         TabIndex        =   7
         Top             =   870
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   4210752
         DisableForeColor=   16777215
         InputStyle      =   1
         MaxValue        =   0
         MaxLength       =   2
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
      Begin VB.Label lblGROUP_CODE 
         BackColor       =   &H00FFFFFF&
         Caption         =   "รหัสกลุ่มเครื่องจักรกล"
         Height          =   285
         Left            =   300
         TabIndex        =   8
         Top             =   885
         Width           =   1575
      End
      Begin VB.Label lblToEQ 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ถึง"
         Height          =   195
         Left            =   2895
         TabIndex        =   6
         Top             =   450
         Width           =   180
      End
      Begin VB.Label lblFromEQ 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "รหัสเครื่องจักรกลจาก"
         Height          =   195
         Left            =   300
         TabIndex        =   5
         Top             =   450
         Width           =   1470
      End
   End
End
Attribute VB_Name = "frmEMSS237p"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False



Option Explicit

Private Const TITLE_NAME As String = "พิมพ์กลุ่มค่าเช่า"
Private Const MODULE_NAME As String = "frmEMSS237p"
Private mLock As clsLockUI

Private mSelectPrint As Boolean
Private mMP As Long
Private mFromEQ As String
Private mToEQ As String
Private mGROUP_CODE As String
Private mFROM_NAME As String

Public Property Get FromEQ() As String
   FromEQ = mFromEQ
End Property
Public Property Get ToEQ() As String
   ToEQ = mToEQ
End Property
Public Property Get GROUP_CODE() As String
   GROUP_CODE = mGROUP_CODE
End Property

Public Property Let FROM_NAME(pData As String)
   mFROM_NAME = pData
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
   mGROUP_CODE = Trim$(txtGROUP_CODE.Text)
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

Private Sub Form_Load()
On Error GoTo ErrHandle

   mMP = Screen.MousePointer

   Set mLock = New clsLockUI
   Call mLock.init(Me)

   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call InitForm_Style(Me)
   Call CenterForm(Me)
   Screen.MousePointer = vbDefault
   If mFROM_NAME = "EMSS237" Then
      lblGROUP_CODE.Caption = "รหัสกลุ่มเครื่องจักรกล"
   ElseIf mFROM_NAME = "EMSS212" Then
      lblGROUP_CODE.Caption = "รหัสกลุ่มประเภท"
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


Private Function ValidateData()
On Error GoTo ErrHandle

   ValidateData = False
   
   If ((Trim$(txtFromEQ.Text) = "") And (Trim$(txtGROUP_CODE.Text) = "")) Then
      Call GetResMsg(0, GetMsg(Require_Condition), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtFromEQ.Enabled Then txtFromEQ.SetFocus
      GoTo BEFORE_EXIT
   End If
   If (Trim$(txtFromEQ.Text) <> "") Then
      If Not IsNumeric(txtFromEQ.Text) Or Len(Trim$(txtFromEQ.Text)) < 2 Then
         Call GetResMsg(0, GetMsg(Invalid_Data), lblFromEQ.Caption & "โปรดระบุเป็นตัวเลข 2 ตำแหน่ง", vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI: If txtFromEQ.Enabled Then txtFromEQ.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   If (Trim$(txtGROUP_CODE.Text) <> "") Then
      If Not IsNumeric(txtGROUP_CODE.Text) Or Len(Trim$(txtGROUP_CODE.Text)) < 2 Then
         Call GetResMsg(0, GetMsg(Invalid_Data), lblGROUP_CODE.Caption & "โปรดระบุเป็นตัวเลข 2 ตำแหน่ง", vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI: If txtGROUP_CODE.Enabled Then txtGROUP_CODE.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   If (Trim$(txtToEQ.Text) <> "") Then
      If Not IsNumeric(txtToEQ.Text) Or Len(Trim$(txtToEQ.Text)) < 2 Then
         Call GetResMsg(0, GetMsg(Invalid_Data), lblToEQ.Caption & "โปรดระบุเป็นตัวเลข 2 ตำแหน่ง", vbExclamation, MSG_TITLE_EXCLAMATION)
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
Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Screen.MousePointer = mMP
   Set frmEMSS237p = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Label1_Click()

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




