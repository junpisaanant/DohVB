VERSION 5.00
Begin VB.Form frmACCS224c 
   BackColor       =   &H00FFFFFF&
   Caption         =   "เหตุผลการยกเลิกใบเสร็จรับเงิน"
   ClientHeight    =   1230
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   8145
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   1230
   ScaleWidth      =   8145
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   1215
      Left            =   30
      TabIndex        =   0
      Top             =   0
      Width           =   8085
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ยกเลิก"
         Height          =   375
         Left            =   6660
         TabIndex        =   4
         Top             =   660
         Width           =   1300
      End
      Begin VB.CommandButton cmdExit 
         Caption         =   "ปิด"
         Height          =   375
         Left            =   6660
         TabIndex        =   5
         Top             =   660
         Width           =   1300
      End
      Begin VB.CommandButton cmdSave 
         Caption         =   "ตกลง"
         Height          =   375
         Left            =   6660
         TabIndex        =   3
         Top             =   180
         Width           =   1300
      End
      Begin EMS.SmartTextBox txtReason 
         Height          =   945
         Left            =   1410
         TabIndex        =   2
         Top             =   150
         Width           =   5145
         _ExtentX        =   9075
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxLength       =   0
         MultiLine       =   -1  'True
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
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "เหตุผลการยกเลิก"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   120
         TabIndex        =   1
         Top             =   150
         Width           =   1215
      End
   End
End
Attribute VB_Name = "frmACCS224c"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As ClsLockUI
Private Const MODULE_NAME As String = "frmACCS224c"
Private Const SCREEN_ID As String = "ACCS224c"
Private Const TITLE_NAME As String = "เหตุผลการยกเลิกใบเสร็จรับเงิน"

Private mCancel As Boolean
Private mReason As String
Private mStatus As String

Public Property Let pSTATUS(val As String)
   mStatus = val
End Property

Public Property Let pREASON(val As String)
   mReason = val
End Property

Public Property Get Cancel() As Boolean
Cancel = mCancel
End Property

Public Property Get CancelReason() As String
   CancelReason = mReason
End Property

Private Sub cmdCancel_Click()
   Me.Hide
End Sub

Private Sub cmdExit_Click()
   Me.Hide
End Sub

Private Sub cmdSave_Click()
On Error GoTo ErrHandle
   Call SelectData
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdSave_Click")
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

   Call InitForm_Style(Me)
   Me.Caption = TITLE_NAME & " [" & SCREEN_ID & "]"
   mCancel = True
   Call LoadData
   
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

Private Function LoadData() As Boolean
On Error GoTo ErrHandle
    
   If mStatus = "Y" Then
      txtReason.Locked = False
      cmdSave.Visible = True
      cmdCancel.Visible = True
      cmdExit.Visible = False
   Else
      txtReason.Locked = True
      txtReason.Text = mReason
      cmdSave.Visible = False
      cmdCancel.Visible = False
      cmdExit.Visible = True
   End If
      
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub SelectData()
On Error GoTo ErrHandle
   If Not AccValidate_Lengh(txtReason.Text, "เหตุผลการยกเลิก", 1, 250, True) Then
      mLock.UnlockUI
      txtReason.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   mCancel = False
   
   mReason = txtReason.Text
   Me.Hide
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectData")
   err.Raise gErrhandler.LastErrNo, "SelectData", gErrhandler.LastErrMsg
End Sub


