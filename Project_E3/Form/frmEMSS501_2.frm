VERSION 5.00
Begin VB.Form frmEMSS501_2 
   BackColor       =   &H00FFFFFF&
   Caption         =   "เลือกเงื่อนไข"
   ClientHeight    =   1680
   ClientLeft      =   5115
   ClientTop       =   4065
   ClientWidth     =   3750
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   1680
   ScaleWidth      =   3750
   Begin VB.Frame fra1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เลือกเงื่อนไข"
      Height          =   1545
      Left            =   60
      TabIndex        =   0
      Top             =   60
      Width           =   3645
      Begin VB.OptionButton Opt 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ทั้งหมด"
         Height          =   375
         Index           =   1
         Left            =   780
         TabIndex        =   3
         Top             =   690
         Width           =   1635
      End
      Begin VB.OptionButton Opt 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เพิ่มระหว่างปี"
         Height          =   375
         Index           =   0
         Left            =   780
         TabIndex        =   2
         Top             =   300
         Value           =   -1  'True
         Width           =   1695
      End
      Begin VB.CommandButton cmdOk 
         Caption         =   "ตกลง"
         Height          =   390
         Left            =   2460
         TabIndex        =   1
         Top             =   1050
         Width           =   1065
      End
   End
End
Attribute VB_Name = "frmEMSS501_2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private mLock As clsLockUI
Private Const MODULE_NAME As String = "frmEMSS501_2"
Private Const TITLE_NAME = "เลือกเงื่อนไข"
Private Const SCREEN_ID = "EMSS501_2"

Private mOptionFlagAll As Boolean

Public Property Get gOptionAll() As Boolean
   gOptionAll = mOptionFlagAll
End Property

Private Sub cmdOk_Click()
On Error GoTo ErrHandle

   If Opt(0).value = True Then mOptionFlagAll = False Else mOptionFlagAll = True
   Unload Me
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdOk_Click")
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

Me.Caption = TITLE_NAME & space(1) & "[" & SCREEN_ID & "]"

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
  Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If

Call InitForm_Style(Me, True, True)
Call CenterForm(Me)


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

If Not mLock Is Nothing Then Set mLock = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
