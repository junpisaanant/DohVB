VERSION 5.00
Begin VB.Form frmEMSS353a 
   BackColor       =   &H00FFFFFF&
   Caption         =   "เลือกหน่วยบริการหล่อลื่น/รถบริการหล่อลื่น"
   ClientHeight    =   1725
   ClientLeft      =   2745
   ClientTop       =   4560
   ClientWidth     =   5775
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   ScaleHeight     =   1725
   ScaleWidth      =   5775
   Begin VB.Frame fra1 
      BackColor       =   &H00FFFFFF&
      Height          =   1035
      Left            =   60
      TabIndex        =   0
      Top             =   240
      Width           =   5655
      Begin VB.OptionButton Option2 
         Caption         =   "รถบริการหล่อลื่น"
         Height          =   255
         Left            =   300
         TabIndex        =   5
         Top             =   600
         Width           =   1455
      End
      Begin VB.OptionButton Option1 
         Caption         =   "หน่วยบริการหล่อลื่น"
         Height          =   255
         Left            =   300
         TabIndex        =   4
         Top             =   240
         Width           =   1755
      End
      Begin VB.ComboBox cboMonth 
         Height          =   315
         ItemData        =   "frmEMSS353a.frx":0000
         Left            =   1800
         List            =   "frmEMSS353a.frx":000D
         Style           =   2  'Dropdown List
         TabIndex        =   1
         Top             =   540
         Width           =   2055
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ยกเลิก"
         Height          =   300
         Left            =   4320
         TabIndex        =   3
         Top             =   600
         Width           =   1100
      End
      Begin VB.CommandButton cmdSelect 
         Caption         =   "ตกลง"
         Height          =   300
         Left            =   4320
         TabIndex        =   2
         Top             =   240
         Width           =   1100
      End
   End
End
Attribute VB_Name = "frmEMSS353a"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const TITLE_NAME As String = "เลือกหน่วยบริการหล่อลื่น/รถบริการหล่อลื่น"
Private Const MODULE_NAME As String = "frmEMSS353a"
Private mLock As clsLockUI

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   
   Unload Me
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSelect_Click()
On Error GoTo ErrHandle

   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdSelect_Click")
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
   
   Call InitForm_Style(Me)

   Me.Caption = TITLE_NAME & " [" & SCREENNO(MODULE_NAME) & "]"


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
   Set frmEMSS353a = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
