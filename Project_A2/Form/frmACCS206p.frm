VERSION 5.00
Begin VB.Form frmACCS206p 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   1365
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   5385
   ClipControls    =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1365
   ScaleWidth      =   5385
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   915
      Left            =   3270
      TabIndex        =   5
      Top             =   -30
      Width           =   2085
      Begin VB.OptionButton Option4 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ตัวเลขอารบิก"
         Height          =   285
         Left            =   90
         TabIndex        =   7
         Top             =   150
         Width           =   1695
      End
      Begin VB.OptionButton Option3 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ตัวเลขไทย"
         Height          =   285
         Left            =   90
         TabIndex        =   6
         Top             =   555
         Width           =   1695
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   915
      Left            =   30
      TabIndex        =   2
      Top             =   -30
      Width           =   3225
      Begin VB.OptionButton Option2 
         BackColor       =   &H00FFFFFF&
         Caption         =   "แบบหนังสือราชการ (หนังสือตราครุฑ)"
         Height          =   285
         Left            =   90
         TabIndex        =   4
         Top             =   555
         Width           =   3030
      End
      Begin VB.OptionButton Option1 
         BackColor       =   &H00FFFFFF&
         Caption         =   "แบบบันทึกข้อความ"
         Height          =   285
         Left            =   90
         TabIndex        =   3
         Top             =   150
         Value           =   -1  'True
         Width           =   1950
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   3990
      TabIndex        =   1
      Top             =   960
      Width           =   1335
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "ตกลง"
      Height          =   375
      Left            =   30
      TabIndex        =   0
      Top             =   960
      Width           =   1335
   End
End
Attribute VB_Name = "frmACCS206p"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmACCS206p"
Private Const SCREEN_ID = "ACCS206p"
Private Const TITLE_NAME = "เลือกรูปแบบการพิมพ์ใบปะหน้าของเอกสาร"

Private mLock As ClsLockUI
Private bCancel As Boolean
Private bFormal As Boolean
Private bThaiNumber  As Boolean
Public Property Get pCancel() As Boolean
   pCancel = bCancel
End Property
Public Property Get pFormal() As Boolean
   pFormal = bFormal
End Property
Public Property Get pFontThai() As Boolean
   pFontThai = bThaiNumber
End Property

Private Sub DoExit()
On Error GoTo ErrHandle

   Me.Hide

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Sub cmdOK_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

  
  If Option1.value Then
      bFormal = False
   ElseIf Option2.value Then
      bFormal = True
   End If
   
  If Option4.value Then
      bThaiNumber = False
   ElseIf Option3.value Then
      bThaiNumber = True
   End If
   
   bCancel = False
   Me.Hide
   
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOK_Click")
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
   bCancel = True
   Call InitForm_Style(Me, True, True)
   Me.Caption = TITLE_NAME & "[" & SCREEN_ID & "]"
   
   Option1.value = True
   Option4.value = True
   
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
