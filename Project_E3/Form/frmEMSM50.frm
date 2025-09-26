VERSION 5.00
Begin VB.Form frmEMSM50 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   6900
   ClientLeft      =   1665
   ClientTop       =   2385
   ClientWidth     =   11565
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6900
   ScaleWidth      =   11565
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton cmdEMSS522 
      Caption         =   "ข้อมูลเครื่องจักรกลจากการซ่อมปรับปรุงสภาพ"
      Height          =   500
      Left            =   3855
      TabIndex        =   6
      Top             =   3840
      Width           =   3855
   End
   Begin VB.CommandButton cmdEMSS524 
      Caption         =   "แก้ไขการปรับปรุงสินทรัพย์"
      Height          =   500
      Left            =   3855
      TabIndex        =   5
      Top             =   4440
      Width           =   3855
   End
   Begin VB.CommandButton cmdEMSS501n 
      Caption         =   "เพิ่มเครื่องจักรกลขอซ่อมปรับปรุงสภาพระหว่างปี"
      Height          =   500
      Left            =   3855
      TabIndex        =   2
      Top             =   2640
      Width           =   3855
   End
   Begin VB.CommandButton cmdEMSS504 
      Caption         =   "ผลการซ่อมปรับปรุงสภาพ"
      Height          =   500
      Left            =   3855
      TabIndex        =   3
      Top             =   3240
      Width           =   3855
   End
   Begin VB.CommandButton cmdEMSS503 
      Caption         =   "อนุมัติเครื่องจักรกลซ่อมปรับปรุงสภาพ"
      Height          =   500
      Left            =   3855
      TabIndex        =   1
      Top             =   2040
      Width           =   3855
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "กลับเมนูหลัก"
      Height          =   500
      Left            =   3855
      TabIndex        =   4
      Top             =   5040
      Width           =   3855
   End
   Begin VB.CommandButton cmdEMSS501 
      Caption         =   "จัดทำแผนขอซ่อมปรับปรุงสภาพประจำปี"
      Height          =   500
      Left            =   3855
      TabIndex        =   0
      Top             =   1440
      Width           =   3855
   End
End
Attribute VB_Name = "frmEMSM50"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mScreenNo As String
Private Const MODULE_NAME = "frmEMSM50"
Private mLock As New clsLockUI
Private Const TITLE_NAME = "ระบบการซ่อมปรับปรุงสภาพ"

Private Sub cmdEMSS501_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   frmEMSS501.SetMode = True
   Call Openform_Child(frmEMSS501, , True)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEMSS501_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEMSS501n_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   frmEMSS501.SetMode = False
   Call Openform_Child(frmEMSS501, , True)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEMSS501n_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub



Private Sub cmdEMSS503_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call Openform_Child(frmEMSS503, , True)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEMSS503_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEMSS504_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call Openform_Child(frmEMSS504, , True)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEMSS504_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEMSS522_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call Openform_Child(frmEMSS522, , True)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEMSS522_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEMSS524_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call Openform_Child(frmEMSS524, , True)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEMSS524_Click")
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

Private Sub Form_Activate()
On Error GoTo ErrHandle

   frmMain.cStatusBar1.FormNo = mScreenNo
   frmMain.lblScreenName.Caption = TITLE_NAME

BEFORE_EXIT:
   Exit Sub
ErrHandle:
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
   
   mScreenNo = SCREENNO(MODULE_NAME) & "-" & gCurrBudgetEquipType
   Me.tag = mScreenNo
   
   cmdEMSS501.tag = "EMSS501" & "-" & gCurrBudgetEquipType
   cmdEMSS501n.tag = "EMSS502" & "-" & gCurrBudgetEquipType
   cmdEMSS503.tag = "EMSS503" & "-" & gCurrBudgetEquipType
   cmdEMSS504.tag = "EMSS504" & "-" & gCurrBudgetEquipType
   cmdEMSS522.tag = "EMSS522" & "-" & gCurrBudgetEquipType
   cmdEMSS524.tag = "EMSS524" & "-" & gCurrBudgetEquipType
   
   Call InitForm_Style(Me)
   
   Me.BackColor = COLOR_TAB_PANEL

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
   Set frmEMSM50 = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
