VERSION 5.00
Begin VB.Form frmACCM407 
   BackColor       =   &H80000014&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7275
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11790
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7275
   ScaleWidth      =   11790
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdEnd 
      Caption         =   "กลับเมนูก่อนหน้า"
      Height          =   495
      Left            =   9840
      TabIndex        =   6
      Top             =   6600
      Width           =   1815
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6525
      Left            =   45
      TabIndex        =   7
      Top             =   45
      Width           =   11610
      Begin VB.CommandButton cmdMenu 
         Caption         =   "สืบค้นข้อมูลทะเบียนสินทรัพย์ กลุ่มครุภัณฑ์สำรวจ"
         Height          =   510
         Index           =   4
         Left            =   3240
         TabIndex        =   4
         Top             =   3600
         Width           =   4960
      End
      Begin VB.CommandButton cmdAuditLog 
         Caption         =   "สืบค้นประวัติการใช้งานระบบ"
         Height          =   510
         Left            =   3240
         TabIndex        =   5
         Top             =   4180
         Width           =   4960
      End
      Begin VB.CommandButton cmdMenu 
         Caption         =   "สืบค้นข้อมูลทะเบียนสินทรัพย์ กลุ่มอาคารสถานที่"
         Height          =   510
         Index           =   3
         Left            =   3240
         TabIndex        =   3
         Top             =   3030
         Width           =   4960
      End
      Begin VB.CommandButton cmdMenu 
         Caption         =   "สืบค้นข้อมูลทะเบียนสินทรัพย์ กลุ่มเครื่องใช้สำนักงาน"
         Height          =   510
         Index           =   2
         Left            =   3240
         TabIndex        =   2
         Top             =   2445
         Width           =   4960
      End
      Begin VB.CommandButton cmdMenu 
         Caption         =   "สืบค้นทะเบียนคุมการซื้อสินทรัพย์ กลุ่มวัสดุคงเหลือประจำปี (อะไหล่)"
         Height          =   495
         Index           =   1
         Left            =   3240
         TabIndex        =   1
         Top             =   1890
         Width           =   4960
      End
      Begin VB.CommandButton cmdMenu 
         Caption         =   "สืบค้นข้อมูลทะเบียนสินทรัพย์ กลุ่มเครื่องจักรกล"
         Height          =   495
         Index           =   0
         Left            =   3240
         TabIndex        =   0
         Top             =   1320
         Width           =   4960
      End
   End
End
Attribute VB_Name = "frmACCM407"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCM407s"
Private Const SCREEN_ID = "ACCM407"
Private Const TITLE_NAME = "เมนูสืบค้น"

Private SCREEN_NO As String

Private Enum eMnu
   mnu_0 = 0
   mnu_1
   mnu_2
   mnu_3
   mnu_4
End Enum

Private Sub cmdClose_Click()
On Error GoTo ErrHandle

   End
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdClose_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdAuditLog_Click()
On Error GoTo ErrHandle
   
   Call Openform_Child(frmAuditLog, frmMain.hWnd, True)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdAuditLog_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEnd_Click()
On Error GoTo ErrHandle

    Unload Me
    
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdEnd_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdMenu_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Select Case Index
   
   Case eMnu.mnu_0
      Call Openform_Child(frmACCS431, frmMain.hWnd, True)
   Case eMnu.mnu_1
      Call Openform_Child(frmACCS432, frmMain.hWnd, True)
   Case eMnu.mnu_2
      Call Openform_Child(frmACCS433, frmMain.hWnd, True)
   Case eMnu.mnu_3
      Call Openform_Child(frmACCS434, frmMain.hWnd, True)
   Case eMnu.mnu_4
      Call Openform_Child(frmACCS445, frmMain.hWnd, True)
   End Select
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdData_Eng_Click")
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

   frmMain.lblScreenName.Caption = TITLE_NAME
   frmMain.cStatusBar1.FormNo = SCREEN_ID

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

   SCREEN_NO = "ACCM407"
   Me.tag = SCREEN_NO
   
   cmdMenu(eMnu.mnu_0).tag = "ACCS431"
   cmdMenu(eMnu.mnu_1).tag = "ACCS432"
   cmdMenu(eMnu.mnu_2).tag = "ACCS433"
   cmdMenu(eMnu.mnu_3).tag = "ACCS434"
   cmdMenu(eMnu.mnu_4).tag = "ACCS445"

   Call InitForm_Style(Me, True, True)
   Frame1.BackColor = &HE8EFE0
   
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
   Set frmACCM407 = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub

