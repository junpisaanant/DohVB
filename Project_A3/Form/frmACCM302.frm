VERSION 5.00
Begin VB.Form frmACCM302 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7275
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11790
   LinkTopic       =   "Form1"
   ScaleHeight     =   7275
   ScaleWidth      =   11790
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton cmdEnd 
      Caption         =   "กลับเมนูก่อนหน้า"
      Height          =   495
      Left            =   9840
      TabIndex        =   6
      Top             =   6600
      Width           =   1815
   End
   Begin VB.Frame fraMain 
      BackColor       =   &H00FFFFFF&
      Height          =   6300
      Left            =   0
      TabIndex        =   7
      Top             =   60
      Width           =   11655
      Begin VB.CommandButton cmdAuditLog 
         BackColor       =   &H00C0C0C0&
         Caption         =   "สืบค้นประวัติการใช้งานระบบ"
         Height          =   495
         Left            =   3690
         TabIndex        =   5
         Top             =   3720
         Width           =   4455
      End
      Begin VB.CommandButton cmdMenu 
         Caption         =   "สืบค้นข้อมูลในทะเบียนคุมบัญชีย่อยลูกหนี้เงินรองจ่าย"
         Height          =   495
         Index           =   4
         Left            =   3690
         TabIndex        =   4
         Top             =   3120
         Width           =   4455
      End
      Begin VB.CommandButton cmdMenu 
         Caption         =   "ติดตามการขอเบิกเงิน"
         Height          =   495
         Index           =   3
         Left            =   3690
         TabIndex        =   3
         Top             =   2490
         Width           =   4455
      End
      Begin VB.CommandButton cmdMenu 
         Caption         =   "สืบค้นข้อมูลในทะเบียนคุมเช็ค"
         Height          =   495
         Index           =   2
         Left            =   3705
         TabIndex        =   2
         Top             =   1890
         Width           =   4440
      End
      Begin VB.CommandButton cmdMenu 
         Caption         =   "สืบค้นข้อมูลรายการรับเช็ค"
         Height          =   495
         Index           =   1
         Left            =   3705
         TabIndex        =   1
         Top             =   1260
         Width           =   4440
      End
      Begin VB.CommandButton cmdMenu 
         Caption         =   "สืบค้นข้อมูลขอเบิกเงิน"
         Height          =   495
         Index           =   0
         Left            =   3690
         TabIndex        =   0
         Top             =   660
         Width           =   4440
      End
   End
End
Attribute VB_Name = "frmACCM302"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCM302"
Private Const SCREEN_ID = "ACCM302"
Private Const TITLE_NAME = "เมนูสืบค้น"

Private SCREEN_NO As String

Private Enum eMnu
   mnu_0_aaa = 0
   mnu_1_bbb
   mnu_2_ccc
   mnu_3_ddd
   mnu_4_ddd
   mnu_5_ddd
   mnu_6_ddd
End Enum

Private Sub cmdAuditLog_Click()
On Error GoTo ErrHandle
   
   Call Openform_Child(frmAuditLog, frmMain.hwnd, True)
   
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
    Case 0
         Call Openform_Child(frmACCS361, frmMain.hwnd, True)
    Case 1
         Call Openform_Child(frmACCS362, frmMain.hwnd, True)
    Case 2
         Call Openform_Child(frmACCS363, frmMain.hwnd, True)
    Case 3
         Call Openform_Child(frmACCS364, frmMain.hwnd, True)
    Case 4
         Call Openform_Child(frmACCS365, frmMain.hwnd, True)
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
   Call mLock.Init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If

   SCREEN_NO = "ACCM302"
   Me.tag = SCREEN_NO
   
   fraMain.Left = 60
   fraMain.Top = 350
   fraMain.Width = 11600
   fraMain.Height = 6150

   Call InitForm_Style(Me, True, True)
   fraMain.BackColor = COLOR_TAB_PANEL
   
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
   Set frmACCM302 = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub

