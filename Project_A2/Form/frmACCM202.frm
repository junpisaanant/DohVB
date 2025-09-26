VERSION 5.00
Begin VB.Form frmACCM202 
   BackColor       =   &H00FFFFFF&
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
   Begin VB.CommandButton cmdEnd 
      Caption         =   "กลับเมนูก่อนหน้า"
      Height          =   495
      Left            =   9840
      TabIndex        =   11
      Top             =   6600
      Width           =   1815
   End
   Begin VB.Frame fraMain 
      BackColor       =   &H00FFFFFF&
      Height          =   6300
      Left            =   0
      TabIndex        =   0
      Top             =   60
      Width           =   11655
      Begin VB.CommandButton cmdMenu 
         Caption         =   "สืบค้นข้อมูลการปิดใบแจ้งหนี้ค่าเช่า"
         Height          =   495
         Index           =   8
         Left            =   3360
         TabIndex        =   9
         Top             =   4800
         Width           =   4830
      End
      Begin VB.CommandButton cmdMenu 
         Caption         =   "สืบค้นข้อมูลหนี้ค้างชำระและรายการชำระเกิน"
         Height          =   495
         Index           =   7
         Left            =   3360
         TabIndex        =   8
         Top             =   4230
         Width           =   4830
      End
      Begin VB.CommandButton cmdMenu 
         Caption         =   "สืบค้นข้อมูลการนำส่งเงิน"
         Height          =   495
         Index           =   6
         Left            =   3360
         TabIndex        =   7
         Top             =   3660
         Width           =   4830
      End
      Begin VB.CommandButton cmdMenu 
         Caption         =   "สืบค้นข้อมูลใบเสร็จรับเงิน"
         Height          =   495
         Index           =   5
         Left            =   3360
         TabIndex        =   6
         Top             =   3090
         Width           =   4830
      End
      Begin VB.CommandButton cmdMenu 
         Caption         =   "สืบค้นข้อมูลทะเบียนลูกหนี้ค่าเช่า"
         Height          =   495
         Index           =   4
         Left            =   3360
         TabIndex        =   5
         Top             =   2520
         Width           =   4830
      End
      Begin VB.CommandButton cmdMenu 
         Caption         =   "สืบค้นข้อมูลการแจ้งหนี้ค่าเช่า"
         Height          =   495
         Index           =   3
         Left            =   3360
         TabIndex        =   4
         Top             =   1950
         Width           =   4830
      End
      Begin VB.CommandButton cmdMenu 
         Caption         =   "สืบค้นข้อมูลทะเบียนสรุปการแจ้งหนี้และรับเงินค่าเช่าเครื่องจักรกล"
         Height          =   495
         Index           =   2
         Left            =   3360
         TabIndex        =   3
         Top             =   1380
         Width           =   4830
      End
      Begin VB.CommandButton cmdMenu 
         Caption         =   "สืบค้นข้อมูลทะเบียนคุมการแจ้งหนี้ค่าเช่าเครื่องจักรกล"
         Height          =   495
         Index           =   1
         Left            =   3360
         TabIndex        =   2
         Top             =   810
         Width           =   4830
      End
      Begin VB.CommandButton cmdAuditLog 
         BackColor       =   &H00C0C0C0&
         Caption         =   "สืบค้นประวัติการใช้งานระบบ"
         Height          =   495
         Left            =   3360
         TabIndex        =   10
         Top             =   5370
         Width           =   4830
      End
      Begin VB.CommandButton cmdMenu 
         Caption         =   "สืบค้นข้อมูลการใช้งานเครื่องจักรและสรุปรายละเอียดค่าเช่า"
         Height          =   495
         Index           =   0
         Left            =   3360
         TabIndex        =   1
         Top             =   240
         Width           =   4830
      End
   End
End
Attribute VB_Name = "frmACCM202"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As ClsLockUI
Private Const MODULE_NAME = "frmACCM202"
Private Const SCREEN_ID = "ACCM202"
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
         Call Openform_Child(frmACCS238, frmMain.hwnd, True)
      Case 1
         Call Openform_Child(frmACCS239, frmMain.hwnd, True)
      Case 2
         Call Openform_Child(frmACCS240, frmMain.hwnd, True)
      Case 3
         Call Openform_Child(frmACCS241, frmMain.hwnd, True)
      Case 4
         Call Openform_Child(frmACCS242, frmMain.hwnd, True)
      Case 5
         Call Openform_Child(frmACCS244, frmMain.hwnd, True)
      Case 6
         Call Openform_Child(frmACCS245, frmMain.hwnd, True)
      Case 7
         Call Openform_Child(frmACCS246, frmMain.hwnd, True)
      Case 8
         Call Openform_Child(frmACCS256, frmMain.hwnd, True)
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
   Set mLock = New ClsLockUI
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
   Set frmACCM202 = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub

