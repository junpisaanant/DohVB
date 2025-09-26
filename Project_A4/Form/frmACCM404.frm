VERSION 5.00
Begin VB.Form frmACCM404 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7410
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   12540
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7410
   ScaleWidth      =   12540
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6525
      Left            =   0
      TabIndex        =   7
      Top             =   0
      Width           =   11610
      Begin VB.CommandButton cmdMenu 
         Caption         =   "ยืนยันปรับปรุงสินทรัพย์ กลุ่มครุภัณฑ์สำรวจ"
         Height          =   495
         Index           =   5
         Left            =   3195
         TabIndex        =   1
         Top             =   1910
         Width           =   5100
      End
      Begin VB.CommandButton cmdMenu 
         Caption         =   "ยืนยันปรับปรุงสินทรัพย์ กลุ่มเครื่องใช้สำนักงาน"
         Height          =   495
         Index           =   0
         Left            =   3195
         TabIndex        =   0
         Top             =   1320
         Width           =   5100
      End
      Begin VB.CommandButton cmdMenu 
         Caption         =   "ยืนยันปรับปรุงสินทรัพย์ กลุ่มอาคารสถานที่"
         Height          =   495
         Index           =   1
         Left            =   3195
         TabIndex        =   2
         Top             =   2490
         Width           =   5100
      End
      Begin VB.CommandButton cmdMenu 
         Caption         =   "ยืนยันปรับปรุงสินทรัพย์ กลุ่มเครื่องจักรกล"
         Height          =   495
         Index           =   3
         Left            =   3195
         TabIndex        =   4
         Top             =   3645
         Width           =   5100
      End
      Begin VB.CommandButton cmdMenu 
         Caption         =   "ยืนยันปรับปรุงสินทรัพย์ กลุ่มเครื่องจักรกล กรณีการซ่อมปรับปรุงสภาพ"
         Height          =   495
         Index           =   4
         Left            =   3195
         TabIndex        =   5
         Top             =   4230
         Width           =   5100
      End
      Begin VB.CommandButton cmdMenu 
         Caption         =   "ยืนยันปรับปรุงสินทรัพย์ กลุ่มอาคารสถานที่ กรณีต่อเติมอาคาร"
         Height          =   495
         Index           =   2
         Left            =   3195
         TabIndex        =   3
         Top             =   3075
         Width           =   5100
      End
   End
   Begin VB.CommandButton cmdEnd 
      Caption         =   "กลับเมนูก่อนหน้า"
      Height          =   495
      Left            =   9780
      TabIndex        =   6
      Top             =   6555
      Width           =   1815
   End
End
Attribute VB_Name = "frmACCM404"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCM405"
Private Const SCREEN_ID = "ACCM405"
Private Const TITLE_NAME = "เมนูยืนยันปรับปรุงสินทรัพย์"

Private SCREEN_NO As String

Private Enum eMnu
   mnu_0 = 0
   mnu_1
   mnu_2
   mnu_3
   mnu_4
   mnu_5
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
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Select Case Index
   Case 0
      Call Openform_Child(frmACCS412, frmMain.hwnd, True)
   Case 1
      Call Openform_Child(frmACCS413, frmMain.hwnd, True)
   Case 2
      Call Openform_Child(frmACCS414, frmMain.hwnd, True)
   Case 3
      Call Openform_Child(frmACCS415, frmMain.hwnd, True)
   Case 4
      Call Openform_Child(frmACCS416, frmMain.hwnd, True)
   Case 5
      Call Openform_Child(frmACCS442, frmMain.hwnd, True)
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
   If Not mLock.lockUI Then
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
   If Not mLock.lockUI Then
      Exit Sub
   End If

   SCREEN_NO = "ACCM404"
   Me.tag = SCREEN_NO
   
   cmdMenu(eMnu.mnu_0).tag = "ACCS412"
   cmdMenu(eMnu.mnu_1).tag = "ACCS413"
   cmdMenu(eMnu.mnu_2).tag = "ACCS414"
   cmdMenu(eMnu.mnu_3).tag = "ACCS415"
   cmdMenu(eMnu.mnu_4).tag = "ACCS416"
   cmdMenu(eMnu.mnu_5).tag = "ACCS442"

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
   Set frmACCM402 = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub



