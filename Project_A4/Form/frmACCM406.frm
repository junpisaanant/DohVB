VERSION 5.00
Begin VB.Form frmACCM406 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7260
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   12390
   ForeColor       =   &H00000000&
   LinkTopic       =   "Form1"
   ScaleHeight     =   7260
   ScaleMode       =   0  'User
   ScaleWidth      =   12390
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdEnd 
      Caption         =   "กลับเมนูก่อนหน้า"
      Height          =   495
      Left            =   9810
      TabIndex        =   2
      Top             =   6570
      Width           =   1815
   End
   Begin VB.CommandButton cmdMenu 
      Caption         =   "สรุปบัญชีจำหน่ายสินทรัพย์"
      Height          =   495
      Index           =   1
      Left            =   3090
      TabIndex        =   1
      Top             =   2250
      Width           =   5250
   End
   Begin VB.CommandButton cmdMenu 
      Caption         =   "สรุปบัญชีวัสดุคงเหลือประจำปี(อะไหล่)"
      Height          =   495
      Index           =   0
      Left            =   3090
      TabIndex        =   0
      Top             =   1680
      Width           =   5250
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6465
      Left            =   0
      TabIndex        =   3
      Top             =   0
      Width           =   11610
   End
End
Attribute VB_Name = "frmACCM406"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCM406"
Private Const SCREEN_ID = "ACCM406"
Private Const TITLE_NAME = "เมนูสรุปบัญชีสินทรัพย์ประจำปี"

Private SCREEN_NO As String

Private Enum eMnu
   mnu_0 = 0
   mnu_1
   mnu_2
   mnu_3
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
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim frm418 As frmACCS418
   Set frm418 = New frmACCS418
   
   Select Case Index
   Case 0
      frm418.p_Screen_ID = "ACCS420"
      frm418.P_Service_Option = "1"
      frm418.p_Title_name = "สรุปบัญชีวัสดุคงเหลือประจำปี (อะไหล่)"
      Load frm418
      Call Openform_Child(frm418, frmMain.hWnd, True)
   Case 1
      frm418.p_Screen_ID = "ACCS421"
      frm418.P_Service_Option = "2"
      frm418.p_Title_name = "สรุปบัญชีจำหน่ายสินทรัพย์"
      Load frm418
      Call Openform_Child(frm418, frmMain.hWnd, True)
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

   SCREEN_NO = "ACCM406"
   Me.tag = SCREEN_NO
   
   cmdMenu(eMnu.mnu_0).tag = "ACCS420"
   cmdMenu(eMnu.mnu_1).tag = "ACCS421"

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
   Set frmACCM406 = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub



