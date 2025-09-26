VERSION 5.00
Begin VB.Form frmACCM405 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7335
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   12225
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7335
   ScaleWidth      =   12225
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdMenu 
      Caption         =   "สรุปบัญชีค่าเสื่อมราคาสินทรัพย์ประจำเดือน กลุ่มครุภัณฑ์สำรวจ"
      Height          =   495
      Index           =   3
      Left            =   3090
      TabIndex        =   1
      Top             =   2250
      Width           =   5280
   End
   Begin VB.CommandButton cmdMenu 
      Caption         =   "สรุปบัญชีค่าเสื่อมราคาสินทรัพย์ประจำเดือน กลุ่มเครื่องใช้สำนักงาน"
      Height          =   495
      Index           =   0
      Left            =   3090
      TabIndex        =   0
      Top             =   1680
      Width           =   5250
   End
   Begin VB.CommandButton cmdMenu 
      Caption         =   "สรุปบัญชีค่าเสื่อมราคาสินทรัพย์ประจำเดือน กลุ่มอาคารสถานที่"
      Height          =   495
      Index           =   1
      Left            =   3090
      TabIndex        =   2
      Top             =   2835
      Width           =   5250
   End
   Begin VB.CommandButton cmdMenu 
      Caption         =   "สรุปบัญชีค่าเสื่อมราคาสินทรัพย์ประจำเดือน กลุ่มเครื่องจักรกล"
      Height          =   495
      Index           =   2
      Left            =   3060
      TabIndex        =   3
      Top             =   3420
      Width           =   5280
   End
   Begin VB.CommandButton cmdEnd 
      Caption         =   "กลับเมนูก่อนหน้า"
      Height          =   495
      Left            =   9810
      TabIndex        =   4
      Top             =   6570
      Width           =   1815
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6465
      Left            =   0
      TabIndex        =   5
      Top             =   0
      Width           =   11610
   End
End
Attribute VB_Name = "frmACCM405"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCM405"
Private Const SCREEN_ID = "ACCM405"
Private Const TITLE_NAME = "เมนูสรุปบัญชีค่าเสื่อมราคาสินทรัพย์ประจำเดือน"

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
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Dim frm417 As frmACCS417
   Set frm417 = New frmACCS417
   
   Select Case Index
   Case 0
      frm417.p_Screen_ID = "ACCS417"
      frm417.P_Service_Option = "2"
      frm417.p_Title_name = "สรุปบัญชีค่าเสื่อมราคาสินทรัพย์ประจำเดือน กลุ่มเครื่องใช้สำนักงาน"
      Load frm417
      Call Openform_Child(frm417, frmMain.hwnd, True)
   Case 1
      frm417.p_Screen_ID = "ACCS418"
      frm417.P_Service_Option = "3"
      frm417.p_Title_name = "สรุปบัญชีค่าเสื่อมราคาสินทรัพย์ประจำเดือน กลุ่มอาคารสถานที่"
      Load frm417
      Call Openform_Child(frm417, frmMain.hwnd, True)
   Case 2
      frm417.p_Screen_ID = "ACCS419"
      frm417.P_Service_Option = "1"
      frm417.p_Title_name = "สรุปบัญชีค่าเสื่อมราคาสินทรัพย์ประจำเดือน กลุ่มเครื่องจักรกล"
      Load frm417
      Call Openform_Child(frm417, frmMain.hwnd, True)
    Case 3
      frm417.p_Screen_ID = "ACCS444"
      frm417.P_Service_Option = "4"
      frm417.p_Title_name = "สรุปบัญชีค่าเสื่อมราคาสินทรัพย์ประจำเดือน กลุ่มครุภัณฑ์สำรวจ "
      Load frm417
      Call Openform_Child(frm417, frmMain.hwnd, True)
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

   SCREEN_NO = "ACCM405"
   Me.tag = SCREEN_NO
   
   cmdMenu(eMnu.mnu_0).tag = "ACCS417"
   cmdMenu(eMnu.mnu_1).tag = "ACCS418"
   cmdMenu(eMnu.mnu_2).tag = "ACCS419"
   cmdMenu(eMnu.mnu_3).tag = "ACCS444"
   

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
   Set frmACCM405 = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub




