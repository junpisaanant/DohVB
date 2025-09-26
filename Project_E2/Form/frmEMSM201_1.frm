VERSION 5.00
Begin VB.Form frmEMSM201_1 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7875
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   12525
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   10869.44
   ScaleMode       =   0  'User
   ScaleWidth      =   12525
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdExit 
      Caption         =   "กลับสู่เมนูก่อนหน้า"
      Height          =   500
      Left            =   9840
      TabIndex        =   5
      Top             =   6614
      Width           =   1815
   End
   Begin VB.Frame fraMain 
      BackColor       =   &H00E8EFE0&
      Height          =   6253
      Index           =   0
      Left            =   60
      TabIndex        =   6
      Top             =   348
      Width           =   11600
      Begin VB.CommandButton cmdMenu 
         Caption         =   "บัญชีอัตราค่าเช่าสำหรับชุดเครื่องจักรประจำหมวดการทาง   แบบเหมาจ่ายรายปี"
         Height          =   495
         Index           =   4
         Left            =   4102
         TabIndex        =   4
         Top             =   3330
         Width           =   4440
      End
      Begin VB.CommandButton cmdMenu 
         Caption         =   "บัญชีอัตราค่าเช่า ตามกลุ่มเครื่องจักรกล ยี่ห้อ รุ่น และ ปีที่ผลิต"
         Height          =   495
         Index           =   2
         Left            =   4102
         TabIndex        =   2
         Top             =   2110
         Width           =   4440
      End
      Begin VB.CommandButton cmdMenu 
         Caption         =   "บัญชีอัตราค่าเช่า ตามกลุ่มและยี่ห้อเครื่องจักรกล"
         Height          =   495
         Index           =   1
         Left            =   4102
         TabIndex        =   1
         Top             =   1505
         Width           =   4440
      End
      Begin VB.CommandButton cmdMenu 
         Caption         =   "บัญชีอัตราค่าเช่า ตามหมายเลขเครื่องจักรกล"
         Height          =   495
         Index           =   3
         Left            =   4102
         TabIndex        =   3
         Top             =   2715
         Width           =   4440
      End
      Begin VB.CommandButton cmdMenu 
         Caption         =   "บัญชีอัตราค่าเช่า ตามกลุ่มเครื่องจักรกล"
         Height          =   495
         Index           =   0
         Left            =   4102
         TabIndex        =   0
         Top             =   900
         Width           =   4440
      End
   End
End
Attribute VB_Name = "frmEMSM201_1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmEMSM201_1"
Private Const SCREEN_ID = "EMSM201_1"
Private Const TITLE_NAME = "บัญชีอัตราค่าเช่า"
Private mLock As clsLockUI

Private SCREEN_NO As String


 
Private Sub cmdExit_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Unload Me

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'Private Sub Form_Load()
'   On Error GoTo ErrHandle
'   Set mLock = New clsLockUI
'   Call mLock.init(Me)
'   If Not mLock.LockUI Then
'      Exit Sub
'   End If
'
'   Call InitForm_Style(Me, True, True)
'   Call mLock.UnlockUI
'
'BEFORE_EXIT:
'   If Not mLock Is Nothing Then mLock.UnlockUI
'   Exit Sub
'ErrHandle:
'   If Not mLock Is Nothing Then mLock.UnlockUI
'   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
'   MsgBox gErrhandler.LastErrMsg
'   If Not gErrhandler.WriteErrorStackTrace() Then
'      MsgBox gErrhandler.ErrorStack
'   End If
'End Sub



Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   SCREEN_NO = SCREEN_ID
   Me.tag = SCREEN_NO
   
   cmdMenu(0).tag = "EMSS232"
   cmdMenu(1).tag = "EMSS253"
   cmdMenu(2).tag = "EMSS256"
   cmdMenu(3).tag = "EMSS259"
   cmdMenu(4).tag = "EMSS212"

   Call InitForm_Style(Me, True, True)
   'Frame1.BackColor = COLOR_TAB_PANEL
   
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

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
   Set mLock = Nothing
   Set frmEMSM201_1 = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdMenu_Click(index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Select Case index
      Case 0   'กำหนดบัญชีอัตราค่าเช่าเครื่องจักรกล ตามกลุ่มเครื่องจักรกล
         Call Openform_Child(frmEMSS232, frmMain.hwnd, True)
      Case 1   'กำหนดบัญชีอัตราค่าเช่าเครื่องจักรกล ตามกลุ่มเครื่องจักรกล และยี่ห้อ
       Call Openform_Child(frmEMSS253, frmMain.hwnd, True)
      Case 2   'กำหนดบัญชีอัตราค่าเช่าเครื่องจักรกล ตามกลุ่มเครื่องจักรกล ยี่ห้อ รุ่น ปี
        Call Openform_Child(frmEMSS256, frmMain.hwnd, True)
      Case 3   'บัญชีอัตราค่าเช่า ตามหมายเลขเครื่องจักร
         Call Openform_Child(frmEMSS259, frmMain.hwnd, True)
      Case 4   'บัญชีอัตราค่าเช่าสำหรับชุดเครื่องจักรประจำหมวดการทาง แบบเหมาจ่ายรายปี
         Call Openform_Child(frmEMSS212, frmMain.hwnd, True)
   End Select

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdMenu_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub



