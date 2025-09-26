VERSION 5.00
Begin VB.Form frmEMSM40 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   6900
   ClientLeft      =   150
   ClientTop       =   4650
   ClientWidth     =   11565
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6900
   ScaleWidth      =   11565
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton cmdEMSS476 
      Caption         =   "การส่ง Component เข้าคลังพัสดุ"
      Height          =   500
      Left            =   5835
      TabIndex        =   12
      Top             =   3180
      Width           =   3855
   End
   Begin VB.CommandButton cmdEMSS474 
      Caption         =   "การคืนอะไหล่"
      Height          =   500
      Left            =   5835
      TabIndex        =   11
      Top             =   2580
      Width           =   3855
   End
   Begin VB.CommandButton cmdEMSS472 
      Caption         =   "การคืนซากอะไหล่"
      Height          =   500
      Left            =   5835
      TabIndex        =   10
      Top             =   1980
      Width           =   3855
   End
   Begin VB.CommandButton cmdEMSS421 
      Caption         =   "ใบรายงานขอซ่อมเครื่องจักรกล/ยานพาหนะ/อุปกรณ์"
      Height          =   500
      Left            =   1740
      TabIndex        =   0
      Top             =   780
      Width           =   3855
   End
   Begin VB.CommandButton cmdEMSS422 
      Caption         =   "ใบสั่งงานและบันทึกการซ่อม"
      Height          =   500
      Left            =   1755
      TabIndex        =   1
      Top             =   1380
      Width           =   3855
   End
   Begin VB.CommandButton cmdEMSS423 
      Caption         =   "บันทึกงานซ่อม หรือ บริการส่วนเอกชน"
      Height          =   500
      Left            =   1755
      TabIndex        =   3
      Top             =   2580
      Width           =   3855
   End
   Begin VB.CommandButton cmdEMSS441 
      Caption         =   "รายงานความก้าวหน้าของการซ่อมเครื่องจักรกล/ยานพาหนะ/อุปกรณ์ ประจำวัน"
      Height          =   500
      Left            =   1755
      TabIndex        =   6
      Top             =   3780
      Width           =   3855
   End
   Begin VB.CommandButton cmdEMSS451 
      Caption         =   "การตรวจสภาพเครื่องจักรกล"
      Height          =   500
      Left            =   5835
      TabIndex        =   7
      Top             =   780
      Width           =   3855
   End
   Begin VB.CommandButton cmdEMSS431 
      Caption         =   "ตรวจสอบเครื่องจักรกลที่ใกล้ครบกำหนดซ่อมบำรุง"
      Height          =   500
      Left            =   1755
      TabIndex        =   4
      Top             =   3180
      Width           =   3855
   End
   Begin VB.CommandButton cmdEMSS333 
      Caption         =   "ใบเบิก-จ่ายอะไหล่"
      Height          =   500
      Left            =   1755
      TabIndex        =   2
      Top             =   1980
      Width           =   3855
   End
   Begin VB.CommandButton cmdEMSS471 
      Caption         =   "              กำหนดให้ศูนย์เครื่องจักรกลอื่น                 ซ่อมเครื่องจักรกลชั่วคราว"
      Height          =   500
      Left            =   5835
      TabIndex        =   8
      Top             =   1380
      Width           =   3855
   End
   Begin VB.CommandButton cmdEMSM36 
      Caption         =   "โอนย้ายเครื่องจักรกลเพื่อการซ่อม"
      Height          =   500
      Left            =   10440
      TabIndex        =   5
      Top             =   2580
      Visible         =   0   'False
      Width           =   3855
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "กลับเมนูหลัก"
      Height          =   500
      Left            =   3840
      TabIndex        =   9
      Top             =   4560
      Width           =   3855
   End
End
Attribute VB_Name = "frmEMSM40"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mScreenNo As String
Private Const MODULE_NAME = "frmEMSM40"
Private mLock As New clsLockUI
Private Const TITLE_NAME = "ระบบการซ่อมบำรุง"

Private Sub cmdEMSM36_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call Openform_Child(frmEMSM36, , True)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEMSM36_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEMSS333_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   frmEMSS333.SetSystemCode = "E4"
   Call Openform_Child(frmEMSS333, , True)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEMSS333_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEMSS421_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call Openform_Child(frmEMSS421, frmMain.hwnd, True)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEMSS421_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEMSS422_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call Openform_Child(frmEMSS422, frmMain.hwnd, True)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEMSS422_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEMSS423_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   frmEMSS423.SetScreenMode = "R"   'ซ่อมบำรุง
   Call Openform_Child(frmEMSS423, frmMain.hwnd, True)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEMSS423_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEMSS431_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call Openform_Child(frmEMSS431, , True)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEMSS431_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEMSS441_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call Openform_Child(frmEMSS441, , True)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEMSS441_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEMSS451_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call Openform_Child(frmEMSS451, , True)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEMSS451_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEMSS471_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call Openform_Child(frmEMSS471, , True)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEMSS471_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEMSS472_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call Openform_Child(frmEMSS472, , True)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEMSS472_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEMSS474_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call Openform_Child(frmEMSS474, , True)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEMSS474_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEMSS476_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call Openform_Child(frmEMSS476, , True)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEMSS476_Click")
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
   
   gFlagForJob = FLAG_FOR_JOB_REPAIR_FLAG
   
   mScreenNo = SCREENNO(MODULE_NAME) & "-" & gCurrBudgetEquipType
   Me.tag = mScreenNo
   
   cmdEMSS333.tag = "EMSS333" & "-" & gCurrBudgetEquipType 'e3
   cmdEMSS421.tag = "EMSS421" & "-" & gCurrBudgetEquipType
   cmdEMSS422.tag = "EMSS422" & "-" & gCurrBudgetEquipType
   cmdEMSS423.tag = "EMSS323" & "-" & gCurrBudgetEquipType 'e3
   cmdEMSS431.tag = "EMSS431" & "-" & gCurrBudgetEquipType
   cmdEMSS441.tag = "EMSS441" & "-" & gCurrBudgetEquipType
   cmdEMSS451.tag = "EMSS451" & "-" & gCurrBudgetEquipType
   cmdEMSS471.tag = "EMSS471" & "-" & gCurrBudgetEquipType
   cmdEMSS472.tag = "EMSS472" & "-" & gCurrBudgetEquipType
   cmdEMSS474.tag = "EMSS474" & "-" & gCurrBudgetEquipType
   cmdEMSS476.tag = "EMSS476" & "-" & gCurrBudgetEquipType
   
   Call InitForm_Style(Me)
   
   Me.BackColor = COLOR_TAB_PANEL
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set frmEMSM40 = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
