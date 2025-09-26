VERSION 5.00
Begin VB.Form frmEMSM30 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   6900
   ClientLeft      =   1770
   ClientTop       =   2145
   ClientWidth     =   11565
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6900
   ScaleWidth      =   11565
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton cmdEMSS363 
      Caption         =   "ใบสั่งจ่ายน้ำมัน (จากคลังพัสดุ)"
      Height          =   500
      Left            =   3870
      TabIndex        =   9
      Top             =   4080
      Width           =   3855
   End
   Begin VB.CommandButton cmdEMSS423 
      Caption         =   "บันทึกงานซ่อม หรือ บริการส่วนเอกชน"
      Height          =   500
      Left            =   3855
      TabIndex        =   4
      Top             =   2865
      Width           =   3855
   End
   Begin VB.CommandButton cmdEMSS351 
      Caption         =   "การรับ-จ่ายน้ำมันหล่อลื่น"
      Height          =   500
      Left            =   3855
      TabIndex        =   6
      Top             =   4665
      Width           =   3855
   End
   Begin VB.CommandButton cmdEMSS354 
      Caption         =   "จัดพิมพ์บัตรบริการ"
      Height          =   500
      Left            =   3855
      TabIndex        =   7
      Top             =   5265
      Width           =   3855
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "กลับเมนูหลัก"
      Height          =   500
      Left            =   3855
      TabIndex        =   8
      Top             =   5865
      Width           =   3855
   End
   Begin VB.CommandButton cmdEMSS322 
      Caption         =   "                       ตรวจสอบเครื่องจักรกล                          ที่ใกล้ครบกำหนดบริการหล่อลื่น"
      Height          =   500
      Left            =   3855
      TabIndex        =   1
      Top             =   1065
      Width           =   3855
   End
   Begin VB.CommandButton cmdEMSS333 
      Caption         =   "ใบเบิก-จ่ายอะไหล่"
      Height          =   500
      Left            =   3855
      TabIndex        =   5
      Top             =   3465
      Width           =   3855
   End
   Begin VB.CommandButton cmdEMSS332 
      Caption         =   "ตารางการบำรุงรักษาและบริการหล่อลื่น"
      Height          =   500
      Left            =   3855
      TabIndex        =   3
      Top             =   2265
      Width           =   3855
   End
   Begin VB.CommandButton cmdEMSS331 
      Caption         =   "ใบสั่งการบริการหล่อลื่น"
      Height          =   500
      Left            =   3855
      TabIndex        =   2
      Top             =   1665
      Width           =   3855
   End
   Begin VB.CommandButton cmdEMSS321 
      Caption         =   "จัดทำแผนบริการหล่อลื่น"
      Height          =   500
      Left            =   3855
      TabIndex        =   0
      Top             =   465
      Width           =   3855
   End
End
Attribute VB_Name = "frmEMSM30"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mScreenNo As String
Private Const MODULE_NAME = "frmEMSM30"
Private mLock As New clsLockUI
Private Const TITLE_NAME = "ระบบการบำรุงรักษาและบริการหล่อลื่น"

Private Sub cmdEMSS363_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim frm As frmEMSS363
   Set frm = New frmEMSS363
   
   frm.SetCreaterFlag = "L"
   Call Openform_Child(frm, , True)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEMSS363_Click")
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
   
   Dim frm As frmEMSS423
   Set frm = New frmEMSS423
   
   frm.SetScreenMode = "L"   'หล่อลื่น
   Call Openform_Child(frm, , True)
   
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

Private Sub cmdEMSS321_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call Openform_Child(frmEMSS321, frmMain.hwnd, True)
   If frmEMSS321.cmdSearch.Visible And frmEMSS321.cmdSearch.enabled Then
      frmEMSS321.cmdSearch.SetFocus
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEMSS321_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEMSS322_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call Openform_Child(frmEMSS322, , True)
   If frmEMSS322.mskOrgCode.Visible And frmEMSS322.mskOrgCode.enabled Then
      frmEMSS322.mskOrgCode.SetFocus
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEMSS322_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEMSS331_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   frmEMSS331.Mode = Initial
   Call Openform_Child(frmEMSS331, , True)
   If frmEMSS331.txtP608.Visible And frmEMSS331.txtP608.enabled Then
      frmEMSS331.txtP608.SetFocus
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEMSS331_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEMSS332_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call Openform_Child(frmEMSS332, , True)
   If frmEMSS332.cmdSearch.Visible And frmEMSS332.cmdSearch.enabled Then
      frmEMSS332.cmdSearch.SetFocus
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEMSS332_Click")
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

   frmEMSS333.SetSystemCode = "E3"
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

Private Sub cmdEMSS351_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call Openform_Child(frmEMSS351, , True)
   If frmEMSS351.grdData.Visible And frmEMSS351.grdData.enabled Then
      frmEMSS351.grdData.SetFocus
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEMSS351_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEMSS354_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call Openform_Child(frmEMSS354, , True)
   If frmEMSS354.mskMachineCode.Visible And frmEMSS354.mskMachineCode.enabled Then
      frmEMSS354.mskMachineCode.SetFocus
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEMSS354_Click")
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
   
   gFlagForJob = FLAG_FOR_JOB_LUBRICATE_FLAG
   
   mScreenNo = SCREENNO(MODULE_NAME) & "-" & gCurrBudgetEquipType
   Me.tag = mScreenNo
   
   cmdEMSS321.tag = "EMSS321" & "-" & gCurrBudgetEquipType
   cmdEMSS322.tag = "EMSS322" & "-" & gCurrBudgetEquipType
   cmdEMSS423.tag = "EMSS323" & "-" & gCurrBudgetEquipType
   cmdEMSS331.tag = "EMSS331" & "-" & gCurrBudgetEquipType
   cmdEMSS332.tag = "EMSS332" & "-" & gCurrBudgetEquipType
   cmdEMSS333.tag = "EMSS333" & "-" & gCurrBudgetEquipType
   cmdEMSS351.tag = "EMSS351" & "-" & gCurrBudgetEquipType
   cmdEMSS354.tag = "EMSS354" & "-" & gCurrBudgetEquipType
   cmdEMSS363.tag = "EMSS363" & "-" & gCurrBudgetEquipType
   Call InitForm_Style(Me)
   
   cmdEMSS321.enabled = cBoolTag(cmdEMSS321.tag)
   cmdEMSS322.enabled = cBoolTag(cmdEMSS322.tag)
   cmdEMSS423.enabled = cBoolTag(cmdEMSS423.tag)
   cmdEMSS331.enabled = cBoolTag(cmdEMSS331.tag)
   cmdEMSS332.enabled = cBoolTag(cmdEMSS332.tag)
   cmdEMSS333.enabled = cBoolTag(cmdEMSS333.tag)
   cmdEMSS351.enabled = cBoolTag(cmdEMSS351.tag)
   cmdEMSS354.enabled = cBoolTag(cmdEMSS354.tag)
   cmdEMSS363.enabled = cBoolTag(cmdEMSS363.tag)
   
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
   Set frmEMSM30 = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
