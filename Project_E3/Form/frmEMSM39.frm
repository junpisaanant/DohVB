VERSION 5.00
Begin VB.Form frmEMSM39 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   6900
   ClientLeft      =   960
   ClientTop       =   2355
   ClientWidth     =   11565
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6900
   ScaleWidth      =   11565
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton cmdEMSS390 
      Caption         =   "สืบค้นข้อมูลใบเบิกจ่ายอะไหล่และใบจ้างซ่อม"
      Height          =   500
      Left            =   6240
      TabIndex        =   16
      Top             =   4560
      Width           =   3855
   End
   Begin VB.CommandButton cmdEMSS387 
      Caption         =   "สืบค้นผลการซ่อมปรับปรุงสภาพ"
      Height          =   500
      Left            =   1470
      TabIndex        =   6
      Top             =   3960
      Width           =   3855
   End
   Begin VB.CommandButton cmdEMSS386 
      Caption         =   "สืบค้นรายงานความก้าวหน้าการซ่อม"
      Height          =   500
      Left            =   6240
      TabIndex        =   13
      Top             =   3390
      Width           =   3855
   End
   Begin VB.CommandButton cmdEMSS385 
      Caption         =   "สืบค้นใบเบิกที่ยังไม่ได้ปิดงานซ่อม"
      Height          =   500
      Left            =   6240
      TabIndex        =   12
      Top             =   2820
      Width           =   3855
   End
   Begin VB.CommandButton cmdEMSS384 
      Caption         =   "สืบค้นเครื่องจักรกลที่เข้าซ่อม"
      Height          =   500
      Left            =   6240
      TabIndex        =   11
      Top             =   2250
      Width           =   3855
   End
   Begin VB.CommandButton cmdEMSS381 
      Caption         =   "สืบค้นสถานะบริการหล่อลื่น"
      Height          =   500
      Left            =   6240
      TabIndex        =   8
      Top             =   540
      Width           =   3855
   End
   Begin VB.CommandButton cmdEMSS382 
      Caption         =   "สืบค้นน้ำมันคงเหลือในหน่วยบริการหล่อลื่น/รถบริการหล่อลื่น"
      Height          =   500
      Left            =   6240
      TabIndex        =   9
      Top             =   1110
      Width           =   3855
   End
   Begin VB.CommandButton cmdEMSS383 
      Caption         =   "สืบค้นมิเตอร์ปฏิบัติงานเครื่องจักรกล/ยานพาหนะ"
      Height          =   500
      Left            =   6240
      TabIndex        =   10
      Top             =   1680
      Width           =   3855
   End
   Begin VB.CommandButton cmdEMSS394 
      Caption         =   "สืบค้นสรุปค่าใช้จ่ายแยกตามรายการ"
      Height          =   500
      Left            =   1470
      TabIndex        =   2
      Top             =   1680
      Width           =   3855
   End
   Begin VB.CommandButton cmdEMSS395 
      Caption         =   "สืบค้นแผนขอซ่อมปรับปรุงสภาพ"
      Height          =   500
      Left            =   1470
      TabIndex        =   3
      Top             =   2250
      Width           =   3855
   End
   Begin VB.CommandButton cmdEMSS396 
      Caption         =   "สืบค้นแผนซ่อมปรับปรุงสภาพที่ได้รับการอนุมัติ"
      Height          =   500
      Left            =   1470
      TabIndex        =   4
      Top             =   2820
      Width           =   3855
   End
   Begin VB.CommandButton cmdEMSS397 
      Caption         =   "สืบค้นติดตามความคืบหน้าการซ่อมปรับปรุงสภาพ"
      Height          =   500
      Left            =   1470
      TabIndex        =   5
      Top             =   3390
      Width           =   3855
   End
   Begin VB.CommandButton cmdEMSS393 
      Caption         =   "สืบค้นประวัติการโอนย้ายเพื่อการซ่อม"
      Height          =   500
      Left            =   -90
      TabIndex        =   7
      Top             =   6330
      Visible         =   0   'False
      Width           =   3855
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "กลับเมนูหลัก"
      Height          =   500
      Left            =   3840
      TabIndex        =   15
      Top             =   5700
      Width           =   3855
   End
   Begin VB.CommandButton cmdEMSS392 
      Caption         =   "สืบค้นประวัติการซ่อม"
      Height          =   500
      Left            =   1470
      TabIndex        =   1
      Top             =   1110
      Width           =   3855
   End
   Begin VB.CommandButton cmdEMSS391 
      Caption         =   "สืบค้นรายงานสรุปเครื่องจักรกล"
      Height          =   500
      Left            =   1470
      TabIndex        =   0
      Top             =   540
      Width           =   3855
   End
   Begin VB.CommandButton cmdEMSS388 
      Caption         =   "สืบค้น Component เพื่อซ่อม"
      Height          =   500
      Left            =   6240
      TabIndex        =   14
      Top             =   3960
      Width           =   3855
   End
End
Attribute VB_Name = "frmEMSM39"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mScreenNo As String
Private Const MODULE_NAME = "frmEMSM39"
Private mLock As New clsLockUI
Private Const TITLE_NAME = "การสืบค้นข้อมูล"

Private Sub cmdEMSS381_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call Openform_Child(frmEMSS381, , True)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEMSS381_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEMSS382_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call Openform_Child(frmEMSS382, , True)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEMSS382_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEMSS383_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call Openform_Child(frmEMSS383, , True)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEMSS383_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEMSS384_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call Openform_Child(frmEMSS384, , True)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEMSS384_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEMSS385_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call Openform_Child(frmEMSS385, , True)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEMSS385_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEMSS386_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call Openform_Child(frmEMSS386, , True)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEMSS386_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEMSS387_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call Openform_Child(frmEMSS387, , True)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEMSS387_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEMSS388_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call Openform_Child(frmEMSS388, , True)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEMSS388_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEMSS390_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call Openform_Child(frmEMSS390, , True)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEMSS390_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEMSS391_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call Openform_Child(frmEMSS391, , True)
   frmEMSS391.cboModelType.SetFocus
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEMSS391_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEMSS392_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call Openform_Child(frmEMSS392, , True)
   frmEMSS392.mskMachineCode.SetFocus
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEMSS392_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEMSS393_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call Openform_Child(frmEMSS393, , True)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEMSS393_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEMSS394_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call Openform_Child(frmEMSS394, , True)
   frmEMSS394.cboFlagForJob.SetFocus
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEMSS394_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEMSS395_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call Openform_Child(frmEMSS395, , True)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEMSS395_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEMSS396_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call Openform_Child(frmEMSS396, , True)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEMSS396_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEMSS397_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call Openform_Child(frmEMSS397, , True)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEMSS397_Click")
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
   
   mScreenNo = SCREENNO(MODULE_NAME) & "-" & gCurrBudgetEquipType
   Me.tag = mScreenNo
   cmdEMSS391.tag = "EMSS391-" & gCurrBudgetEquipType
   cmdEMSS392.tag = "EMSS392-" & gCurrBudgetEquipType
   cmdEMSS394.tag = "EMSS394-" & gCurrBudgetEquipType
   cmdEMSS395.tag = "EMSS395-" & gCurrBudgetEquipType
   cmdEMSS396.tag = "EMSS396-" & gCurrBudgetEquipType
   cmdEMSS397.tag = "EMSS397-" & gCurrBudgetEquipType
   cmdEMSS381.tag = "EMSS381-" & gCurrBudgetEquipType
   cmdEMSS382.tag = "EMSS382-" & gCurrBudgetEquipType
   cmdEMSS383.tag = "EMSS383-" & gCurrBudgetEquipType
   cmdEMSS384.tag = "EMSS384-" & gCurrBudgetEquipType
   cmdEMSS385.tag = "EMSS385-" & gCurrBudgetEquipType
   cmdEMSS386.tag = "EMSS386-" & gCurrBudgetEquipType
   cmdEMSS387.tag = "EMSS387-" & gCurrBudgetEquipType
   cmdEMSS388.tag = "EMSS388-" & gCurrBudgetEquipType
   cmdEMSS390.tag = "EMSS390-" & gCurrBudgetEquipType
   
   Call InitForm_Style(Me)
   Me.BackColor = COLOR_TAB_PANEL
   
   If gCurrBudgetEquipType = gBudgetEquipType.Gov_Code Then
      cmdEMSS395.Enabled = False
      cmdEMSS396.Enabled = False
      cmdEMSS397.Enabled = False
   End If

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
   Set frmEMSM39 = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
