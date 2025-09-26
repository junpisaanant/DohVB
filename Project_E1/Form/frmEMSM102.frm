VERSION 5.00
Begin VB.Form frmEMSM102 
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
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdEnd 
      Caption         =   "กลับเมนูก่อนหน้า"
      Height          =   495
      Left            =   9840
      TabIndex        =   18
      Top             =   6600
      Width           =   1815
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "ออกจากระบบ"
      Height          =   495
      Left            =   150
      TabIndex        =   17
      Top             =   5940
      Visible         =   0   'False
      Width           =   1935
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6300
      Left            =   60
      TabIndex        =   0
      Top             =   200
      Width           =   11655
      Begin VB.CommandButton cmdEngineReserve 
         Caption         =   "สืบค้นหมายเลขเครื่องยนต์สำรอง"
         Height          =   495
         Left            =   6210
         TabIndex        =   19
         Top             =   4620
         Width           =   3735
      End
      Begin VB.CommandButton cmdSrhRequest 
         Caption         =   "สืบค้นความต้องการตามกลุ่มเครื่องจักรกล"
         Height          =   495
         Left            =   6210
         TabIndex        =   16
         Top             =   3990
         Width           =   3735
      End
      Begin VB.CommandButton cmdGetCurrentYearFromEquipFrame 
         Caption         =   "สืบค้นอัตรากำลังเครื่องจักรกล"
         Height          =   495
         Left            =   6210
         TabIndex        =   15
         Top             =   3360
         Width           =   3735
      End
      Begin VB.CommandButton cmdSrhEquipConExpire 
         Caption         =   "สืบค้นสัญญาที่ใกล้หมดประกัน"
         Height          =   495
         Left            =   6210
         TabIndex        =   14
         Top             =   2730
         Width           =   3735
      End
      Begin VB.CommandButton cmdSrhEquipExpire 
         Caption         =   "สืบค้นเครื่องจักรกลที่ใกล้หมดประกัน"
         Height          =   495
         Left            =   6210
         TabIndex        =   13
         Top             =   2130
         Width           =   3735
      End
      Begin VB.CommandButton cmdSrhEquipOverhaul 
         Caption         =   "สืบค้นการซ่อมปรับปรุงสภาพเครื่องจักรกล"
         Height          =   495
         Left            =   6210
         TabIndex        =   12
         Top             =   1530
         Width           =   3735
      End
      Begin VB.CommandButton cmdSrhEquipAudit 
         Caption         =   "            สืบค้นการตรวจสอบครุภัณฑ์ประจำปี                  ของศูนย์เครื่องจักรกล"
         Height          =   495
         Left            =   6210
         TabIndex        =   11
         Top             =   870
         Width           =   3735
      End
      Begin VB.CommandButton cmdSrhEquipAuditDetail 
         Caption         =   "          สืบค้นการตรวจสอบครุภัณฑ์ประจำปี/        ตรวจสอบสภาพระหว่างปี"
         Height          =   495
         Left            =   6210
         TabIndex        =   10
         Top             =   270
         Width           =   3735
      End
      Begin VB.CommandButton cmdSrhEquipColumn 
         Caption         =   "สืบค้นเครื่องจักรกลตามคอลัมน์ที่ต้องการ"
         Height          =   495
         Left            =   2010
         TabIndex        =   9
         Top             =   5280
         Width           =   3735
      End
      Begin VB.CommandButton cmdTransferOwner 
         Caption         =   "สืบค้นการโอนย้ายสังกัดของเครื่องจักรกล"
         Height          =   495
         Left            =   2010
         TabIndex        =   8
         Top             =   4620
         Width           =   3735
      End
      Begin VB.CommandButton cmdEquipDetail 
         Caption         =   "สืบค้นรายละเอียดเครื่องจักรกล"
         Height          =   495
         Left            =   2010
         TabIndex        =   7
         Top             =   3990
         Width           =   3735
      End
      Begin VB.CommandButton cmdP126_Eng 
         Caption         =   "     สืบค้นเครื่องจักรที่บันทึก พ.1-26 เพื่อจำหน่าย          แต่ยังไม่ยืนยันการรับรอง"
         Height          =   495
         Left            =   2010
         TabIndex        =   6
         Top             =   3360
         Width           =   3735
      End
      Begin VB.CommandButton cmdRun_Eng 
         Caption         =   "สืบค้น Running Number"
         Height          =   495
         Left            =   2010
         TabIndex        =   5
         Top             =   2730
         Width           =   3735
      End
      Begin VB.CommandButton cmdEnd_Eng 
         Caption         =   "สืบค้นสรุปจำนวนและมูลค่าเครื่องจักรกล"
         Height          =   495
         Left            =   2010
         TabIndex        =   4
         Top             =   2130
         Width           =   3735
      End
      Begin VB.CommandButton cmdBrand_Eng 
         Caption         =   "สืบค้นราคาเครื่องจักรกลตามรหัสยี่ห้อ"
         Height          =   495
         Left            =   2010
         TabIndex        =   3
         Top             =   1530
         Width           =   3735
      End
      Begin VB.CommandButton cmdCost_Eng 
         Caption         =   "              สืบค้นราคาเครื่องจักรกลตามรหัส                  ศูนย์เครื่องจักรกล"
         Height          =   495
         Left            =   2010
         TabIndex        =   2
         Top             =   870
         Width           =   3735
      End
      Begin VB.CommandButton cmdData_Eng 
         Caption         =   "สืบค้นข้อมูลเครื่องจักรกล"
         Height          =   495
         Left            =   2010
         TabIndex        =   1
         Top             =   270
         Width           =   3735
      End
   End
End
Attribute VB_Name = "frmEMSM102"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSM102"
Private Const SCREEN_ID = "EMSM102"
Private Const TITLE_NAME = "เมนูสืบค้น"

Private SCREEN_NO As String

Private Sub cmdBrand_Eng_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call Openform_Child(frmEMSS123, frmMain.hwnd, True)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdBrand_Eng_Click")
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

Private Sub cmdCost_Eng_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call Openform_Child(frmEMSS121, frmMain.hwnd, True)
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCost_Eng_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdData_Eng_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call Openform_Child(frmEMSS120, frmMain.hwnd, True)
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

Private Sub cmdEngineReserve_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call Openform_Child(frmEMSS198, frmMain.hwnd, True)
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEngineReserve_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdGetCurrentYearFromEquipFrame_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call Openform_Child(frmEMSS188, frmMain.hwnd, True)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdTransferOwner_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSrhEquipConExpire_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call Openform_Child(frmEMSS182, frmMain.hwnd, True)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdTransferOwner_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSrhEquipExpire_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call Openform_Child(frmEMSS181, frmMain.hwnd, True)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdTransferOwner_Click")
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

Private Sub cmdEnd_Eng_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call Openform_Child(frmEMSS124, frmMain.hwnd, True)
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEnd_Eng_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEquipDetail_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call Openform_Child(frmEMSS150, frmMain.hwnd, True)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEquipDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdP126_Eng_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call Openform_Child(frmEMSS140, frmMain.hwnd, True)
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdRun_Eng_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdRun_Eng_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call Openform_Child(frmEMSS125, frmMain.hwnd, True)
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdRun_Eng_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSrhEquipAudit_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call Openform_Child(frmEMSS162, frmMain.hwnd, True)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdTransferOwner_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSrhEquipAuditDetail_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call Openform_Child(frmEMSS161, frmMain.hwnd, True)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdTransferOwner_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSrhEquipColumn_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call Openform_Child(frmEMSS159, frmMain.hwnd, True)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdTransferOwner_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSrhEquipOverhaul_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call Openform_Child(frmEMSS167, frmMain.hwnd, True)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdTransferOwner_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSrhRequest_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call Openform_Child(frmEMSS189, frmMain.hwnd, True)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdTransferOwner_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdTransferOwner_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call Openform_Child(frmEMSS158, frmMain.hwnd, True)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdTransferOwner_Click")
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

   SCREEN_NO = "EMSM102-" & gCurrBudgetEquipType
   Me.tag = SCREEN_NO
   cmdData_Eng.tag = "EMSS120-" & gCurrBudgetEquipType
   cmdCost_Eng.tag = "EMSS121-" & gCurrBudgetEquipType
   cmdBrand_Eng.tag = "EMSS123-" & gCurrBudgetEquipType
   cmdEnd_Eng.tag = "EMSS124-" & gCurrBudgetEquipType
   cmdRun_Eng.tag = "EMSS125-" & gCurrBudgetEquipType
   cmdP126_Eng.tag = "EMSS140-" & gCurrBudgetEquipType
   cmdEquipDetail.tag = "EMSS150-" & gCurrBudgetEquipType
   cmdTransferOwner.tag = "EMSS158-" & gCurrBudgetEquipType
   cmdSrhEquipColumn.tag = "EMSS159-" & gCurrBudgetEquipType
   cmdSrhEquipAuditDetail.tag = "EMSS161-" & gCurrBudgetEquipType
   cmdSrhEquipAudit.tag = "EMSS162-" & gCurrBudgetEquipType
   cmdSrhEquipOverhaul.tag = "EMSS167-" & gCurrBudgetEquipType
   cmdSrhEquipExpire.tag = "EMSS181-" & gCurrBudgetEquipType
   cmdSrhEquipConExpire.tag = "EMSS182-" & gCurrBudgetEquipType
   cmdGetCurrentYearFromEquipFrame.tag = "EMSS188-" & gCurrBudgetEquipType
   cmdSrhRequest.tag = "EMSS189-" & gCurrBudgetEquipType
   cmdEngineReserve.tag = "EMSS198-" & gCurrBudgetEquipType
   
   Call InitForm_Style(Me, True, True)
   Frame1.BackColor = COLOR_TAB_PANEL
   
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
   Set frmEMSM102 = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub
