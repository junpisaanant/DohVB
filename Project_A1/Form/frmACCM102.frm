VERSION 5.00
Begin VB.Form frmACCM102 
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
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdEnd 
      Caption         =   "กลับเมนูก่อนหน้า"
      Height          =   495
      Left            =   9840
      TabIndex        =   12
      Top             =   6600
      Width           =   1815
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6540
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   11655
      Begin VB.CommandButton cmdMenu 
         Caption         =   "สืบค้นข้อมูลความเคลื่อนไหวบัญชีเงินฝาก (ในระบบ)"
         Height          =   565
         Index           =   9
         Left            =   6030
         TabIndex        =   10
         Top             =   2655
         Width           =   4455
      End
      Begin VB.CommandButton cmdAuditLog 
         Caption         =   "สืบค้นประวัติการใช้งานระบบ"
         Height          =   565
         Left            =   6030
         TabIndex        =   11
         Top             =   3265
         Width           =   4455
      End
      Begin VB.CommandButton cmdMenu 
         Caption         =   "สืบค้นข้อมูลการถัวจ่ายเงินงบประมาณ"
         Height          =   565
         Index           =   5
         Left            =   1110
         TabIndex        =   6
         Top             =   3865
         Width           =   4455
      End
      Begin VB.CommandButton cmdMenu 
         Caption         =   "สืบค้นข้อมูลในการ์ดงบประมาณ"
         Height          =   565
         Index           =   8
         Left            =   6030
         TabIndex        =   9
         Top             =   2035
         Width           =   4455
      End
      Begin VB.CommandButton cmdMenu 
         Caption         =   " สืบค้นทะเบียนคุมการผูกพันงบประมาณ"
         Height          =   565
         Index           =   7
         Left            =   6030
         TabIndex        =   8
         Top             =   1420
         Width           =   4455
      End
      Begin VB.CommandButton cmdMenu 
         Caption         =   "สืบค้นข้อมูลการใช้งบประมาณ"
         Height          =   565
         Index           =   6
         Left            =   6030
         TabIndex        =   7
         Top             =   810
         Width           =   4455
      End
      Begin VB.CommandButton cmdMenu 
         Caption         =   "สืบค้นข้อมูลการหักเงินงบประมาณ"
         Height          =   565
         Index           =   4
         Left            =   1110
         TabIndex        =   5
         Top             =   3265
         Width           =   4455
      End
      Begin VB.CommandButton cmdMenu 
         Caption         =   "สืบค้นข้อมูลการกันเงินงบประมาณ"
         Height          =   565
         Index           =   3
         Left            =   1110
         TabIndex        =   4
         Top             =   2655
         Width           =   4455
      End
      Begin VB.CommandButton cmdMenu 
         Caption         =   "สืบค้นข้อมูลวงเงินงบประมาณ"
         Height          =   565
         Index           =   2
         Left            =   1110
         TabIndex        =   3
         Top             =   2035
         Width           =   4440
      End
      Begin VB.CommandButton cmdMenu 
         Caption         =   "สืบค้นข้อมูลการโอนเงินกลับสำนักเครื่องกลและสื่อสาร"
         Height          =   565
         Index           =   1
         Left            =   1110
         TabIndex        =   2
         Top             =   1420
         Width           =   4440
      End
      Begin VB.CommandButton cmdMenu 
         Caption         =   "สืบค้นข้อมูลเงินโอนขายบิล"
         Height          =   565
         Index           =   0
         Left            =   1110
         TabIndex        =   1
         Top             =   810
         Width           =   4440
      End
   End
End
Attribute VB_Name = "frmACCM102"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCM102"
Private Const SCREEN_ID = "ACCM102"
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

Private Sub cmdAuditLog_Click()
On Error GoTo ErrHandle
   
   Call Openform_Child(frmAuditLog, frmMain.hWnd, True)
   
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
         Call Openform_Child(frmACCS161, frmMain.hWnd, True)
    Case 1
         Call Openform_Child(frmACCS162, frmMain.hWnd, True)
    Case 2
         Call Openform_Child(frmACCS163, frmMain.hWnd, True)
    Case 3
         Call Openform_Child(frmACCS164, frmMain.hWnd, True)
    Case 4
         Call Openform_Child(frmACCS165, frmMain.hWnd, True)
    Case 5
         Call Openform_Child(frmACCS166, frmMain.hWnd, True)
    Case 6
         Call Openform_Child(frmACCS167, frmMain.hWnd, True)
    Case 7
         Call Openform_Child(frmACCS168, frmMain.hWnd, True)
    Case 8
         Call Openform_Child(frmACCS169, frmMain.hWnd, True)
    Case 9
         Call Openform_Child(frmACCS192, frmMain.hWnd, True)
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
   
   Dim i As Long

   SCREEN_NO = "ACCM102"
   Me.tag = SCREEN_NO
   
 '  cmdMenu(0).tag = "ACCS120"

   Call InitForm_Style(Me, True, True)
   Frame1.BackColor = COLOR_TAB_PANEL
   
'   For i = cmdMenu.LBound To cmdMenu.UBound
'      cmdMenu(i).Enabled = False
'   Next i
'
'   ' เพิ่มแก้ไขบางฟอร์ม
'   cmdMenu(0).Enabled = True ' สืบค้นข้อมูลเงินโอนขายบิล
'   cmdMenu(1).Enabled = True ' สืบค้นข้อมูลการโอนเงินคืนสำนักเครื่องกลและสื่อสาร
'   cmdMenu(2).Enabled = True ' สืบค้นข้อมูลวงเงินงบประมาณ
'   cmdMenu(3).Enabled = True ' สืบค้นข้อมูลการกันเงินงบประมาณ
'   cmdMenu(4).Enabled = True ' สืบค้นข้อมูลการหักเงินงบประมาณ
'   cmdMenu(5).Enabled = True ' สืบค้นข้อมูลการถัวจ่ายเงินงบประมาณ
'   cmdMenu(6).Enabled = True ' สืบค้นข้อมูลการใช้งบประมาณ
'   cmdMenu(7).Enabled = True ' สืบค้นทะเบียนคุมการผูกพันงบประมาณ
'   cmdMenu(8).Enabled = True ' สืบค้นข้อมูลในการ์ดงบประมาณ
'   cmdMenu(9).Enabled = True ' สืบค้นข้อมูลความเคลื่อนไหวบัญชีเงินฝาก (ในระบบ)
   
   cmdMenu(0).tag = "SEARCH_BANK_BRANCH"  ' สืบค้นข้อมูลเงินโอนขายบิล
   cmdMenu(1).tag = "SEARCH_RETURN"                ' สืบค้นข้อมูลการโอนเงินคืนสำนักเครื่องกลและสื่อสาร
   cmdMenu(2).tag = "SEARCH_BUDGET"                ' สืบค้นข้อมูลวงเงินงบประมาณ
   cmdMenu(3).tag = "SEARCH_RESERVE"            ' สืบค้นข้อมูลการกันเงินงบประมาณ
   cmdMenu(4).tag = "SEARCH_DEBIT"                    ' สืบค้นข้อมูลการหักเงินงบประมาณ
   cmdMenu(5).tag = "SEARCH_TRANSFER"           ' สืบค้นข้อมูลการถัวจ่ายเงินงบประมาณ
   cmdMenu(6).tag = "SEARCH_USE_BUDGET"    ' สืบค้นข้อมูลการใช้งบประมาณ
   cmdMenu(7).tag = "SEARCH_COMPOUND"        ' สืบค้นทะเบียนคุมการผูกพันงบประมาณ
   cmdMenu(8).tag = "SEARCH_CARD"                     ' สืบค้นข้อมูลในการ์ดงบประมาณ
   cmdMenu(9).tag = "SEARCH_BOOK_BANK_HIS"   ' สืบค้นข้อมูลความเคลื่อนไหวบัญชีเงินฝาก (ในระบบ)
   cmdAuditLog.tag = "SEARCH_AUDIT_LOG"             ' สืบค้นประวัติการใช้งานระบบ
   Call SetTagPermission(Me, , True)
     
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
   Set frmACCM102 = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub
