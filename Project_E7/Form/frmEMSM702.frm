VERSION 5.00
Begin VB.Form frmEMSM702 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   7275
   ClientLeft      =   60
   ClientTop       =   1575
   ClientWidth     =   11880
   LinkTopic       =   "Form3"
   ScaleHeight     =   7275
   ScaleWidth      =   11880
   ShowInTaskbar   =   0   'False
   Begin VB.Frame Frame1 
      BackColor       =   &H00E8EFE0&
      BorderStyle     =   0  'None
      Caption         =   "EMSS7"
      Height          =   7035
      Left            =   0
      TabIndex        =   5
      Top             =   0
      Width           =   11655
      Begin VB.CommandButton Command1 
         Caption         =   "สืบค้นพัสดุคงเหลือประจำเดือน"
         Height          =   675
         Index           =   6
         Left            =   3840
         TabIndex        =   13
         Top             =   5280
         Width           =   4200
      End
      Begin VB.CommandButton Command1 
         Caption         =   "สืบค้นศูนย์เครื่องจักรกลที่ยังไม่ทำสรุปพัสดุคงคลังประจำปี"
         Height          =   675
         Index           =   5
         Left            =   3840
         TabIndex        =   12
         Top             =   4440
         Width           =   4200
      End
      Begin VB.CommandButton Command1 
         Caption         =   "สืบค้นบันทึกรับ-จ่ายอะไหล่"
         Height          =   675
         Index           =   4
         Left            =   3840
         TabIndex        =   11
         Top             =   3600
         Width           =   4200
      End
      Begin VB.CommandButton Command1 
         Caption         =   "สืบค้นทะเบียนยอดคงเหลือ"
         Height          =   675
         Index           =   3
         Left            =   3840
         TabIndex        =   10
         Top             =   2790
         Width           =   4200
      End
      Begin VB.CommandButton Command1 
         Caption         =   "สืบค้นการโอนย้ายอะไหล่"
         Height          =   675
         Index           =   2
         Left            =   3840
         TabIndex        =   9
         Top             =   2025
         Width           =   4200
      End
      Begin VB.CommandButton Command1 
         Caption         =   "สืบค้นการรับคืน"
         Height          =   675
         Index           =   1
         Left            =   3840
         TabIndex        =   8
         Top             =   1275
         Width           =   4200
      End
      Begin VB.CommandButton Command1 
         Caption         =   "สืบค้นการเบิกอะไหล่"
         Height          =   675
         Index           =   0
         Left            =   3840
         TabIndex        =   7
         Top             =   525
         Width           =   4200
      End
      Begin VB.CommandButton cmdExit 
         Caption         =   "กลับสู่เมนูก่อนหน้า"
         Height          =   480
         Left            =   10035
         TabIndex        =   6
         Top             =   6435
         Width           =   1485
      End
   End
   Begin VB.PictureBox picstatus 
      Appearance      =   0  'Flat
      BackColor       =   &H00D37F53&
      BorderStyle     =   0  'None
      ForeColor       =   &H00000000&
      Height          =   405
      Left            =   0
      ScaleHeight     =   405
      ScaleWidth      =   12015
      TabIndex        =   0
      Top             =   8280
      Width           =   12015
      Begin VB.PictureBox txtStaUser 
         BackColor       =   &H000000FF&
         Height          =   1000
         Left            =   0
         ScaleHeight     =   945
         ScaleWidth      =   945
         TabIndex        =   4
         Top             =   0
         Width           =   1000
      End
      Begin VB.PictureBox txtDateTime 
         BackColor       =   &H000000FF&
         Height          =   1000
         Left            =   0
         ScaleHeight     =   945
         ScaleWidth      =   945
         TabIndex        =   3
         Top             =   0
         Width           =   1000
      End
      Begin VB.PictureBox txtStaScreenNo 
         BackColor       =   &H000000FF&
         Height          =   1000
         Left            =   0
         ScaleHeight     =   945
         ScaleWidth      =   945
         TabIndex        =   2
         Top             =   0
         Width           =   1000
      End
      Begin VB.PictureBox txtStaVersion 
         BackColor       =   &H000000FF&
         Height          =   1000
         Left            =   0
         ScaleHeight     =   945
         ScaleWidth      =   945
         TabIndex        =   1
         Top             =   0
         Width           =   1000
      End
   End
   Begin VB.Image ImgBorderRight 
      Height          =   8250
      Left            =   11940
      Top             =   360
      Width           =   75
   End
End
Attribute VB_Name = "frmEMSM702"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public mLogin As Boolean
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSM702"
Private Const FORM_TITLE = "เมนูการสืบค้น"
Private Const SCREEN_ID = "EMSM702"
Private mSCREEN_NO As String

Private Sub cmdExit_Click()

   Me.Hide
   Unload Me

End Sub

Public Function Login() As Boolean
   
   Login = True
   
End Function

Private Sub Command1_Click(index As Integer)

   Select Case index
      Case 0
         Call Openform_Child(frmEMSS710, frmMain.hwnd, True)
      Case 1
         Call Openform_Child(frmEMSS711, frmMain.hwnd, True)
      Case 2
         Call Openform_Child(frmEMSS712, frmMain.hwnd, True)
      Case 3
         Call Openform_Child(frmEMSS713, frmMain.hwnd, True)
      Case 4
         Call Openform_Child(frmEMSS782, frmMain.hwnd, True)
      Case 5
         Call Openform_Child(frmEMSS781, frmMain.hwnd, True)
      Case 6
         Call Openform_Child(frmEMSS783, frmMain.hwnd, True)
   End Select

End Sub

Private Sub Form_Activate()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   frmMain.cStatusBar1.FormNo = mSCREEN_NO
   frmMain.lblScreenName.Caption = FORM_TITLE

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
   Call mLock.Init(Me)

   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   mSCREEN_NO = SCREEN_ID & "-" & gCurrBudgetEquipType
   Me.tag = mSCREEN_NO
   Command1(0).tag = "EMSS710-" & gCurrBudgetEquipType
   Command1(1).tag = "EMSS711-" & gCurrBudgetEquipType
   Command1(2).tag = "EMSS712-" & gCurrBudgetEquipType
   Command1(3).tag = "EMSS713-" & gCurrBudgetEquipType
   Command1(4).tag = "EMSS781-" & gCurrBudgetEquipType
   Command1(5).tag = "EMSS782-" & gCurrBudgetEquipType
   Command1(6).tag = "EMSS783-" & gCurrBudgetEquipType
   
      
   Call InitForm_Style(Me, True, True)
   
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
