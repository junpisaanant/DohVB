VERSION 5.00
Begin VB.Form frmEMSM602 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   7275
   ClientLeft      =   60
   ClientTop       =   1575
   ClientWidth     =   11880
   LinkTopic       =   "Form3"
   LockControls    =   -1  'True
   ScaleHeight     =   7275
   ScaleWidth      =   11880
   ShowInTaskbar   =   0   'False
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Caption         =   "สืบค้น"
      Height          =   7035
      Left            =   0
      TabIndex        =   5
      Top             =   0
      Width           =   11655
      Begin VB.CommandButton Command1 
         Caption         =   "สืบค้นใบเบิก-จ่ายอะไหล่ (พ.1-04), ใบเบิกของ (พ.20)"
         Height          =   615
         Index           =   7
         Left            =   5940
         TabIndex        =   14
         Top             =   3765
         Width           =   3900
      End
      Begin VB.CommandButton Command1 
         Caption         =   "สืบค้นสรุปใบสั่งซื้อ/ใบสั่งจ้าง (พ.1-28)"
         Height          =   615
         Index           =   6
         Left            =   5940
         TabIndex        =   13
         Top             =   2925
         Width           =   3900
      End
      Begin VB.CommandButton Command1 
         Caption         =   "สืบค้นราคาซื้อครั้งหลังสุด"
         Height          =   615
         Index           =   5
         Left            =   5940
         TabIndex        =   12
         Top             =   2115
         Width           =   3900
      End
      Begin VB.CommandButton Command1 
         Caption         =   "สืบค้นราคาอะไหล่ / พัสดุ"
         Height          =   615
         Index           =   4
         Left            =   5925
         TabIndex        =   11
         Top             =   1320
         Width           =   3900
      End
      Begin VB.CommandButton Command1 
         Caption         =   "สืบค้นการจัดจ้างแบบเบ็ดเสร็จ"
         Height          =   615
         Index           =   3
         Left            =   1875
         TabIndex        =   10
         Top             =   3765
         Width           =   3900
      End
      Begin VB.CommandButton Command1 
         Caption         =   "สืบค้นการจัดซื้อพัสดุเพื่อ Stock"
         Height          =   615
         Index           =   2
         Left            =   1875
         TabIndex        =   9
         Top             =   2925
         Width           =   3900
      End
      Begin VB.CommandButton Command1 
         Caption         =   "สืบค้นการจัดซื้อพัสดุเพื่อซ่อมเอง"
         Height          =   615
         Index           =   1
         Left            =   1875
         TabIndex        =   8
         Top             =   2115
         Width           =   3900
      End
      Begin VB.CommandButton Command1 
         Caption         =   "สืบค้นทะเบียนพัสดุ"
         Height          =   615
         Index           =   0
         Left            =   1875
         TabIndex        =   7
         Top             =   1320
         Width           =   3900
      End
      Begin VB.CommandButton cmdExit 
         Caption         =   "กลับสู่เมนูก่อนหน้า"
         Height          =   480
         Left            =   10080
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
Attribute VB_Name = "frmEMSM602"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public mLogin As Boolean
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSM602"
Private Const FORM_TITLE = "เมนูการสืบค้น"
Private Const SCREEN_ID = "EMSM602"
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
         Call Openform_Child(frmEMSS615, frmMain.hwnd, True)
      Case 1
         Call Openform_Child(frmEMSS616, frmMain.hwnd, True)
      Case 2
         Call Openform_Child(frmEMSS617, frmMain.hwnd, True)
      Case 3
         Call Openform_Child(frmEMSS618, frmMain.hwnd, True)
      Case 4
         Call Openform_Child(frmEMSS619, frmMain.hwnd, True)
      Case 5
         Call Openform_Child(frmEMSS637, frmMain.hwnd, True)
      Case 6
         Call Openform_Child(frmEMSS642, frmMain.hwnd, True)
      Case 7
         Call Openform_Child(frmEMSS643, frmMain.hwnd, True)
   End Select

End Sub

Private Sub Form_Activate()
On Error GoTo ErrHandle
   
   frmMain.cStatusBar1.FormNo = mSCREEN_NO
   frmMain.lblScreenName.Caption = FORM_TITLE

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

   If Not mLock.lockUI Then
      Exit Sub
   End If
      
   Frame1.BackColor = COLOR_TAB_PANEL

   mSCREEN_NO = SCREEN_ID & "-" & gCurrBudgetEquipType
   Me.tag = mSCREEN_NO
   Command1(1).tag = "EMSS616-" & gCurrBudgetEquipType
   Command1(2).tag = "EMSS617-" & gCurrBudgetEquipType
   Command1(3).tag = "EMSS618-" & gCurrBudgetEquipType
   Command1(0).tag = "EMSS615-" & gCurrBudgetEquipType
   Command1(4).tag = "EMSS619-" & gCurrBudgetEquipType
   Command1(5).tag = "EMSS637-" & gCurrBudgetEquipType
   Command1(6).tag = "EMSS642-" & gCurrBudgetEquipType
   Command1(7).tag = "EMSS643-" & gCurrBudgetEquipType
   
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

Private Sub Form_Unload(CANCEL As Integer)
On Error GoTo ErrHandle
   Set mLock = Nothing
   Set frmEMSM602 = Nothing
   frmMainMenu.Show
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
