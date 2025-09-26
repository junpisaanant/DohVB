VERSION 5.00
Object = "{29961412-F89C-4F6C-8F23-EC11A54A81F5}#2.0#0"; "EMS_Control.ocx"
Begin VB.Form frmMainMenu 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   7200
   ClientLeft      =   975
   ClientTop       =   2895
   ClientWidth     =   11880
   LinkTopic       =   "Form3"
   ScaleHeight     =   7200
   ScaleWidth      =   11880
   ShowInTaskbar   =   0   'False
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   7035
      Left            =   0
      TabIndex        =   33
      Top             =   0
      Width           =   11655
      Begin VB.Frame fraMenu 
         BackColor       =   &H00F9FEDE&
         Height          =   4395
         Index           =   1
         Left            =   60
         TabIndex        =   30
         Top             =   960
         Width           =   1530
         Begin VB.CommandButton cmdMenu 
            Caption         =   "การสั่งซื้อ / สั่งจ้าง (พ.1-28)"
            Height          =   615
            Index           =   12
            Left            =   1560
            TabIndex        =   13
            Top             =   2820
            Width           =   4100
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "บันทึกบัญชีเปรียบเทียบราคา (พ.1-22)"
            Height          =   615
            Index           =   11
            Left            =   1560
            TabIndex        =   12
            Top             =   2040
            Width           =   4100
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "การเบิกของข้ามศูนย์เครื่องจักรกล (พ. 20)"
            Height          =   615
            Index           =   9
            Left            =   1560
            TabIndex        =   10
            Top             =   480
            Width           =   4100
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "การขอจัดซื้อ / จ้างภายในศูนย์เครื่องจักรกล (พ.1-01)"
            Height          =   615
            Index           =   10
            Left            =   1560
            TabIndex        =   11
            Top             =   1260
            Width           =   4100
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "การตรวจรับพัสดุ (พ.1-28/1)"
            Height          =   615
            Index           =   13
            Left            =   1560
            TabIndex        =   14
            Top             =   3600
            Width           =   4100
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "สืบค้น"
            Height          =   615
            Index           =   16
            Left            =   5760
            TabIndex        =   17
            Top             =   2040
            Width           =   4100
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "รายงาน"
            Height          =   615
            Index           =   17
            Left            =   5760
            TabIndex        =   18
            Top             =   2820
            Width           =   4100
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "ข้อมูลทะเบียนพัสดุ"
            Height          =   615
            Index           =   15
            Left            =   5760
            TabIndex        =   16
            Top             =   1260
            Width           =   4100
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "การซ่อมกรณีเร่งด่วน"
            Height          =   615
            Index           =   14
            Left            =   5760
            TabIndex        =   15
            Top             =   480
            Width           =   4100
         End
      End
      Begin VB.Frame fraMenu 
         BackColor       =   &H00E4EBFC&
         Height          =   4725
         Index           =   2
         Left            =   9540
         TabIndex        =   29
         Top             =   1200
         Width           =   8895
         Begin VB.CommandButton cmdMenu 
            Caption         =   "ข้อมูลหมายเหตุประกอบการขอจัดซื้อ/จ้าง"
            Height          =   615
            Index           =   24
            Left            =   2040
            TabIndex        =   36
            Top             =   3120
            Width           =   3315
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "ข้อมูลทะเบียนผู้จำหน่าย"
            Height          =   615
            Index           =   19
            Left            =   2040
            TabIndex        =   20
            Top             =   1680
            Width           =   3315
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "ข้อมูลประเภทพัสดุ"
            Height          =   615
            Index           =   21
            Left            =   5580
            TabIndex        =   22
            Top             =   960
            Width           =   3315
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "ข้อมูลยี่ห้อพัสดุ"
            Height          =   615
            Index           =   20
            Left            =   2040
            TabIndex        =   21
            Top             =   2400
            Width           =   3315
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "ข้อมูลหน่วยนับ"
            Height          =   615
            Index           =   22
            Left            =   5580
            TabIndex        =   23
            Top             =   1680
            Width           =   3315
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "ข้อมูลภาษีมูลค่าเพิ่ม"
            Height          =   615
            Index           =   23
            Left            =   5580
            TabIndex        =   24
            Top             =   2430
            Width           =   3315
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "ข้อมูลรหัสพัสดุ"
            Height          =   615
            Index           =   18
            Left            =   2040
            TabIndex        =   19
            Top             =   960
            Width           =   3315
         End
      End
      Begin VB.Frame fraMenu 
         BackColor       =   &H00D1F1F0&
         Height          =   5805
         Index           =   0
         Left            =   1830
         TabIndex        =   31
         Top             =   420
         Width           =   11115
         Begin VB.CommandButton cmdWarning 
            BackColor       =   &H00C0E0FF&
            Caption         =   "แสดงรายการงานค้างดำเนินการ "
            Height          =   525
            Left            =   8430
            MaskColor       =   &H008080FF&
            Style           =   1  'Graphical
            TabIndex        =   9
            Top             =   5190
            Width           =   2595
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "การซ่อมกรณีเร่งด่วน"
            Height          =   615
            Index           =   5
            Left            =   5760
            TabIndex        =   5
            Top             =   480
            Width           =   4100
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "ข้อมูลทะเบียนพัสดุ"
            Height          =   615
            Index           =   6
            Left            =   5760
            TabIndex        =   6
            Top             =   1260
            Width           =   4100
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "รายงาน"
            Height          =   615
            Index           =   8
            Left            =   5760
            TabIndex        =   8
            Top             =   2820
            Width           =   4100
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "สืบค้น"
            Height          =   615
            Index           =   7
            Left            =   5760
            TabIndex        =   7
            Top             =   2040
            Width           =   4100
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "การตรวจรับพัสดุ (พ.1-28/1)"
            Height          =   615
            Index           =   4
            Left            =   1560
            TabIndex        =   4
            Top             =   3600
            Width           =   4100
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "การขอจัดซื้อ / จ้างภายในศูนย์เครื่องจักรกล (พ.1-01)"
            Height          =   615
            Index           =   1
            Left            =   1560
            TabIndex        =   1
            Top             =   1260
            Width           =   4100
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "การเบิกของข้ามศูนย์เครื่องจักรกล (พ. 20)"
            Height          =   615
            Index           =   0
            Left            =   1560
            TabIndex        =   0
            Top             =   480
            Width           =   4100
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "บันทึกบัญชีเปรียบเทียบราคา (พ.1-22)"
            Height          =   615
            Index           =   2
            Left            =   1560
            TabIndex        =   2
            Top             =   2040
            Width           =   4100
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "การสั่งซื้อ / สั่งจ้าง (พ.1-28)"
            Height          =   615
            Index           =   3
            Left            =   1560
            TabIndex        =   3
            Top             =   2820
            Width           =   4100
         End
      End
      Begin VB.CommandButton CmdChangePWD 
         Caption         =   "เปลี่ยนรหัสผ่าน"
         Height          =   435
         Left            =   285
         TabIndex        =   25
         Top             =   6510
         Width           =   1305
      End
      Begin VB.CommandButton cmdExit 
         Caption         =   "จบโปรแกรม"
         Height          =   435
         Left            =   10110
         TabIndex        =   28
         Top             =   6510
         Width           =   1305
      End
      Begin VB.CommandButton cmdLogOut 
         Caption         =   "ออกจากระบบ"
         Height          =   435
         Left            =   1650
         TabIndex        =   27
         Top             =   6510
         Width           =   1305
      End
      Begin EMS_Control.SmartTab tabMain 
         Height          =   365
         Left            =   300
         TabIndex        =   34
         Top             =   180
         Width           =   2835
         _ExtentX        =   5001
         _ExtentY        =   635
         CaptionColor    =   4210752
         BeginProperty CaptionFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         DisableCaptionColor=   14737632
         FocusLineColor  =   0
         MenuStyle       =   0
         FixWidth        =   0   'False
      End
      Begin VB.Label lblExpire 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H000000FF&
         Height          =   345
         Left            =   3150
         TabIndex        =   35
         Top             =   6570
         Width           =   6795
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
      TabIndex        =   26
      TabStop         =   0   'False
      Top             =   8280
      Width           =   12015
      Begin VB.PictureBox txtStaUser 
         BackColor       =   &H000000FF&
         Height          =   1000
         Left            =   0
         ScaleHeight     =   945
         ScaleWidth      =   945
         TabIndex        =   32
         Top             =   0
         Width           =   1000
      End
   End
End
Attribute VB_Name = "frmMainMenu"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MENU_NAME_0 = "งานเงินทุนหมุนเวียน"
Private Const MENU_NAME_1 = "นอกเงินทุนหมุนเวียน"
Private Const MENU_NAME_2 = "ข้อมูลหลัก"

Private Const CONST_TAB0 = "EMSM601-F"
Private Const CONST_TAB1 = "EMSM601-B"
Private Const CONST_TAB2 = "EMSM601-M"

Public mLogin As Boolean
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmMainMenu"
Private Const FORM_TITLE = "เมนูหลัก"
Private Const SCREEN_ID = "EMSM601"
Private mScreenNo As String
Event logOut()

Private WithEvents frmWarning As frmEMSS646
Attribute frmWarning.VB_VarHelpID = -1

Private mHasWarning As Boolean

Public Property Let P_HAS_WARNING(pVal As Boolean)
   mHasWarning = pVal
End Property

Public Sub SetHasWarning(pVal As Boolean)
On Error GoTo ErrHandle

   cmdWarning.Visible = pVal

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetHasWarning")
   Err.Raise gErrhandler.LastErrNo, "SetHasWarning", gErrhandler.LastErrMsg
End Sub

Private Sub CmdChangePWD_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   Screen.MousePointer = vbDefault
   frmChangePassword.Show vbModal
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "CmdChangePWD_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle

   'If MsgBox("ต้องการจบโปรแกรม หรือไม่ ?", vbYesNo + vbQuestion + vbDefaultButton2, "ยืนยัน") = vbNo Then GoTo BEFORE_EXIT
   If Not MsgBox_UnloadProgram Then GoTo BEFORE_EXIT
      Call DisConnect(gSASc)
      Unload frmMain
      Unload Me
      Call TerminateMain
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdLogOut_Click()
On Error GoTo ErrHandle
   
   If Not modUtil.logOut Then GoTo BEFORE_EXIT
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdLogin_Click")
   Err.Raise gErrhandler.LastErrNo, "cmdLogin_Click", gErrhandler.LastErrMsg
End Sub

Public Function Login() As Boolean
   
   Login = True
   
End Function

Private Sub cmdMenu_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Select Case Index
      Case 0 'บันทึกเอกสาร พ.20
         Call Openform_Child(frmEMSS601, frmMain.hwnd, True)
      Case 1 'บันทึกเอกสาร พ.1-01
         Call Openform_Child(frmEMSS602, frmMain.hwnd, True)
      Case 2 'บันทึกเอกสาร พ.1-22
         Call Openform_Child(frmEMSS603, frmMain.hwnd, True)
      Case 3 'บันทึกเอกสาร พ.1-28
         Call Openform_Child(frmEMSS605, frmMain.hwnd, True)
      Case 4 'บันทึกเอกสาร พ.1-28/1
         Call Openform_Child(frmEMSS606, frmMain.hwnd, True)
      Case 5 'การซ่อมกรณีเร่งด่วน
         Call Openform_Child(frmEMSS607, frmMain.hwnd, True)
      Case 6 'ข้อมูลทะเบียนพัสดุ
         Call Openform_Child(frmEMSS608, frmMain.hwnd, True)
      Case 7 'เมนูการสืบค้น
         Call Openform_Child(frmEMSM602, frmMain.hwnd, True)
      Case 8 'รายงาน
         Call Openform_Child(frmEMSS614, frmMain.hwnd, True)
      Case 9 'บันทึกเอกสาร พ.20
         Call Openform_Child(frmEMSS601, frmMain.hwnd, True)
      Case 10 'บันทึกเอกสาร พ.1-01
         Call Openform_Child(frmEMSS602, frmMain.hwnd, True)
      Case 11 'บันทึกเอกสาร พ.1-22
         Call Openform_Child(frmEMSS603, frmMain.hwnd, True)
      Case 12 'บันทึกเอกสาร พ.1-28
         Call Openform_Child(frmEMSS605, frmMain.hwnd, True)
      Case 13 'บันทึกเอกสาร พ.1-28/1
         Call Openform_Child(frmEMSS606, frmMain.hwnd, True)
      Case 14 'การซ่อมกรณีเร่งด่วน
         Call Openform_Child(frmEMSS607, frmMain.hwnd, True)
      Case 15 'ข้อมูลทะเบียนพัสดุ
         Call Openform_Child(frmEMSS608, frmMain.hwnd, True)
      Case 16 'เมนูการสืบค้น
         Call Openform_Child(frmEMSM602, frmMain.hwnd, True)
      Case 17 'รายงาน
         Call Openform_Child(frmEMSS614, frmMain.hwnd, True)
      Case 18 'ข้อมูลรหัสพัสดุ
         Call Openform_Child(frmEMSS634, frmMain.hwnd, True)
      Case 19 'ข้อมูลทะเบียนผู้ขาย
         Call Openform_Child(frmEMSS609, frmMain.hwnd, True)
      Case 20  'ข้อมูลยี่ห้อพัสดุ
         Call Openform_Child(frmEMSS611, frmMain.hwnd, True)
      Case 21 'ข้อมูลประเภทพัสดุ
         Call Openform_Child(frmEMSS610, frmMain.hwnd, True)
      Case 22 'ข้อมูลหน่วยนับ
         Call Openform_Child(frmEMSS612, frmMain.hwnd, True)
      Case 23 'ข้อมูลภาษีมูลค่าเพิ่ม
         Call Openform_Child(frmEMSS613, frmMain.hwnd, True)
      Case 24 'ข้อมูลหมายเหตุประกอบการขอจัดซื้อ/จ้าง
         Call Openform_Child(frmEMSS647, frmMain.hwnd, True)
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

Private Sub cmdWarning_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   mHasWarning = False

   Set frmWarning = New frmEMSS646

   Load frmWarning
   frmWarning.P_FORM_MAIN_MENU = True
   Call Openform_Child(frmWarning, frmMain.hwnd, True)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdWarning_Click")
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

   frmMain.cStatusBar1.FormNo = mScreenNo
   frmMain.lblScreenName.Caption = FORM_TITLE
   Call Refresh_Tab_Control(Me)
   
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
   
'   SmartUpdate.start "EMS6", App.Major, App.Minor, App.Revision, 0
   
   cmdMenu(0).tag = "EMSS601-" & gBudgetEquipType.NonGov_Code
   cmdMenu(1).tag = "EMSS602-" & gBudgetEquipType.NonGov_Code
   cmdMenu(2).tag = "EMSS603-" & gBudgetEquipType.NonGov_Code
   cmdMenu(3).tag = "EMSS605-" & gBudgetEquipType.NonGov_Code
   cmdMenu(4).tag = "EMSS606-" & gBudgetEquipType.NonGov_Code
   cmdMenu(5).tag = "EMSS607-" & gBudgetEquipType.NonGov_Code
   cmdMenu(6).tag = "EMSS608-" & gBudgetEquipType.NonGov_Code
   cmdMenu(7).tag = "EMSM602-" & gBudgetEquipType.NonGov_Code
   cmdMenu(8).tag = "EMSS614-" & gBudgetEquipType.NonGov_Code
   
   Call SetTagPermission(Me, CONST_TAB0, True)
   cmdMenu(9).tag = "EMSS601-" & gBudgetEquipType.Gov_Code
   cmdMenu(10).tag = "EMSS602-" & gBudgetEquipType.Gov_Code
   cmdMenu(11).tag = "EMSS603-" & gBudgetEquipType.Gov_Code
   cmdMenu(12).tag = "EMSS605-" & gBudgetEquipType.Gov_Code
   cmdMenu(13).tag = "EMSS606-" & gBudgetEquipType.Gov_Code
   cmdMenu(14).tag = "EMSS607-" & gBudgetEquipType.Gov_Code
   cmdMenu(15).tag = "EMSS608-" & gBudgetEquipType.Gov_Code
   cmdMenu(16).tag = "EMSM602-" & gBudgetEquipType.Gov_Code
   cmdMenu(17).tag = "EMSS614-" & gBudgetEquipType.Gov_Code
   
   Call SetTagPermission(Me, CONST_TAB1, True)
   cmdMenu(18).tag = "EMSS634"
   cmdMenu(19).tag = "EMSS609"
   cmdMenu(20).tag = "EMSS611"
   cmdMenu(21).tag = "EMSS610"
   cmdMenu(22).tag = "EMSS612"
   cmdMenu(23).tag = "EMSS613"
   cmdMenu(24).tag = "EMSS647"
      
   Call SetTagPermission(Me, CONST_TAB2, True)
   
   Call InitForm_Style(Me, , True)
      
   tabMain.AddMenu ("เงินทุนหมุนเวียน")
   tabMain.AddMenu ("เงินงบประมาณ")
   tabMain.AddMenu ("ข้อมูลหลัก")
   tabMain.ShowMenu
   Dim i As Long
   For i = 0 To fraMenu.count - 1
      fraMenu(i).BackColor = COLOR_TAB_PANEL
   Next i
   
   Call mLock.UnlockUI
   tabMain.Selected(0) = True
   lblExpire.Caption = glblExpire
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
    
    Call tabMain.UsrTabTerminate_EX
    If Not mLock Is Nothing Then Set mLock = Nothing
    Set frmMainMenu = Nothing
    
BEFORE_EXIT:
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
    Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub

Private Sub tabMain_Click(Index As Integer)
On Error GoTo ErrHandle
Dim i As Long
   If Not mLock.lockUI Then
      Exit Sub
   End If
   For i = 0 To 2
      fraMenu(i).Top = 520
      fraMenu(i).Left = 300
      fraMenu(i).Height = 5805
      fraMenu(i).Width = 11115
      fraMenu(i).Visible = False
   Next i
   
      
   Select Case Index
      Case 0
         mScreenNo = CONST_TAB0
         frmMain.cStatusBar1.FormNo = mScreenNo
         fraMenu(0).Visible = True
         frmMain.lblBudEquipType.Caption = "เงินทุนหมุนเวียน"
'         gBudget_Type = "F"
         gCurrBudgetType = gBudgetType.NonGov_Code
         gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code
         gCurrBudgetEquipDesc = gBudgetEquipType.NonGov_Desc
         Call ChangeBudgetEquipType(gCurrBudgetEquipType)
      Case 1
         mScreenNo = CONST_TAB1
         frmMain.cStatusBar1.FormNo = mScreenNo
         fraMenu(1).Visible = True
         frmMain.lblBudEquipType.Caption = "เงินงบประมาณ"
'         gBudget_Type = "B"
         gCurrBudgetType = gBudgetType.Gov_Code
         gCurrBudgetEquipType = gBudgetEquipType.Gov_Code
         gCurrBudgetEquipDesc = gBudgetEquipType.Gov_Desc
         Call ChangeBudgetEquipType(gCurrBudgetEquipType)
      Case 2
         mScreenNo = CONST_TAB2
         frmMain.cStatusBar1.FormNo = mScreenNo
         fraMenu(2).Visible = True
         frmMain.lblBudEquipType.Caption = "ข้อมูลหลัก"
         Call ChangeBudgetEquipType("M")
   End Select
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "tabMain_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SetPanel(Index As Integer)
On Error GoTo ErrHandle

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetPanel")
   Err.Raise gErrhandler.LastErrNo, "SetPanel", gErrhandler.LastErrMsg
End Sub

Private Sub frmWarning_UnloadForm()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If Not frmWarning Is Nothing Then Set frmWarning = Nothing
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "frmWarning_UnloadForm")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
