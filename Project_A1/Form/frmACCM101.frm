VERSION 5.00
Object = "{29961412-F89C-4F6C-8F23-EC11A54A81F5}#2.0#0"; "EMS_Control.ocx"
Begin VB.Form frmACCM101 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   8250
   ClientLeft      =   690
   ClientTop       =   330
   ClientWidth     =   12465
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   8250
   ScaleWidth      =   12465
   ShowInTaskbar   =   0   'False
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   8115
      Left            =   0
      TabIndex        =   3
      Top             =   0
      Width           =   12195
      Begin VB.Frame fraMain 
         BackColor       =   &H00D1F1F0&
         Height          =   5625
         Index           =   2
         Left            =   1920
         TabIndex        =   6
         Top             =   1680
         Width           =   9825
         Begin VB.CommandButton cmdCenter 
            Caption         =   "รายงาน"
            Height          =   495
            Index           =   10
            Left            =   5925
            TabIndex        =   45
            Top             =   3720
            Width           =   3735
         End
         Begin VB.CommandButton cmdCenter 
            Caption         =   "ถัวจ่ายวงเงินงบประมาณ"
            Height          =   495
            Index           =   9
            Left            =   5925
            TabIndex        =   43
            Top             =   2520
            Width           =   3735
         End
         Begin VB.CommandButton cmdCenter 
            Caption         =   "บันทึกวงเงินงบประมาณประจำปี"
            Height          =   495
            Index           =   1
            Left            =   1920
            TabIndex        =   36
            Top             =   720
            Width           =   3735
         End
         Begin VB.CommandButton cmdCenter 
            Caption         =   "จัดสรรเงินงบประมาณหน่วยงานส่วนกลาง"
            Height          =   495
            Index           =   2
            Left            =   1920
            TabIndex        =   35
            Top             =   1320
            Width           =   3735
         End
         Begin VB.CommandButton cmdCenter 
            Caption         =   "สืบค้นข้อมูลค่าซ่อมโอนขายบิล"
            Height          =   495
            Index           =   3
            Left            =   1920
            TabIndex        =   34
            Top             =   1920
            Width           =   3735
         End
         Begin VB.CommandButton cmdCenter 
            Caption         =   "จัดทำเงินโอนขายบิล"
            Height          =   495
            Index           =   4
            Left            =   1920
            TabIndex        =   33
            Top             =   2520
            Width           =   3735
         End
         Begin VB.CommandButton cmdCenter 
            Caption         =   "คำนวณต้นทุนผลผลิตและจัดทำประมาณการรายจ่าย"
            Height          =   495
            Index           =   5
            Left            =   1920
            TabIndex        =   32
            Top             =   3120
            Width           =   3735
         End
         Begin VB.CommandButton cmdCenter 
            Caption         =   "จัดทำแผนรายรับเงิน"
            Height          =   495
            Index           =   7
            Left            =   5925
            TabIndex        =   31
            Top             =   1320
            Width           =   3735
         End
         Begin VB.CommandButton cmdCenter 
            Caption         =   "จัดทำแผนการใช้จ่ายเงิน"
            Height          =   495
            Index           =   6
            Left            =   5925
            TabIndex        =   30
            Top             =   720
            Width           =   3735
         End
         Begin VB.CommandButton cmdCenter 
            Caption         =   "บันทึกรับเงินโอนจากศูนย์เครื่องจักรกล"
            Height          =   495
            Index           =   8
            Left            =   5925
            TabIndex        =   29
            Top             =   1920
            Width           =   3735
         End
         Begin VB.CommandButton cmdCenter 
            Caption         =   "ปรับปรุงยอดเงินฝากคลัง"
            Height          =   495
            Index           =   11
            Left            =   5925
            TabIndex        =   28
            Top             =   3120
            Width           =   3735
         End
      End
      Begin VB.Frame fraMain 
         BackColor       =   &H00E4EBFC&
         Height          =   3900
         Index           =   1
         Left            =   300
         TabIndex        =   5
         Top             =   840
         Width           =   10950
         Begin VB.CommandButton cmdMaster 
            Caption         =   "กำหนดค่าแบบพิมพ์ / รายงาน"
            Height          =   495
            Index           =   4
            Left            =   3630
            TabIndex        =   42
            Top             =   2820
            Width           =   3615
         End
         Begin VB.CommandButton cmdMaster 
            Caption         =   "ข้อมูลประเภทค่าใช้จ่าย"
            Height          =   495
            Index           =   3
            Left            =   3630
            TabIndex        =   41
            Top             =   540
            Width           =   3615
         End
         Begin VB.CommandButton cmdMaster 
            Caption         =   "ข้อมูลกลุ่มบัญชีสำหรับรายงาน"
            Height          =   495
            Index           =   1
            Left            =   3630
            TabIndex        =   27
            Top             =   1680
            Width           =   3615
         End
         Begin VB.CommandButton cmdMaster 
            Caption         =   "ข้อมูลรายการค่าใช้จ่าย (เงินโอนขายบิล)"
            Height          =   495
            Index           =   0
            Left            =   3630
            TabIndex        =   26
            Top             =   1110
            Width           =   3615
         End
         Begin VB.CommandButton cmdMaster 
            Caption         =   "ตัวอย่าง"
            Height          =   495
            Index           =   5
            Left            =   3630
            TabIndex        =   25
            Top             =   3390
            Visible         =   0   'False
            Width           =   3615
         End
         Begin VB.CommandButton cmdMaster 
            Caption         =   "ข้อมูลอัตราภาษีหัก ณ ที่จ่าย"
            Height          =   495
            Index           =   2
            Left            =   3630
            TabIndex        =   24
            Top             =   2250
            Width           =   3615
         End
         Begin VB.CommandButton cmdClose 
            Caption         =   "ออกจากระบบ"
            Height          =   495
            Left            =   7890
            TabIndex        =   8
            Top             =   4740
            Visible         =   0   'False
            Width           =   3615
         End
         Begin VB.CommandButton cmdStatus 
            Caption         =   "ข้อมูลรหัสสภาพ"
            Height          =   495
            Left            =   7890
            TabIndex        =   7
            Top             =   5280
            Visible         =   0   'False
            Width           =   3615
         End
         Begin VB.CommandButton Command1 
            Caption         =   "กลับเมนูหลัก"
            Height          =   495
            Left            =   6570
            TabIndex        =   9
            Top             =   5880
            Visible         =   0   'False
            Width           =   3615
         End
      End
      Begin VB.Frame fraMain 
         BackColor       =   &H00F1E0CD&
         Height          =   6915
         Index           =   0
         Left            =   -90
         TabIndex        =   4
         Top             =   840
         Width           =   11985
         Begin VB.CommandButton cmdMenu 
            Caption         =   "โอนเงินเหลือจ่ายกลับส่วนกลาง (กรณีเงินเหลือจากการเบิกจ่ายข้ามปี)"
            Height          =   495
            Index           =   15
            Left            =   6045
            TabIndex        =   44
            Top             =   3450
            Width           =   4005
         End
         Begin VB.CommandButton cmdWarning 
            BackColor       =   &H00C0FFFF&
            Caption         =   "แสดงรายการงานค้างดำเนินการ "
            Height          =   495
            Left            =   8520
            MaskColor       =   &H00C0E0FF&
            Style           =   1  'Graphical
            TabIndex        =   40
            Top             =   5430
            Width           =   2625
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "สืบค้นเงินโอนขายบิล"
            Height          =   495
            Index           =   0
            Left            =   1890
            TabIndex        =   23
            Top             =   480
            Width           =   4000
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   " สืบค้น พ.1-01 เพื่อกันเงิน"
            Height          =   495
            Index           =   1
            Left            =   1890
            TabIndex        =   22
            Top             =   1080
            Width           =   4000
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "ถัวจ่ายเงินงบประมาณ"
            Height          =   495
            Index           =   7
            Left            =   6045
            TabIndex        =   21
            Top             =   480
            Width           =   4005
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "ผูกพันงบประมาณข้ามปี"
            Height          =   495
            Index           =   10
            Left            =   6045
            TabIndex        =   20
            Top             =   2250
            Width           =   4005
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "โอนเงินเหลือจ่ายกลับส่วนกลางสิ้นปีงบประมาณ"
            Height          =   495
            Index           =   11
            Left            =   6045
            TabIndex        =   19
            Top             =   2850
            Width           =   4005
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "จัดทำใบสำคัญจ่าย"
            Height          =   495
            Index           =   8
            Left            =   6045
            TabIndex        =   18
            Top             =   1050
            Width           =   4005
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "สืบค้นใบสำคัญเพื่อหักเงิน"
            Height          =   495
            Index           =   4
            Left            =   1890
            TabIndex        =   17
            Top             =   2850
            Width           =   4000
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "หักเงินงบประมาณ"
            Height          =   495
            Index           =   6
            Left            =   1890
            TabIndex        =   16
            Top             =   4050
            Width           =   4000
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "กันเงินงบประมาณ"
            Height          =   495
            Index           =   3
            Left            =   1890
            TabIndex        =   15
            Top             =   2250
            Width           =   4000
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "การสืบค้นข้อมูล"
            Height          =   495
            Index           =   12
            Left            =   6045
            TabIndex        =   14
            Top             =   4050
            Width           =   4005
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "รายงาน"
            Height          =   495
            Index           =   13
            Left            =   6045
            TabIndex        =   13
            Top             =   4650
            Width           =   4005
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "บันทึก พ.1-28"
            Height          =   495
            Index           =   5
            Left            =   1890
            TabIndex        =   12
            Top             =   3450
            Width           =   4000
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "บันทึก พ.1-01"
            Height          =   495
            Index           =   2
            Left            =   1890
            TabIndex        =   11
            Top             =   1650
            Width           =   4000
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "โอนเงินงบประมาณกลับส่วนกลางระหว่างปี"
            Height          =   495
            Index           =   9
            Left            =   6045
            TabIndex        =   10
            Top             =   1650
            Width           =   4005
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "การตรวจสอบครุภัณฑ์"
            Height          =   495
            Index           =   14
            Left            =   240
            TabIndex        =   1
            Top             =   6060
            Visible         =   0   'False
            Width           =   4215
         End
      End
      Begin VB.CommandButton cmdChangePWD 
         Caption         =   "เปลี่ยนรหัสผ่าน"
         Height          =   435
         Left            =   60
         TabIndex        =   38
         Top             =   6510
         Width           =   1575
      End
      Begin VB.CommandButton cmdLogout 
         Caption         =   "ออกจากระบบ"
         Height          =   435
         Left            =   1710
         TabIndex        =   37
         Top             =   6510
         Width           =   1575
      End
      Begin VB.CommandButton cmdExitProgram 
         Caption         =   "จบโปรแกรม"
         Height          =   435
         Left            =   10050
         TabIndex        =   0
         Top             =   6510
         Width           =   1575
      End
      Begin EMS_Control.SmartTab stbMainMenu 
         Height          =   450
         Left            =   120
         TabIndex        =   2
         Top             =   0
         Width           =   8010
         _ExtentX        =   14129
         _ExtentY        =   794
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
         Height          =   285
         Left            =   3570
         TabIndex        =   39
         Top             =   6585
         Width           =   6285
      End
   End
End
Attribute VB_Name = "frmACCM101"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCM101"
Private Const SCREEN_ID = "ACCM101"
Private Const TITLE_NAME = "เมนูหลัก"

Private Const MENU_NAME_0 = "ระบบงบประมาณ"
Private Const MENU_NAME_1 = "ข้อมูลหลัก"
Private Const MENU_NAME_2 = "ส่วนกลาง"

Private Const CONST_TAB0 = gA1_FORM_MENU_TAB0_CODE
Private Const CONST_TAB1 = gA1_FORM_MENU_TAB1_CODE
Private Const CONST_TAB2 = gA1_FORM_MENU_TAB2_CODE

Private Enum eMnu
   mnuSearchBudget = 0
   mnuSearchF101
   mnuF101
   mnuReserve
   mnuSearchF128
   mnuF128
   mnuCutOffMoney
   mnuTransfer
   mnuMakeVoucher
   mnuTransferToCenterMidYear
   mnuBindingBudget
   mnuTransferToCenter
   mnuSearch
   mnuReport
End Enum

Private Enum MasterMnu
   mnuExpense = 0
   mnuGroupAccountforReport
   mnuVat
   mnuExpenseGroup
   mnuFormConfig
End Enum

Private Enum CenterMnu
   mnuYearlyBudget = 1
   mnuCenterBudget
   mnuSrhBranchBudget
   mnuBranchBudget
   mnuEstimate
   mnuYearlyPlanUse
   mnuYearlyPlanRx
   mnuReturnBudgetDetail
   mnuYearlyTransfer
   mnuReport
   mnuAdjustBankBalance
End Enum

Private mBUDGET_EQUIP_TYPE As String
Private WithEvents frmWarning As frmACCS185
Attribute frmWarning.VB_VarHelpID = -1

Private mHasWarning As Boolean

Public Sub SetHasWarning(pVal As Boolean)
   On Error GoTo ErrHandle

   cmdWarning.Visible = pVal

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetHasWarning")
   Err.Raise gErrhandler.LastErrNo, "SetHasWarning", gErrhandler.LastErrMsg
End Sub

Public Property Let P_HAS_WARNING(pVal As Boolean)
   mHasWarning = pVal
End Property

Private Sub cmdEnd_Click()
   On Error GoTo ErrHandle
   Me.Hide
   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdEnd_Click")
   Err.Raise gErrhandler.LastErrNo, "cmdEnd_Click", gErrhandler.LastErrMsg
End Sub

Private Sub cmdExit_Click()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Me.Hide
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

Private Sub cmdCenter_Click(Index As Integer)
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Select Case Index
      Case CenterMnu.mnuYearlyBudget
         Call Openform_Child(frmACCS130, frmMain.hWnd, True)
      Case CenterMnu.mnuCenterBudget
         Call Openform_Child(frmACCS131, frmMain.hWnd, True)
      Case CenterMnu.mnuSrhBranchBudget
         Call Openform_Child(frmACCS132, frmMain.hWnd, True)
      Case CenterMnu.mnuBranchBudget
         Call Openform_Child(frmACCS133, frmMain.hWnd, True)
      Case CenterMnu.mnuEstimate
         Call Openform_Child(frmACCS134, frmMain.hWnd, True)
      Case CenterMnu.mnuYearlyPlanUse
         Call Openform_Child(frmACCS135, frmMain.hWnd, True)
      Case CenterMnu.mnuYearlyPlanRx
         Call Openform_Child(frmACCS136, frmMain.hWnd, True)
      Case CenterMnu.mnuReturnBudgetDetail
         Call Openform_Child(frmACCS137, frmMain.hWnd, True)
      Case CenterMnu.mnuYearlyTransfer
         Call Openform_Child(frmACCS138, frmMain.hWnd, True)
      Case CenterMnu.mnuReport 'รายงานส่วนกลาง
         Call Openform_Child(frmACCS183, frmMain.hWnd, True)
      Case CenterMnu.mnuAdjustBankBalance
        Call Openform_Child(frmACCS191, frmMain.hWnd, True)
   End Select

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCenter_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdChangePWD_Click()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Screen.MousePointer = vbDefault
   frmChangePassword.TempUser = ""
   frmChangePassword.Show vbModal

BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdChangePWD_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExitProgram_Click()
   On Error GoTo ErrHandle
   If Not MsgBox_UnloadProgram Then GoTo BEFORE_EXIT
   Call DisConnect(gSaSc)
   Unload frmMain
   Unload Me
   Call TerminateMain

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExitProgram_Click")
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
   Call gErrhandler.LogError(MODULE_NAME, "cmdLogOut_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdMaster_Click(Index As Integer)
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Select Case Index
      Case 0  ' ข้อมูลรายการค่าใช้จ่าย (เงินโอนขายบิล)
         Call Openform_Child(frmACCS180, frmMain.hWnd, True)
      Case 1  ' ข้อมูลกลุ่มบัญชีสำหรับรายงาน
         Call Openform_Child(frmACCS181, frmMain.hWnd, True)
      Case 2  ' ภาษีหัก ณ ที่จ่าย
         Call Openform_Child(frmACCS182, frmMain.hWnd, True)
      Case 3  ' ข้อมูลประเภทค่าใช้จ่าย
         Call Openform_Child(frmACCS187, frmMain.hWnd, True)
      Case 4  ' กำหนดค่าแบบพิมพ์ / รายงาน
         Call Openform_Child(frmACCS188, frmMain.hWnd, True)
   End Select

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdMaster_Click")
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
      Case eMnu.mnuSearchBudget
         Call Openform_Child(frmACCS101, frmMain.hWnd, True)
      Case eMnu.mnuSearchF101
         Call Openform_Child(frmACCS102, frmMain.hWnd, True)
      Case eMnu.mnuF101
         Call Openform_Child(frmACCS103, frmMain.hWnd, True)
      Case eMnu.mnuReserve
         Call Openform_Child(frmACCS104, frmMain.hWnd, True)
      Case eMnu.mnuSearchF128
         Call Openform_Child(frmACCS105, frmMain.hWnd, True)
      Case eMnu.mnuF128
         Call Openform_Child(frmACCS106, frmMain.hWnd, True)
      Case eMnu.mnuCutOffMoney
         Call Openform_Child(frmACCS107, frmMain.hWnd, True)
      Case eMnu.mnuTransfer
         Call Openform_Child(frmACCS108_n, frmMain.hWnd, True)
      Case eMnu.mnuMakeVoucher
         Call Openform_Child(frmACCS109, frmMain.hWnd, True)
      Case eMnu.mnuTransferToCenterMidYear
         Call Openform_Child(frmACCS110, frmMain.hWnd, True)
      Case eMnu.mnuBindingBudget
         Call Openform_Child(frmACCS111, frmMain.hWnd, True)
      Case eMnu.mnuTransferToCenter
         Call Openform_Child(frmACCS112, frmMain.hWnd, True)
      Case eMnu.mnuSearch
         Call Openform_Child(frmACCM102, frmMain.hWnd, True)
      Case eMnu.mnuReport
         Call Openform_Child(frmACCS160, frmMain.hWnd, True)
      Case 15
         Call Openform_Child(frmACCS190, frmMain.hWnd, True)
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

Private Sub cmdClose_Click()
   On Error GoTo ErrHandle

   End
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdClose_Click")
   Err.Raise gErrhandler.LastErrNo, "cmdClose_Click", gErrhandler.LastErrMsg
End Sub

Private Sub cmdWarning_Click()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   mHasWarning = False
   
   Set frmWarning = New frmACCS185
   
   Load frmWarning
   frmWarning.P_FORM_MAIN_MENU = True
   Call Openform_Child(frmWarning, frmMain.hWnd, True)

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

Private Sub Command1_Click()
   Unload Me
End Sub

Private Sub Form_Activate()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   frmMain.lblScreenName.Caption = TITLE_NAME
   frmMain.cStatusBar1.FormNo = SCREEN_ID
   Call SetTab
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

Private Sub Set_TabMenu()
   On Error GoTo ErrHandle

   With stbMainMenu
      Call .AddMenu(MENU_NAME_0)
      Call .AddMenu(MENU_NAME_1)
      Call .AddMenu(MENU_NAME_2)
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Set_TabMenu")
   Err.Raise gErrhandler.LastErrNo, "Set_TabMenu", gErrhandler.LastErrMsg
End Sub

Private Sub SetTab()
   On Error GoTo ErrHandle

   stbMainMenu.DrawImage
   stbMainMenu.Left = 60
   fraMain(0).Top = 350
   fraMain(0).Left = 60
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTab")
   Err.Raise gErrhandler.LastErrNo, "SetTab", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Load()
   On Error GoTo ErrHandle
   Dim i As Long
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   cmdMenu(0).tag = "ACCS101"
   cmdMenu(1).tag = "ACCS102"
   cmdMenu(2).tag = "ACCS103"
   cmdMenu(3).tag = "ACCS104"
   cmdMenu(4).tag = "ACCS105"
   cmdMenu(5).tag = "ACCS106"
   cmdMenu(6).tag = "ACCS107"
   cmdMenu(7).tag = "ACCS108"
   cmdMenu(8).tag = "ACCS109"
   cmdMenu(9).tag = "ACCS110"
   cmdMenu(10).tag = "ACCS111"
   cmdMenu(11).tag = "ACCS112"
   cmdMenu(eMnu.mnuSearch).tag = "ACCM102"
   cmdMenu(eMnu.mnuReport).tag = "ACCS160"
   cmdMenu(15).tag = "ACCS190"
   Call SetTagPermission(Me, CONST_TAB0, True)
      
   cmdMaster(0).tag = "ACCS180"
   cmdMaster(1).tag = "ACCS181"
   cmdMaster(2).tag = "ACCS182"
   cmdMaster(3).tag = "ACCS187"
   cmdMaster(4).tag = "ACCS188"
   Call SetTagPermission(Me, CONST_TAB1, True)
   
   cmdCenter(CenterMnu.mnuYearlyBudget).tag = "ACCS130"
   cmdCenter(CenterMnu.mnuCenterBudget).tag = "ACCS131"
   cmdCenter(CenterMnu.mnuSrhBranchBudget).tag = "ACCS132"
   cmdCenter(CenterMnu.mnuBranchBudget).tag = "ACCS133"
   cmdCenter(CenterMnu.mnuEstimate).tag = "ACCS134"
   cmdCenter(CenterMnu.mnuYearlyPlanUse).tag = "ACCS135"
   cmdCenter(CenterMnu.mnuYearlyPlanRx).tag = "ACCS136"
   cmdCenter(CenterMnu.mnuReturnBudgetDetail).tag = "ACCS137"
   cmdCenter(CenterMnu.mnuYearlyTransfer).tag = "ACCS138"
   cmdCenter(CenterMnu.mnuReport).tag = "ACCS183"
   cmdCenter(CenterMnu.mnuAdjustBankBalance).tag = "ACCS191"
   Call SetTagPermission(Me, CONST_TAB2, True)

   Call InitForm_Style(Me, True, True)
   Call Set_TabMenu
   stbMainMenu.ShowMenu
   Call mLock.UnlockUI
   
   Dim TabIndex As Integer
   
   TabIndex = 0
   'SetTabIndex
   '--- Budget System Tab
   For i = cmdMenu.LBound To cmdMenu.UBound
      cmdMenu(i).TabIndex = TabIndex
      TabIndex = TabIndex + 1
   Next i
   
   '--- Master Tab
   For i = cmdMaster.LBound To cmdMaster.UBound
      cmdMaster(i).TabIndex = TabIndex
      TabIndex = TabIndex + 1
   Next i
   
   '--- Center Tab
   For i = cmdCenter.LBound To cmdCenter.UBound
      cmdCenter(i).TabIndex = TabIndex
      TabIndex = TabIndex + 1
   Next i
   
   cmdChangePWD.TabIndex = TabIndex
   TabIndex = TabIndex + 1
   cmdLogout.TabIndex = TabIndex
   TabIndex = TabIndex + 1
   cmdExitProgram.TabIndex = TabIndex

   stbMainMenu.Selected(0) = True
   
   For i = 0 To fraMain.count - 1
      fraMain(i).BackColor = COLOR_TAB_PANEL
   Next i
   
   lblExpire.Caption = glblExpire
   
   cmdWarning.Visible = True
   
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
   Call stbMainMenu.UsrTabTerminate_EX
   Set mLock = Nothing
   Set frmACCM101 = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub

Private Sub frmWarning_UnloadForm()
   On Error GoTo ErrHandle

   Set frmWarning = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "frmWarning_UnloadForm")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub stbMainMenu_Click(Index As Integer)
   On Error GoTo ErrHandle
   Dim iX As Integer
    
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   For iX = 0 To 2
      fraMain(iX).Visible = CBool(iX = Index)
      fraMain(iX).Left = 60
      fraMain(iX).Top = 350
      fraMain(iX).Width = 11600
      fraMain(iX).Height = 6150
   Next
         
   '   frmMain.lblBudEquipType = gCurrBudgetEquipDesc
   
   Select Case Index
      Case 0
         frmMain.lblScreenName.Caption = TITLE_NAME
         frmMain.cStatusBar1.FormNo = CONST_TAB0
      Case 1
         frmMain.lblScreenName.Caption = "เมนู" & MENU_NAME_1
         frmMain.cStatusBar1.FormNo = CONST_TAB1
      Case 2
         frmMain.lblScreenName.Caption = "เมนู" & MENU_NAME_2
         frmMain.cStatusBar1.FormNo = CONST_TAB2
   End Select
   
   Call stbMainMenu.ZOrder(1)
    
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "stbMainMenu_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
