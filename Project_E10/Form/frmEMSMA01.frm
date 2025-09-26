VERSION 5.00
Object = "{29961412-F89C-4F6C-8F23-EC11A54A81F5}#2.0#0"; "EMS_Control.ocx"
Begin VB.Form frmEMSMA01 
   BackColor       =   &H80000014&
   BorderStyle     =   0  'None
   ClientHeight    =   8040
   ClientLeft      =   690
   ClientTop       =   330
   ClientWidth     =   12120
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   8040
   ScaleWidth      =   12120
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton cmdLogOut 
      Caption         =   "ออกจากระบบ"
      Height          =   435
      Left            =   1800
      TabIndex        =   25
      Top             =   6585
      Width           =   1575
   End
   Begin VB.CommandButton CmdChangePWD 
      Caption         =   "เปลี่ยนรหัสผ่าน"
      Height          =   435
      Left            =   100
      TabIndex        =   2
      Top             =   6585
      Width           =   1575
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   7845
      Left            =   0
      TabIndex        =   6
      Top             =   60
      Width           =   11955
      Begin VB.Frame fraMain 
         BackColor       =   &H00F1E0CD&
         Height          =   6015
         Index           =   0
         Left            =   60
         TabIndex        =   7
         Top             =   350
         Width           =   11505
         Begin VB.CommandButton cmdMenu 
            Caption         =   "บันทึกบัญชีเปรียบเทียบราคา (พ.1-22)"
            Height          =   565
            Index           =   3
            Left            =   1560
            TabIndex        =   16
            Top             =   2850
            Width           =   4100
         End
         Begin VB.CommandButton cmdWarning 
            BackColor       =   &H00C0FFFF&
            Caption         =   "แสดงรายการงานค้างดำเนินการ "
            Height          =   495
            Left            =   8730
            MaskColor       =   &H00C0E0FF&
            Style           =   1  'Graphical
            TabIndex        =   24
            Top             =   5460
            Width           =   2625
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "การปรับยอดคงเหลือ"
            Height          =   565
            Index           =   6
            Left            =   5900
            TabIndex        =   19
            Top             =   960
            Width           =   4100
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "ตรวจสอบวัสดุสำนักงานประจำปี"
            Height          =   565
            Index           =   8
            Left            =   5900
            TabIndex        =   21
            Top             =   2220
            Width           =   4100
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "การสรุปวัสดุสำนักงานประจำงวด"
            Height          =   565
            Index           =   7
            Left            =   5900
            TabIndex        =   20
            Top             =   1590
            Width           =   4100
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "การตรวจรับพัสดุ (พ.1-28/1)"
            Height          =   565
            Index           =   5
            Left            =   1560
            TabIndex        =   18
            Top             =   4130
            Width           =   4100
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "การสั่งซื้อ / สั่งจ้าง (พ.1-28)"
            Height          =   565
            Index           =   4
            Left            =   1560
            TabIndex        =   17
            Top             =   3480
            Width           =   4100
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "การขอจัดซื้อ / จ้างภายในหน่วยงาน (พ.1-01)"
            Height          =   565
            Index           =   2
            Left            =   1560
            TabIndex        =   15
            Top             =   2220
            Width           =   4100
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "การจ่ายพัสดุ"
            Height          =   565
            Index           =   1
            Left            =   1560
            TabIndex        =   14
            Top             =   1590
            Width           =   4100
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "ใบเบิก-จ่ายพัสดุ (พ.1-02)"
            Height          =   565
            Index           =   0
            Left            =   1560
            TabIndex        =   13
            Top             =   960
            Width           =   4100
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "รายงาน"
            Height          =   565
            Index           =   10
            Left            =   5900
            TabIndex        =   23
            Top             =   3480
            Width           =   4100
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "สืบค้น"
            Height          =   565
            Index           =   9
            Left            =   5900
            TabIndex        =   22
            Top             =   2850
            Width           =   4100
         End
         Begin VB.Label Label1 
            BackColor       =   &H00F1E0CD&
            Caption         =   "ใช้สำหรับเงินทุนหมุนเวียน"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   18
               Charset         =   222
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   525
            Left            =   3660
            TabIndex        =   26
            Top             =   270
            Width           =   3885
         End
      End
      Begin VB.Frame fraMain 
         BackColor       =   &H00E4EBFC&
         Height          =   5940
         Index           =   1
         Left            =   1710
         TabIndex        =   8
         Top             =   510
         Width           =   10170
         Begin VB.CommandButton cmdMaster 
            Caption         =   "ข้อมูลยี่ห้อวัสดุสำนักงาน"
            Height          =   565
            Index           =   2
            Left            =   3870
            TabIndex        =   12
            Top             =   1920
            Width           =   4100
         End
         Begin VB.CommandButton cmdClose 
            Caption         =   "ออกจากระบบ"
            Height          =   495
            Left            =   540
            TabIndex        =   11
            Top             =   4260
            Visible         =   0   'False
            Width           =   3615
         End
         Begin VB.CommandButton cmdStatus 
            Caption         =   "ข้อมูลรหัสสภาพ"
            Height          =   495
            Left            =   600
            TabIndex        =   10
            Top             =   4860
            Visible         =   0   'False
            Width           =   3615
         End
         Begin VB.CommandButton Command1 
            Caption         =   "กลับเมนูหลัก"
            Height          =   495
            Left            =   5640
            TabIndex        =   9
            Top             =   3720
            Visible         =   0   'False
            Width           =   3615
         End
         Begin VB.CommandButton cmdMaster 
            Caption         =   "ข้อมูลทะเบียนวัสดุสำนักงาน"
            Height          =   565
            Index           =   0
            Left            =   3870
            TabIndex        =   0
            Top             =   720
            Width           =   4100
         End
         Begin VB.CommandButton cmdMaster 
            Caption         =   "ข้อมูลประเภทวัสดุสำนักงาน"
            Height          =   565
            Index           =   1
            Left            =   3870
            TabIndex        =   1
            Top             =   1320
            Width           =   4100
         End
      End
      Begin VB.CommandButton cmdExit 
         Caption         =   "ออกจากระบบ"
         Height          =   495
         Left            =   8850
         TabIndex        =   4
         Top             =   7230
         Visible         =   0   'False
         Width           =   1815
      End
      Begin VB.CommandButton cmdExitProgram 
         Caption         =   "จบโปรแกรม"
         Height          =   435
         Left            =   9855
         TabIndex        =   3
         Top             =   6525
         Width           =   1575
      End
      Begin EMS_Control.SmartTab stbMainMenu 
         Height          =   375
         Left            =   120
         TabIndex        =   5
         Top             =   0
         Width           =   4155
         _ExtentX        =   7329
         _ExtentY        =   661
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
   End
End
Attribute VB_Name = "frmEMSMA01"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
   
Option Explicit
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSMA01"
Private Const SCREEN_ID = "EMSSA01"
Private Const TITLE_NAME = "เมนูหลัก"

Private Const MENU_NAME_0 = "ระบบจัดซื้อวัสดุสำนักงาน"
Private Const MENU_NAME_1 = "ข้อมูลหลัก"

Private Const CONST_TAB0 = "EMSSA01-0"
Private Const CONST_TAB1 = "EMSSA01-1"

Private Enum E10_TRX_SCREEN
   EMSSA11 = 0 'F102
   EMSSA12 'PAY
   EMSSA13 'F101
   EMSSA20 'F122
   EMSSA14 'F128
   EMSSA15 'F128/1
   EMSSA19 'ปรับยอด
   EMSSA17 'สรุปประจำงวด
   EMSSA18 'สรุปประจำปี

   E10_SEARCH 'ค้นหา
   E10_REPORT 'รายงาน
End Enum

Private WithEvents frmA11 As frmEMSSA11
Attribute frmA11.VB_VarHelpID = -1
Private WithEvents frmA12 As frmEMSSA12
Attribute frmA12.VB_VarHelpID = -1
Private WithEvents frmA13 As frmEMSSA13
Attribute frmA13.VB_VarHelpID = -1
Private WithEvents frmA14 As frmEMSSA14
Attribute frmA14.VB_VarHelpID = -1
Private WithEvents frmA15 As frmEMSSA15
Attribute frmA15.VB_VarHelpID = -1
Private WithEvents frmA17 As frmEMSSA17
Attribute frmA17.VB_VarHelpID = -1
Private WithEvents frmA18 As frmEMSSA18
Attribute frmA18.VB_VarHelpID = -1
Private WithEvents frmA19 As frmEMSSA19
Attribute frmA19.VB_VarHelpID = -1
Private WithEvents frmA20 As frmEMSSA20
Attribute frmA20.VB_VarHelpID = -1

Private WithEvents frmMA02 As frmEMSMA02
Attribute frmMA02.VB_VarHelpID = -1
Private WithEvents frmMA03 As frmEMSMA03
Attribute frmMA03.VB_VarHelpID = -1

Private WithEvents frmWarning As frmEMSSA65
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


Private Sub InitCtrlProperty()
On Error GoTo ErrHandle
Dim i As Integer
Dim Index As Integer
   
   For i = cmdMenu.LBound To cmdMenu.UBound
      Call SetCtrlProperty(cmdMenu(i), Index)
   Next i
   
   For i = cmdMaster.LBound To cmdMaster.UBound
      Call SetCtrlProperty(cmdMaster(i), Index)
   Next i
   
   Call SetCtrlProperty(CmdChangePWD, Index)
   Call SetCtrlProperty(cmdLogOut, Index)
   Call SetCtrlProperty(cmdExitProgram, Index)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitCtrlProperty")
   Err.Raise gErrhandler.LastErrNo, "InitCtrlProperty", gErrhandler.LastErrMsg
End Sub

Private Sub cmdLogout_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   modUtil.logOut
       
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdLogOut_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdMenu_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
      Select Case Index
         Case E10_TRX_SCREEN.EMSSA11
            Set frmA11 = New frmEMSSA11
            Call Openform_Child(frmA11, frmMain.hwnd, True)
         Case E10_TRX_SCREEN.EMSSA12
            Set frmA12 = New frmEMSSA12
            Call Openform_Child(frmA12, frmMain.hwnd, True)
         Case E10_TRX_SCREEN.EMSSA13
            Set frmA13 = New frmEMSSA13
            Call Openform_Child(frmA13, frmMain.hwnd, True)
         Case E10_TRX_SCREEN.EMSSA14
            Set frmA14 = New frmEMSSA14
            Call Openform_Child(frmA14, frmMain.hwnd, True)
         Case E10_TRX_SCREEN.EMSSA15
            Set frmA15 = New frmEMSSA15
            Call Openform_Child(frmA15, frmMain.hwnd, True)
         Case E10_TRX_SCREEN.EMSSA17
            Set frmA17 = New frmEMSSA17
            Call Openform_Child(frmA17, frmMain.hwnd, True)
         Case E10_TRX_SCREEN.EMSSA18
            Set frmA18 = New frmEMSSA18
            Call Openform_Child(frmA18, frmMain.hwnd, True)
         Case E10_TRX_SCREEN.EMSSA19
            Set frmA19 = New frmEMSSA19
            Call Openform_Child(frmA19, frmMain.hwnd, True)
         Case E10_TRX_SCREEN.EMSSA20
            Set frmA20 = New frmEMSSA20
            Call Openform_Child(frmA20, frmMain.hwnd, True)
         Case E10_TRX_SCREEN.E10_SEARCH
            Set frmMA02 = New frmEMSMA02
            Call Openform_Child(frmMA02, frmMain.hwnd, True)
         Case E10_TRX_SCREEN.E10_REPORT
            Set frmMA03 = New frmEMSMA03
            Call Openform_Child(frmMA03, frmMain.hwnd, True)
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

Private Sub cmdMaster_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Select Case Index
      Case 0  ' ข้อมูลทะเบียนวัสดุสำนักงาน
         Call Openform_Child(frmEMSSA01, frmMain.hwnd, True)
      Case 1  ' ข้อมูลประเภทวัสดุสำนักงาน
         Call Openform_Child(frmEMSSA03, frmMain.hwnd, True)
      Case 2  ' ข้อมูลยี่ห้อวัสดุสำนักงาน
         Call Openform_Child(frmEMSSA05, frmMain.hwnd, True)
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

Private Sub Set_TabMenu()
On Error GoTo ErrHandle

   With stbMainMenu
      Call .AddMenu(MENU_NAME_0)
      Call .AddMenu(MENU_NAME_1)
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
   fraMain(0).top = 350
   fraMain(0).Left = 60

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTab")
   Err.Raise gErrhandler.LastErrNo, "SetTab", gErrhandler.LastErrMsg
End Sub

Private Sub cmdWarning_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   mHasWarning = False

   Set frmWarning = New frmEMSSA65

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

Private Sub SetTagButton()
On Error GoTo ErrHandle

   cmdMenu(EMSSA11).tag = "EMSSA11" 'ใบเบิก-จ่ายพัสดุ (พ.1-02)
   cmdMenu(EMSSA12).tag = "EMSSA12" 'การจ่ายวัสดุสำนักงาน
   cmdMenu(EMSSA13).tag = "EMSSA13" 'การขอจัดซื้อ / จัดจ้างภายในหน่วยงาน (พ.1-01)
   cmdMenu(EMSSA14).tag = "EMSSA14" 'การสั่งซื้อ / สั่งจ้าง (พ.1-28)
   cmdMenu(EMSSA15).tag = "EMSSA15" 'การตรวจรับพัสดุ (พ.1-28/1)
   cmdMenu(EMSSA17).tag = "EMSSA17" 'การสรุปวัสดุสำนักงานประจำงวด
   cmdMenu(EMSSA18).tag = "EMSSA18" 'ตรวจสอบวัสดุสำนักงานประจำปี
   cmdMenu(EMSSA19).tag = "EMSSA19" 'การปรับยอดคงเหลือ
   cmdMenu(EMSSA20).tag = "EMSSA20" 'สอบราคา

   cmdMenu(E10_SEARCH).tag = "EMSMA02" 'สืบค้น
   cmdMenu(E10_REPORT).tag = "EMSMA03" 'รายงาน

   Call SetTagPermission(Me, CONST_TAB0, True)
   
   cmdMaster(0).tag = "EMSSA01" 'ข้อมูลทะเบียนวัสดุสำนักงาน
   cmdMaster(1).tag = "EMSSA03" 'ข้อมูลประเภทวัสดุสำนักงาน
   cmdMaster(2).tag = "EMSSA05" 'ข้อมูลยี่ห้อวัสดุสำนักงาน
   
   Call SetTagPermission(Me, CONST_TAB1, True)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTagButton")
   Err.Raise gErrhandler.LastErrNo, "SetTagButton", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.lockUI Then
      Exit Sub
   End If
Dim i As Integer

   gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code
   gCurrBudgetEquipDesc = gBudgetEquipType.NonGov_Desc
   gCurrBudgetType = gBudgetType.NonGov_Code
   gCurrBudgetDesc = gBudgetType.NonGov_Desc
   gSelectBudget = gBudgetType.NonGov_Code

   Call SetTagButton
   Call InitForm_Style(Me, True, True)
   Call InitCtrlProperty
   Call Set_TabMenu
   
   stbMainMenu.ShowMenu
   
   Call mLock.UnlockUI
   stbMainMenu.Selected(0) = True
   
   For i = fraMain.LBound To fraMain.UBound
      fraMain(i).BackColor = COLOR_TAB_PANEL
   Next i
 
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
   Set frmEMSMA01 = Nothing
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub

Private Sub frmA11_UnloadForm()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Set frmA11 = Nothing
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "frmA11_UnloadForm")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub frmA12_UnloadForm()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Set frmA12 = Nothing
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "frmA12_UnloadForm")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub frmA13_UnloadForm()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Set frmA13 = Nothing
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "frmA13_UnloadForm")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub frmA14_UnloadForm()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Set frmA14 = Nothing
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "frmA14_UnloadForm")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub frmA15_UnloadForm()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Set frmA15 = Nothing
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "frmA15_UnloadForm")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub frmA17_UnloadForm()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Set frmA17 = Nothing

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "frmA17_UnloadForm")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub frmA18_UnloadForm()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Set frmA18 = Nothing

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "frmA18_UnloadForm")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub frmA19_UnloadForm()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Set frmA19 = Nothing

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "frmA19_UnloadForm")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub frmA20_UnloadForm()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Set frmA20 = Nothing

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "frmA20_UnloadForm")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub frmMA02_UnloadForm()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Set frmMA02 = Nothing

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "frmMA02_UnloadForm")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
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

Private Sub stbMainMenu_Click(Index As Integer)
On Error GoTo ErrHandle
Dim iX As Integer

    If Not mLock.lockUI Then
        Exit Sub
    End If

   For iX = 0 To 1
      fraMain(iX).Visible = CBool(iX = Index)
      fraMain(iX).Left = 60
      fraMain(iX).top = 350
      fraMain(iX).Width = 11600
      fraMain(iX).Height = 6150
   Next

   frmMain.lblBudEquipType = gCurrBudgetEquipDesc

   Select Case Index
      Case 0
         frmMain.lblScreenName.Caption = TITLE_NAME
      Case 1
         frmMain.lblScreenName.Caption = "เมนู" & MENU_NAME_1
   End Select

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
   If Not mLock.lockUI Then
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

Private Sub cmdExitProgram_Click()
On Error GoTo ErrHandle

   If Not MsgBox_UnloadProgram Then GoTo BEFORE_EXIT
   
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

Private Sub cmdClose_Click()
On Error GoTo ErrHandle

   End
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdClose_Click")
   Err.Raise gErrhandler.LastErrNo, "cmdClose_Click", gErrhandler.LastErrMsg
End Sub



