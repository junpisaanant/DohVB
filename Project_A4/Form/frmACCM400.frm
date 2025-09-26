VERSION 5.00
Object = "{29961412-F89C-4F6C-8F23-EC11A54A81F5}#2.0#0"; "EMS_Control.ocx"
Begin VB.Form frmACCM400 
   BackColor       =   &H80000014&
   BorderStyle     =   0  'None
   ClientHeight    =   9495
   ClientLeft      =   690
   ClientTop       =   330
   ClientWidth     =   12120
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   9495
   ScaleWidth      =   12120
   ShowInTaskbar   =   0   'False
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   9435
      Left            =   0
      TabIndex        =   21
      Top             =   0
      Width           =   11955
      Begin VB.Frame fraMain 
         BackColor       =   &H00E8EFE0&
         Height          =   5175
         Index           =   0
         Left            =   330
         TabIndex        =   22
         Top             =   660
         Width           =   10950
         Begin VB.CommandButton cmdMenu 
            Caption         =   "การตรวจสอบครุภัณฑ์สำรวจประจำปี"
            Height          =   510
            Index           =   9
            Left            =   5940
            TabIndex        =   5
            Top             =   1260
            Width           =   3615
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "การตรวจสอบครุภัณฑ์สำนักงานประจำปี"
            Height          =   510
            Index           =   8
            Left            =   2025
            TabIndex        =   4
            Top             =   3660
            Width           =   3615
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "ปรับปรุงสินทรัพย์"
            Height          =   510
            Index           =   2
            Left            =   2025
            TabIndex        =   2
            Top             =   2475
            Width           =   3615
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "สรุปบัญชีค่าเสื่อมราคาสินทรัพย์ประจำเดือน"
            Height          =   510
            Index           =   4
            Left            =   5940
            TabIndex        =   6
            Top             =   1845
            Width           =   3615
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "ยืนยันปรับปรุงสินทรัพย์"
            Height          =   510
            Index           =   3
            Left            =   2025
            TabIndex        =   3
            Top             =   3060
            Width           =   3615
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "สืบค้น"
            Height          =   510
            Index           =   6
            Left            =   5940
            TabIndex        =   8
            Top             =   3060
            Width           =   3615
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "รายงาน"
            Height          =   510
            Index           =   7
            Left            =   5940
            TabIndex        =   9
            Top             =   3660
            Width           =   3615
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "สรุปบัญชีสินทรัพย์ประจำปี"
            Height          =   510
            Index           =   5
            Left            =   5940
            TabIndex        =   7
            Top             =   2475
            Width           =   3615
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "ตัดทะเบียนคุมสินทรัพย์"
            Height          =   510
            Index           =   1
            Left            =   2025
            TabIndex        =   1
            Top             =   1845
            Width           =   3615
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "ลงทะเบียนคุมสินทรัพย์"
            Height          =   510
            Index           =   0
            Left            =   2025
            TabIndex        =   0
            Top             =   1260
            Width           =   3615
         End
      End
      Begin VB.Frame fraMain 
         BackColor       =   &H00E8EFE0&
         Height          =   5715
         Index           =   1
         Left            =   0
         TabIndex        =   23
         Top             =   615
         Width           =   10005
         Begin VB.CommandButton cmdMaster 
            Caption         =   "ข้อมูลประเภท ครุภัณฑ์สำรวจ"
            Height          =   495
            Index           =   5
            Left            =   3990
            TabIndex        =   12
            Top             =   1460
            Width           =   3615
         End
         Begin VB.CommandButton cmdMaster 
            Caption         =   "ข้อมูลครุภัณฑ์สำรวจ"
            Height          =   495
            Index           =   6
            Left            =   3990
            TabIndex        =   13
            Top             =   2010
            Width           =   3615
         End
         Begin VB.CommandButton cmdMaster 
            Caption         =   "ข้อมูลรายละเอียดครุภัณฑ์เครื่องใช้สำนักงาน"
            Height          =   495
            Index           =   4
            Left            =   3990
            TabIndex        =   16
            Top             =   3720
            Width           =   3615
         End
         Begin VB.CommandButton cmdMaster 
            Caption         =   "ข้อมูลยี่ห้อครุภัณฑ์"
            Height          =   495
            Index           =   3
            Left            =   3990
            TabIndex        =   15
            Top             =   3150
            Width           =   3615
         End
         Begin VB.CommandButton cmdMaster 
            Caption         =   "ข้อมูลครุภัณฑ์เครื่องใช้สำนักงาน"
            Height          =   495
            Index           =   1
            Left            =   3990
            TabIndex        =   11
            Top             =   920
            Width           =   3615
         End
         Begin VB.CommandButton cmdClose 
            Caption         =   "ออกจากระบบ"
            Height          =   495
            Left            =   540
            TabIndex        =   26
            Top             =   4260
            Visible         =   0   'False
            Width           =   3615
         End
         Begin VB.CommandButton cmdStatus 
            Caption         =   "ข้อมูลรหัสสภาพ"
            Height          =   495
            Left            =   540
            TabIndex        =   25
            Top             =   4860
            Visible         =   0   'False
            Width           =   3615
         End
         Begin VB.CommandButton Command1 
            Caption         =   "กลับเมนูหลัก"
            Height          =   495
            Left            =   5640
            TabIndex        =   24
            Top             =   4260
            Visible         =   0   'False
            Width           =   3615
         End
         Begin VB.CommandButton cmdMaster 
            Caption         =   "ข้อมูลประเภทครุภัณฑ์ กลุ่มเครื่องใช้สำนักงาน"
            Height          =   495
            Index           =   0
            Left            =   3992
            TabIndex        =   10
            Top             =   360
            Width           =   3615
         End
         Begin VB.CommandButton cmdMaster 
            Caption         =   "ข้อมูลประเภทครุภัณฑ์ กลุ่มอาคารสถานที่"
            Height          =   495
            Index           =   2
            Left            =   3990
            TabIndex        =   14
            Top             =   2580
            Width           =   3615
         End
      End
      Begin VB.CommandButton CmdChangePWD 
         Caption         =   "เปลี่ยนรหัสผ่าน"
         Height          =   435
         Left            =   30
         TabIndex        =   17
         Top             =   6540
         Width           =   1575
      End
      Begin VB.CommandButton Command2 
         Caption         =   "ออกจากระบบ"
         Height          =   435
         Left            =   1680
         TabIndex        =   18
         Top             =   6540
         Width           =   1575
      End
      Begin VB.CommandButton cmdExitProgram 
         Caption         =   "จบโปรแกรม"
         Height          =   435
         Left            =   9840
         TabIndex        =   19
         Top             =   6540
         Width           =   1575
      End
      Begin EMS_Control.SmartTab stbMainMenu 
         Height          =   450
         Left            =   120
         TabIndex        =   20
         Top             =   0
         Width           =   8010
         _ExtentX        =   14129
         _ExtentY        =   794
         CaptionColor    =   4210752
         BeginProperty CaptionFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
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
         Left            =   3420
         TabIndex        =   27
         Top             =   6615
         Width           =   6285
      End
   End
End
Attribute VB_Name = "frmACCM400"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCM400"
Private Const SCREEN_ID = "ACCM400"
Private Const TITLE_NAME = "เมนูหลัก"

Private Const MENU_NAME_0 = "ระบบสินทรัพย์"
Private Const MENU_NAME_1 = "ข้อมูลหลัก"

Private Const CONST_TAB0 = "ACCM401-0"
Private Const CONST_TAB1 = "ACCM401-1"

Private Enum eMnu
   mnuRegisterEsset = 0 'ลงทะเบียนสินทรัพย์
   mnuCutEsset 'ตัดทะเบียนสินทรัพย์
   mnuRequestAdjEsset 'ปรับปรุงสินทรัพย์
   mnuConfirmAdjEsset 'ยืนยันปรับปรุงสินทรัพย์
   mnuSumAccDevalueEsset ' สรุปค่าเสื่อมราคาสินทรัพย์ ประจำเดือน
   mnuSumAccEsset ' สรุปสินทรัพย์ ประจำปี
   mnuSearch 'สืบค้น
   mnuReport 'รายงาน
   mnuAudit 'การตรวจสอบครุภัณฑ์สำนักงานประจำปี
   mnuAuditSurvey 'การตรวจสอบครุภัณฑ์สำรวจประจำปี
End Enum

Private Enum eMmaster
   mnu_0 = 0
   mnu_1
   mnu_2
   mnu_3
End Enum

Private Enum eMst
   mst_0 = 0
   mst_1
End Enum

Private Sub cmdExample_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Select Case Index
      Case 0 'Transaction Screen
         'Call Openform_Child(frmEMSS101, frmMain.hwnd, True)
      Case 1 'Master Screen
         'Call Openform_Child(frmEMSS113, frmMain.hwnd, True)
   End Select

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdExample_Click")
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
      Case eMnu.mnuRegisterEsset
         Call Openform_Child(frmACCM401, frmMain.hWnd, True)
      Case eMnu.mnuCutEsset
         Call Openform_Child(frmACCM402, frmMain.hWnd, True)
      Case eMnu.mnuRequestAdjEsset
         Call Openform_Child(frmACCM403, frmMain.hWnd, True)
      Case eMnu.mnuConfirmAdjEsset
         Call Openform_Child(frmACCM404, frmMain.hWnd, True)
      Case eMnu.mnuSumAccDevalueEsset
         Call Openform_Child(frmACCM405, frmMain.hWnd, True)
      Case eMnu.mnuSumAccEsset
         Call Openform_Child(frmACCM406, frmMain.hWnd, True)
      Case eMnu.mnuSearch
         Call Openform_Child(frmACCM407, frmMain.hWnd, True)
      Case eMnu.mnuReport
         Call Openform_Child(frmACCM408, frmMain.hWnd, True)
      Case eMnu.mnuAudit
         Call Openform_Child(frmACCS427, frmMain.hWnd, True)
      Case eMnu.mnuAuditSurvey
         Call Openform_Child(frmACCS443, frmMain.hWnd, True)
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
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Select Case Index
      Case eMst.mst_0  ' ข้อมูลประเภทครุภัณฑ์ กลุ่มเครื่องใช้สำนักงาน
         Call Openform_Child(frmACCS424, frmMain.hWnd, True)
      Case 1 'ข้อมูลครุภัณฑ์ เครื่องใช้สำนักงาน
         Call Openform_Child(frmACCS425, frmMain.hWnd, True)
      Case 2 'ข้อมูลประเภทครุภัณฑ์ กลุ่มอาคารสถานที่
         Call Openform_Child(frmACCS426, frmMain.hWnd, True)
      Case 3 'ข้อมูลยี่ห้อครุภัณฑ์
         Call Openform_Child(frmACCS435, frmMain.hWnd, True)
      Case 4 'ข้อมูลยี่ห้อครุภัณฑ์ เครื่องใช้สำนักงาน
         Call Openform_Child(frmACCS437, frmMain.hWnd, True)
      Case 5 'ข้อมูลประเภท ครุภัณฑ์สำรวจ
         Call Openform_Child(frmACCS423, frmMain.hWnd, True)
      Case 6 'ข้อมูลครุภัณฑ์สำรวจ
         Call Openform_Child(frmACCS422, frmMain.hWnd, True)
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

Private Sub cmdCenter_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Select Case Index
      Case 0  ' ข้อมูลประเภทค่าใช้จ่าย (เงินโอนขายบิล)
         'Call Openform_Child(frmACCS101, frmMain.hwnd, True)
      Case 1  ' ข้อมูลกลุ่มบัญชีสำหรับรายงาน
         'Call Openform_Child(frmACCM102, frmMain.hwnd, True)
   End Select

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCenter_Click")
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
   fraMain(0).Top = 350
   fraMain(0).Left = 60
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTab")
   Err.Raise gErrhandler.LastErrNo, "SetTab", gErrhandler.LastErrMsg
End Sub

Private Sub Command2_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

  If Not modUtil.logOut Then GoTo BEFORE_EXIT
   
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

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If

   gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code
   gCurrBudgetEquipDesc = gBudgetEquipType.NonGov_Desc
   gCurrBudgetType = gBudgetType.NonGov_Code
   gCurrBudgetDesc = gBudgetType.NonGov_Desc
   gSelectBudget = gBudgetType.NonGov_Code

   Call SetButton
   
   cmdMenu(mnuRegisterEsset).tag = "ACCM401"
   cmdMenu(mnuCutEsset).tag = "ACCM402"
   cmdMenu(mnuRequestAdjEsset).tag = "ACCM403"
   cmdMenu(mnuConfirmAdjEsset).tag = "ACCM404"
   cmdMenu(mnuSumAccDevalueEsset).tag = "ACCM405"
   cmdMenu(mnuSumAccEsset).tag = "ACCM406"
   cmdMenu(mnuSearch).tag = "ACCM407"
   cmdMenu(mnuReport).tag = "ACCM408"
   cmdMenu(mnuAudit).tag = "ACCS427"
   cmdMenu(mnuAuditSurvey).tag = "ACCS443"
   
   Call SetTagPermission(Me, "ACCF400", True)
  
   Me.tag = SCREEN_ID
   cmdMaster(eMmaster.mnu_0).tag = "ACCS424"
   cmdMaster(eMmaster.mnu_1).tag = "ACCS425"
   cmdMaster(eMmaster.mnu_2).tag = "ACCS426"
   cmdMaster(5).tag = "ACCS423"
   cmdMaster(6).tag = "ACCS422"
  
   Call InitForm_Style(Me, True, True)
   Call Set_TabMenu
   stbMainMenu.ShowMenu
   Call mLock.UnlockUI
   stbMainMenu.Selected(0) = True
   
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

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Call stbMainMenu.UsrTabTerminate_EX
   Set mLock = Nothing
   Set frmACCM400 = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub

Private Sub stbMainMenu_Click(Index As Integer)
On Error GoTo ErrHandle
Dim iX As Integer
    
    If Not mLock.LockUI Then
        Exit Sub
    End If
   
   For iX = 0 To 1
      fraMain(iX).Visible = CBool(iX = Index)
      fraMain(iX).Left = 60
      fraMain(iX).Top = 350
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

Private Sub SetButton()
On Error GoTo ErrHandle

   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetButton")
   Err.Raise gErrhandler.LastErrNo, "SetButton", gErrhandler.LastErrMsg
End Sub

Private Sub CmdChangePWD_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Screen.MousePointer = vbDefault
   frmChangePassword.show vbModal
   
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

Private Sub Command1_Click()
On Error GoTo ErrHandle
    If Not mLock.LockUI Then
        Exit Sub
    End If

   '   Call Openform_Child(frmACCM103, frmMain.hwnd, True)
    Unload Me
    mLock.UnlockUI
    Exit Sub
    
ErrHandle:
    mLock.UnlockUI
    Call gErrhandler.LogError(MODULE_NAME, "Command1_Click")
    MsgBox gErrhandler.LastErrMsg
    If Not gErrhandler.WriteErrorStackTrace() Then
        MsgBox gErrhandler.ErrorStack
    End If
End Sub

