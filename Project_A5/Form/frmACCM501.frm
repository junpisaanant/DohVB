VERSION 5.00
Object = "{29961412-F89C-4F6C-8F23-EC11A54A81F5}#2.0#0"; "EMS_Control.ocx"
Begin VB.Form frmACCM501 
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
      Height          =   7245
      Left            =   0
      TabIndex        =   22
      Top             =   60
      Width           =   11955
      Begin VB.CommandButton CmdChangePWD 
         Caption         =   "เปลี่ยนรหัสผ่าน"
         Height          =   435
         Left            =   90
         TabIndex        =   17
         Top             =   6540
         Width           =   1575
      End
      Begin VB.CommandButton cmdLogout 
         Caption         =   "ออกจากระบบ"
         Height          =   435
         Left            =   1755
         TabIndex        =   18
         Top             =   6540
         Width           =   1575
      End
      Begin VB.CommandButton cmdExitProgram 
         Caption         =   "จบโปรแกรม"
         Height          =   435
         Left            =   10020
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
      Begin VB.Frame fraMain 
         BackColor       =   &H00E8EFE0&
         Height          =   6100
         Index           =   2
         Left            =   60
         TabIndex        =   21
         Top             =   350
         Width           =   11600
         Begin VB.CommandButton cmdData 
            Caption         =   "ข้อมูลชื่อรายงานที่ใช้ในการแสดงงบ"
            Height          =   495
            Index           =   7
            Left            =   4020
            TabIndex        =   14
            Top             =   3450
            Width           =   4100
         End
         Begin VB.CommandButton cmdData 
            Caption         =   "ข้อมูลรหัสบัญชี GFMIS"
            Height          =   495
            Index           =   0
            Left            =   4010
            TabIndex        =   9
            Top             =   450
            Width           =   4100
         End
         Begin VB.CommandButton cmdData 
            Caption         =   "ข้อมูลผังบัญชี"
            Height          =   495
            Index           =   1
            Left            =   4010
            TabIndex        =   10
            Top             =   1050
            Width           =   4100
         End
         Begin VB.CommandButton cmdData 
            Caption         =   "ข้อมูลประเภทรายรับ "
            Height          =   495
            Index           =   2
            Left            =   4010
            TabIndex        =   11
            Top             =   1680
            Width           =   4100
         End
         Begin VB.CommandButton Command2 
            Caption         =   "ข้อมูลรหัสสภาพ"
            Height          =   495
            Left            =   600
            TabIndex        =   24
            Top             =   5340
            Visible         =   0   'False
            Width           =   3615
         End
         Begin VB.CommandButton cmdData 
            Caption         =   "ข้อมูลธนาคาร"
            Height          =   495
            Index           =   3
            Left            =   4020
            TabIndex        =   12
            Top             =   2250
            Width           =   4100
         End
         Begin VB.CommandButton cmdData 
            Caption         =   "ข้อมูลสมุดบัญชีเงินฝากธนาคาร"
            Height          =   495
            Index           =   4
            Left            =   4020
            TabIndex        =   13
            Top             =   2850
            Width           =   4100
         End
         Begin VB.CommandButton cmdData 
            Caption         =   "ข้อมูลประเภทรายการที่ใช้ในการแสดงงบ"
            Height          =   495
            Index           =   5
            Left            =   4020
            TabIndex        =   15
            Top             =   4050
            Width           =   4100
         End
         Begin VB.CommandButton cmdData 
            Caption         =   "การบันทึกตั้งค่าการลงบัญชี"
            Height          =   495
            Index           =   6
            Left            =   4010
            TabIndex        =   16
            Top             =   4650
            Width           =   4100
         End
      End
      Begin VB.Frame fraMain 
         BackColor       =   &H00E8EFE0&
         Height          =   6100
         Index           =   0
         Left            =   60
         TabIndex        =   23
         Top             =   420
         Width           =   11600
         Begin VB.CommandButton cmdMenu 
            BackColor       =   &H00C0FFFF&
            Caption         =   "แสดงรายการงานค้างดำเนินการ "
            Height          =   495
            Index           =   8
            Left            =   8880
            Style           =   1  'Graphical
            TabIndex        =   6
            Top             =   5460
            Width           =   2625
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "การบันทึกยอดคงเหลือของบัญชีเงินฝากคลัง"
            Height          =   495
            Index           =   2
            Left            =   4010
            TabIndex        =   2
            Top             =   1485
            Width           =   4100
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "การบันทึก / ปรับปรุงบัญชี"
            Height          =   495
            Index           =   0
            Left            =   3990
            TabIndex        =   0
            Top             =   345
            Width           =   4100
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "การบันทึกยอดคงเหลือของบัญชีเงินฝากธนาคารพาณิชย์"
            Height          =   495
            Index           =   1
            Left            =   4010
            TabIndex        =   1
            Top             =   915
            Width           =   4100
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "การบันทึกปิดบัญชีสิ้นเดือน"
            Height          =   495
            Index           =   3
            Left            =   4010
            TabIndex        =   3
            Top             =   2055
            Width           =   4100
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "การสืบค้นข้อมูล"
            Height          =   495
            Index           =   6
            Left            =   4010
            TabIndex        =   4
            Top             =   2625
            Width           =   4100
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "รายงาน"
            Height          =   495
            Index           =   7
            Left            =   4010
            TabIndex        =   5
            Top             =   3195
            Width           =   4100
         End
      End
      Begin VB.Frame fraMain 
         BackColor       =   &H00E8EFE0&
         Height          =   3465
         Index           =   1
         Left            =   3030
         TabIndex        =   25
         Top             =   1710
         Width           =   10215
         Begin VB.CommandButton cmdMenu 
            Caption         =   "การบันทึกปิดบัญชีสิ้นปีงบประมาณ"
            Height          =   495
            Index           =   4
            Left            =   4010
            TabIndex        =   7
            Top             =   810
            Width           =   4100
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "การบันทึกตรวจสอบเอกสาร"
            Height          =   495
            Index           =   5
            Left            =   4010
            TabIndex        =   8
            Top             =   1380
            Width           =   4100
         End
      End
      Begin VB.Label lblExpire 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H000000FF&
         Height          =   285
         Left            =   3540
         TabIndex        =   26
         Top             =   6615
         Width           =   6285
      End
   End
End
Attribute VB_Name = "frmACCM501"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCM501"
Private Const SCREEN_ID = "ACCM501"
Private Const TITLE_NAME = "ระบบบัญชีแยกประเภท"

Private Const MENU_NAME_0 = "ระบบบัญชีแยกประเภท"
Private Const MENU_NAME_1 = "ส่วนกลาง"
Private Const MENU_NAME_2 = "ข้อมูลหลัก"

Private Const CONST_TAB0 = "ACCM501-F"
Private Const CONST_TAB1 = "ACCM501-C"
Private Const CONST_TAB2 = "ACCM501-M"

Private Sub cmdData_Click(Index As Integer)
On Error GoTo ErrHandle
    If Not mLock.LockUI Then
        Exit Sub
    End If
    
    Select Case Index
         Case 0
            Call Openform_Child(frmACCS501, frmMain.hwnd, True)
         Case 1
            Call Openform_Child(frmACCS502, frmMain.hwnd, True)
         Case 2
            Call Openform_Child(frmACCS504, frmMain.hwnd, True)
         Case 3
            Call Openform_Child(frmACCS505, frmMain.hwnd, True)
         Case 4
            Call Openform_Child(frmACCS506, frmMain.hwnd, True)
         Case 5
            Call Openform_Child(frmACCS507, frmMain.hwnd, True)
         Case 6
            Call Openform_Child(frmACCS509, frmMain.hwnd, True)
         Case 7
            Call Openform_Child(frmACCS532, frmMain.hwnd, True)
    End Select
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdData_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'===========================================================


Private Sub cmdLogout_Click()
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
   Call gErrhandler.LogError(MODULE_NAME, "cmdLogout_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


'===========================================================


Private Sub CmdChangePWD_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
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

Private Sub cmdMenu_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Select Case Index
      Case 0  ' การบันทึก/ปรับปรุงบัญชี
         Call Openform_Child(frmACCS510, frmMain.hwnd, True)
      Case 1   'การบันทึกยอดคงเหลือของบัญชีเงินฝากธนาคารพาณิชย์
         Call Openform_Child(frmACCS511, frmMain.hwnd, True)
      Case 2   'การบันทึกยอดคงเหลือของบัญชีเงินฝากคลัง
         Call Openform_Child(frmACCS512, frmMain.hwnd, True)
      Case 3   'การบันทึกปิดบัญชีสิ้นเดือน
         Call Openform_Child(frmACCS513, frmMain.hwnd, True)
      Case 4
         Call Openform_Child(frmACCS514, frmMain.hwnd, True)
      Case 5
         Call Openform_Child(frmACCS515, frmMain.hwnd, True)
      Case 6
         Call Openform_Child(frmACCM502, frmMain.hwnd, True)
      Case 7
         Call Openform_Child(frmACCS523, frmMain.hwnd, True)
      Case 8
         frmACCS531.P_FROM_MAIN_MENU = True
         Call Openform_Child(frmACCS531, frmMain.hwnd, True)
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

   stbMainMenu.Left = 60
   fraMain(0).Top = 350
   fraMain(0).Left = 60
   fraMain(1).Top = fraMain(0).Top
   fraMain(1).Left = fraMain(0).Left
   fraMain(2).Top = fraMain(0).Top
   fraMain(2).Left = fraMain(0).Left
   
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
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTab")
   Err.Raise gErrhandler.LastErrNo, "SetTab", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   

   Call InitForm_Style(Me)
   
   gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code
   gCurrBudgetEquipDesc = gBudgetEquipType.NonGov_Desc
   gCurrBudgetType = gBudgetType.NonGov_Code
   gCurrBudgetDesc = gBudgetType.NonGov_Desc
   gSelectBudget = gBudgetType.NonGov_Code
   
   Me.tag = SCREEN_ID & "-M"
   cmdData(0).tag = "ACCS501"
   cmdData(1).tag = "ACCS502"
   cmdData(2).tag = "ACCS504"
   cmdData(3).tag = "ACCS505"
   cmdData(4).tag = "ACCS506"
   cmdData(5).tag = "ACCS507"
   cmdData(6).tag = "ACCS509"
   cmdData(7).tag = "ACCS532"
   Call SetTagPermission(Me, SCREEN_ID & "-M", True)
   
   
   cmdMenu(0).tag = "ACCS510"
   cmdMenu(1).tag = "ACCS511"
   cmdMenu(2).tag = "ACCS512"
   cmdMenu(3).tag = "ACCS513"
   cmdMenu(6).tag = "SEARCH_M"
   cmdMenu(7).tag = "REPORT"
   Call SetTagPermission(Me, SCREEN_ID & "-F", True)
   
   
   cmdMenu(4).tag = "ACCS514"
   cmdMenu(5).tag = "ACCS515"
   Call SetTagPermission(Me, SCREEN_ID & "-C", True)
   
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
   Set frmACCM501 = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub




Private Sub stbMainMenu_Click(Index As Integer)
On Error GoTo ErrHandle
Dim iX As Integer
       
   '// ไม่แสดง
   For iX = 0 To 2
      fraMain(iX).Visible = CBool(iX = Index)
      fraMain(iX).Left = 60
      fraMain(iX).Top = 350
      fraMain(iX).Width = 11600
      fraMain(iX).Height = 6100
   Next
         
   frmMain.lblBudEquipType = gCurrBudgetEquipDesc
   
   Select Case Index
      Case 0
         frmMain.lblScreenName.Caption = MENU_NAME_0
         If cmdMenu(0).Visible And cmdMenu(0).Enabled Then cmdMenu(0).SetFocus
      
      Case 1
         frmMain.lblScreenName.Caption = MENU_NAME_1
         If cmdMenu(4).Visible And cmdMenu(4).Enabled Then cmdMenu(4).SetFocus
      
      Case 2
         frmMain.lblScreenName.Caption = MENU_NAME_2
         If cmdData(0).Visible And cmdData(0).Enabled Then cmdData(0).SetFocus

      
   End Select
   
   Call stbMainMenu.ZOrder(1)
    
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "stbMainMenu_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SetButton()
On Error GoTo ErrHandle

   cmdMenu(0).tag = "EMSS113-" & gBudgetEquipType.NonGov_Code


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetButton")
   Err.Raise gErrhandler.LastErrNo, "SetButton", gErrhandler.LastErrMsg
End Sub
