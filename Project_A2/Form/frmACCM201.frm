VERSION 5.00
Object = "{29961412-F89C-4F6C-8F23-EC11A54A81F5}#2.0#0"; "EMS_Control.ocx"
Begin VB.Form frmACCM201 
   BackColor       =   &H80000014&
   BorderStyle     =   0  'None
   ClientHeight    =   9495
   ClientLeft      =   690
   ClientTop       =   330
   ClientWidth     =   12120
   LinkTopic       =   "Form1"
   ScaleHeight     =   9495
   ScaleWidth      =   12120
   ShowInTaskbar   =   0   'False
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   7035
      Left            =   0
      TabIndex        =   21
      Top             =   60
      Width           =   11955
      Begin VB.Frame fraMain 
         BackColor       =   &H00E8EFE0&
         Height          =   5775
         Index           =   0
         Left            =   90
         TabIndex        =   22
         Top             =   420
         Width           =   11715
         Begin VB.CommandButton cmdMenu 
            BackColor       =   &H00C0FFFF&
            Caption         =   "แสดงรายการงานค้างดำเนินการ "
            Height          =   495
            Index           =   11
            Left            =   8550
            Style           =   1  'Graphical
            TabIndex        =   25
            Top             =   5520
            Width           =   2895
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "ทะเบียนคุมเงินประกันตัวลูกจ้าง"
            Height          =   495
            Index           =   13
            Left            =   5880
            TabIndex        =   9
            Top             =   2505
            Width           =   5445
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "ทะเบียนคุมเจ้าหนี้เงินหลักประกันสู้ราคา / เงินประกันสัญญาอื่นๆ"
            Height          =   495
            Index           =   12
            Left            =   5880
            TabIndex        =   8
            Top             =   1905
            Width           =   5445
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "การบันทึกจับคู่ (Mapping) ใบแจ้งหนี้ค่าเช่าเข้ากับใบเสร็จรับเงิน / ใบลดหนี้"
            Height          =   495
            Index           =   10
            Left            =   5880
            TabIndex        =   7
            Top             =   1305
            Width           =   5445
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "การนำส่งเงิน"
            Height          =   495
            Index           =   9
            Left            =   5880
            TabIndex        =   6
            Top             =   735
            Width           =   5445
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "การขอถอนคืนเงิน"
            Height          =   495
            Index           =   8
            Left            =   315
            TabIndex        =   4
            Top             =   3120
            Width           =   5445
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "การสืบค้นข้อมูล"
            Height          =   495
            Index           =   6
            Left            =   5880
            TabIndex        =   10
            Top             =   3120
            Width           =   5445
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "รายงาน"
            Height          =   495
            Index           =   7
            Left            =   5880
            TabIndex        =   11
            Top             =   3720
            Width           =   5445
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "การบันทึกเลขที่หนังสือ และวันที่หนังสือ"
            Height          =   495
            Index           =   5
            Left            =   315
            TabIndex        =   3
            Top             =   2520
            Width           =   5445
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "การบันทึกใบเสร็จรับเงิน"
            Height          =   495
            Index           =   3
            Left            =   315
            TabIndex        =   5
            Top             =   3720
            Width           =   5445
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "การบันทึกใบแจ้งเตือนการค้างชำระค่าเช่า"
            Height          =   495
            Index           =   2
            Left            =   315
            TabIndex        =   2
            Top             =   1920
            Width           =   5445
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "การเพิ่มหนี้ / ลดหนี้ / แก้ไขรหัสค่าเช่า"
            Height          =   495
            Index           =   1
            Left            =   315
            TabIndex        =   1
            Top             =   1320
            Width           =   5445
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "การแจ้งหนี้ค่าเช่าเครื่องจักรกล"
            Height          =   495
            Index           =   0
            Left            =   315
            TabIndex        =   0
            Top             =   720
            Width           =   5445
         End
      End
      Begin VB.Frame fraMain 
         BackColor       =   &H00E8EFE0&
         Height          =   5790
         Index           =   1
         Left            =   90
         TabIndex        =   23
         Top             =   420
         Width           =   11700
         Begin VB.CommandButton cmdMenu 
            Caption         =   "การบันทึกปิดใบแจ้งหนี้ (กรณียังชำระไม่ครบ)"
            Height          =   495
            Index           =   4
            Left            =   4035
            TabIndex        =   16
            Top             =   3105
            Width           =   4000
         End
         Begin VB.CommandButton cmdDebit 
            Caption         =   "การบันทึกวงเงินงบประมาณค่าเช่า"
            Height          =   495
            Left            =   4035
            TabIndex        =   15
            Top             =   2520
            Width           =   4000
         End
         Begin VB.CommandButton cmdEng_id 
            Caption         =   "การบันทึกยืนยันรับเงินรายได้"
            Height          =   495
            Left            =   4035
            TabIndex        =   12
            Top             =   690
            Width           =   4000
         End
         Begin VB.CommandButton cmdBrand_id 
            Caption         =   "การบันทึกยืนยันรายได้ค่าเช่ารอถอนคืน"
            Height          =   495
            Left            =   4035
            TabIndex        =   13
            Top             =   1320
            Width           =   4000
         End
         Begin VB.CommandButton cmdEff_id 
            Caption         =   "การบันทึกตั้งลูกหนี้อุบัติเหตุ"
            Height          =   495
            Left            =   4035
            TabIndex        =   14
            Top             =   1920
            Width           =   4000
         End
      End
      Begin VB.CommandButton CmdChangePWD 
         Caption         =   "เปลี่ยนรหัสผ่าน"
         Height          =   435
         Left            =   60
         TabIndex        =   17
         Top             =   6585
         Width           =   1575
      End
      Begin VB.CommandButton cmdLogout 
         Caption         =   "ออกจากระบบ"
         Height          =   435
         Left            =   1695
         TabIndex        =   18
         Top             =   6585
         Width           =   1575
      End
      Begin VB.CommandButton cmdExitProgram 
         Caption         =   "จบโปรแกรม"
         Height          =   435
         Left            =   10050
         TabIndex        =   19
         Top             =   6585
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
      Begin VB.Label lblExpire 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H000000FF&
         Height          =   285
         Left            =   3510
         TabIndex        =   24
         Top             =   6660
         Width           =   6285
      End
   End
End
Attribute VB_Name = "frmACCM201"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit
Private mLock As ClsLockUI
Private Const MODULE_NAME = "frmACCM201"
Private Const SCREEN_ID = "ACCM201"
Private Const TITLE_NAME = "เมนูหลัก"

Private Const MENU_NAME_0 = "ระบบรายได้และนำส่งเงิน"
Private Const MENU_NAME_1 = "ส่วนกลาง"


Private Const CONST_TAB0 = "ACCM101-0"
Private Const CONST_TAB1 = "ACCM101-1"



Private Sub cmdDebit_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call Openform_Child(frmACCS204, frmMain.hwnd, True)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDebit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'===========================================================

Private Sub cmdEng_id_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call Openform_Child(frmACCS201, frmMain.hwnd, True)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEng_id_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdBrand_id_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call Openform_Child(frmACCS202, frmMain.hwnd, True)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdBrand_id_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEff_id_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call Openform_Child(frmACCS203, frmMain.hwnd, True)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEff_id_Click")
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
Private Sub cmdMenu_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   cmdMenu(Index).Enabled = False
   Select Case Index
      Case 0
         Call Openform_Child(frmACCS206, frmMain.hwnd, True)
      Case 1
         Call Openform_Child(frmACCS208, frmMain.hwnd, True)
      Case 2
         Call Openform_Child(frmACCS211, frmMain.hwnd, True)
      Case 3
         Call Openform_Child(frmACCS224, frmMain.hwnd, True)
      Case 4
         Call Openform_Child(frmACCS205, frmMain.hwnd, True)
      Case 5
         Call Openform_Child(frmACCS215, frmMain.hwnd, True)
      Case 6
        Call Openform_Child(frmACCM202, frmMain.hwnd, True)
      Case 7
        Call Openform_Child(frmACCS247, frmMain.hwnd, True)
      Case 8
         Call Openform_Child(frmACCS216, frmMain.hwnd, True)
      Case 9
         Call Openform_Child(frmACCS229, frmMain.hwnd, True)
      Case 10
         Call Openform_Child(frmACCS231, frmMain.hwnd, True)
      Case 11
         Dim frm251 As frmACCS251
         Set frm251 = New frmACCS251
         frm251.FrmMainMenu = True
         Call Openform_Child(frm251, frmMain.hwnd, True)
      Case 12
         Call Openform_Child(frmACCS232, frmMain.hwnd, True)
      Case 13
         Call Openform_Child(frmACCS235, frmMain.hwnd, True)
   End Select
   cmdMenu(Index).Enabled = True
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
   
   With stbMainMenu
      Call .AddMenu(MENU_NAME_0)
      Call .AddMenu(MENU_NAME_1)

   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Set_TabMenu")
   err.Raise gErrhandler.LastErrNo, "Set_TabMenu", gErrhandler.LastErrMsg
End Sub

Private Sub SetTab()
On Error GoTo ErrHandle

   stbMainMenu.DrawImage
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTab")
   err.Raise gErrhandler.LastErrNo, "SetTab", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New ClsLockUI
   Call mLock.Init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call InitForm_Style(Me)
   
   gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code
   gCurrBudgetEquipDesc = gBudgetEquipType.NonGov_Desc
   gCurrBudgetType = gBudgetType.NonGov_Code
   gCurrBudgetDesc = gBudgetType.NonGov_Desc
   gSelectBudget = gBudgetType.NonGov_Code

   Me.tag = SCREEN_ID
   cmdMenu(0).tag = "ACCS206"
   cmdMenu(1).tag = "ACCS208"
   cmdMenu(2).tag = "ACCS211"
   cmdMenu(3).tag = "ACCS224"
   cmdMenu(5).tag = "ACCS215"
   cmdMenu(6).tag = "ACCM202"
   cmdMenu(7).tag = "ACCS247"
   cmdMenu(8).tag = "ACCS216"
   cmdMenu(9).tag = "ACCS229"
   cmdMenu(10).tag = "ACCS231"
   cmdMenu(12).tag = "ACCS232"
   cmdMenu(13).tag = "ACCS235"
   Call SetTagPermission(Me, SCREEN_ID, True)
   
   cmdEng_id.tag = "ACCS201"
   cmdBrand_id.tag = "ACCS202"
   cmdEff_id.tag = "ACCS203"
   cmdDebit.tag = "ACCS204"
   cmdMenu(4).tag = "ACCS205"
   Call SetTagPermission(Me, "ACCSM201_C", True)
   
'   cmdMenu(1).Tag = "EMSS102-" & gBudgetEquipType.NonGov_Code
'   cmdMenu(2).Tag = "EMSS103-" & gBudgetEquipType.NonGov_Code
'   cmdMenu(3).Tag = "EMSS104-" & gBudgetEquipType.NonGov_Code
'   cmdMenu(4).Tag = "EMSS105-" & gBudgetEquipType.NonGov_Code
'   cmdMenu(5).Tag = "EMSS106-" & gBudgetEquipType.NonGov_Code
'   cmdMenu(6).Tag = "EMSM102-" & gBudgetEquipType.NonGov_Code
'   cmdMenu(7).Tag = "EMSS126-" & gBudgetEquipType.NonGov_Code
  
   
   Call Set_TabMenu
   stbMainMenu.ShowMenu
   Call mLock.UnlockUI
   stbMainMenu.Selected(0) = True
   
   lblExpire.Caption = glblExpire
   
   stbMainMenu.ZOrder (1)

   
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
   Set frmACCM201 = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub


Private Sub stbMainMenu_Click(Index As Integer)
On Error GoTo ErrHandle
Dim iX As Integer
    
    If Not mLock.LockUI Then
        Exit Sub
    End If
   
   '// ไม่แสดง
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

   cmdMenu(0).tag = "EMSS113-" & gBudgetEquipType.NonGov_Code
'   cmdMenu(1).Tag = "EMSS102-" & gBudgetEquipType.NonGov_Code
'   cmdMenu(2).Tag = "EMSS103-" & gBudgetEquipType.NonGov_Code
'   cmdMenu(3).Tag = "EMSS104-" & gBudgetEquipType.NonGov_Code
'   cmdMenu(4).Tag = "EMSS105-" & gBudgetEquipType.NonGov_Code
'   cmdMenu(5).Tag = "EMSS106-" & gBudgetEquipType.NonGov_Code
'   cmdMenu(6).Tag = "EMSM102-" & gBudgetEquipType.NonGov_Code
'   cmdMenu(7).Tag = "EMSS126-" & gBudgetEquipType.NonGov_Code

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetButton")
   err.Raise gErrhandler.LastErrNo, "SetButton", gErrhandler.LastErrMsg
End Sub

