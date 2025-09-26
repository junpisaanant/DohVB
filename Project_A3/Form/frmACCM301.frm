VERSION 5.00
Object = "{29961412-F89C-4F6C-8F23-EC11A54A81F5}#2.0#0"; "EMS_Control.ocx"
Begin VB.Form frmACCM301 
   BackColor       =   &H00FFFFFF&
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
      TabIndex        =   22
      Top             =   0
      Width           =   11955
      Begin VB.Frame fraMain 
         BackColor       =   &H00E8EFE0&
         Height          =   4710
         Index           =   1
         Left            =   10200
         TabIndex        =   24
         Top             =   540
         Width           =   9840
         Begin VB.CommandButton cmdMaster 
            Caption         =   "กำหนดค่าสำหรับพิมพ์เช็ค"
            Height          =   495
            Index           =   3
            Left            =   3990
            TabIndex        =   30
            Top             =   2520
            Width           =   3615
         End
         Begin VB.CommandButton cmdMaster 
            Caption         =   "วงเงินทดรองจ่ายของหน่วยงาน"
            Height          =   495
            Index           =   2
            Left            =   3992
            TabIndex        =   18
            Top             =   1920
            Width           =   3615
         End
         Begin VB.CommandButton cmdClose 
            Caption         =   "ออกจากระบบ"
            Height          =   495
            Left            =   540
            TabIndex        =   27
            Top             =   4260
            Visible         =   0   'False
            Width           =   3615
         End
         Begin VB.CommandButton cmdStatus 
            Caption         =   "ข้อมูลรหัสสภาพ"
            Height          =   495
            Left            =   600
            TabIndex        =   26
            Top             =   4860
            Visible         =   0   'False
            Width           =   3615
         End
         Begin VB.CommandButton Command1 
            Caption         =   "กลับเมนูหลัก"
            Height          =   495
            Left            =   5640
            TabIndex        =   25
            Top             =   3720
            Visible         =   0   'False
            Width           =   3615
         End
         Begin VB.CommandButton cmdMaster 
            Caption         =   "การผูกหลักผู้ขาย"
            Height          =   495
            Index           =   0
            Left            =   3992
            TabIndex        =   14
            Top             =   720
            Width           =   3615
         End
         Begin VB.CommandButton cmdMaster 
            Caption         =   "ชนิดธนบัตรและเหรียญ"
            Height          =   495
            Index           =   1
            Left            =   3992
            TabIndex        =   17
            Top             =   1320
            Width           =   3615
         End
      End
      Begin VB.CommandButton cmdExitProgram 
         Caption         =   "จบโปรแกรม"
         Height          =   435
         Left            =   10080
         TabIndex        =   21
         Top             =   6525
         Width           =   1575
      End
      Begin VB.CommandButton CmdChangePWD 
         Caption         =   "เปลี่ยนรหัสผ่าน"
         Height          =   435
         Left            =   60
         TabIndex        =   19
         Top             =   6525
         Width           =   1575
      End
      Begin VB.CommandButton cmdLogout 
         Caption         =   "ออกจากระบบ"
         Height          =   435
         Left            =   1695
         TabIndex        =   20
         Top             =   6525
         Width           =   1575
      End
      Begin EMS_Control.SmartTab stbMainMenu 
         Height          =   375
         Left            =   120
         TabIndex        =   0
         Top             =   0
         Width           =   8010
         _ExtentX        =   14129
         _ExtentY        =   661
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
      Begin VB.Frame fraMain 
         BackColor       =   &H00E8EFE0&
         Height          =   6735
         Index           =   0
         Left            =   300
         TabIndex        =   23
         Top             =   240
         Width           =   11565
         Begin VB.CommandButton cmdMenu 
            Caption         =   "บันทึกโอนเงิน"
            Height          =   495
            Index           =   14
            Left            =   6090
            TabIndex        =   13
            Top             =   3330
            Width           =   3615
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "บันทึกรับเงินคืน (จากการขอถอนคืน)"
            Height          =   495
            Index           =   13
            Left            =   2035
            TabIndex        =   7
            Top             =   3930
            Width           =   3615
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "นำฝากเงินเบิกเกิน"
            Height          =   495
            Index           =   12
            Left            =   6090
            TabIndex        =   12
            Top             =   2730
            Width           =   3615
         End
         Begin VB.CommandButton cmdWarning 
            BackColor       =   &H00C0FFFF&
            Caption         =   "แสดงรายการค้างดำเนินการ"
            Height          =   495
            Left            =   8670
            Style           =   1  'Graphical
            TabIndex        =   29
            Top             =   5460
            Width           =   2700
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "บันทึกรับใบเสร็จรับเงินของผู้ขาย (เบิกจ่ายตรงฯ)"
            Height          =   495
            Index           =   11
            Left            =   2035
            TabIndex        =   4
            Top             =   2130
            Width           =   3615
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "จัดทำใบรับใบสำคัญเงินรองจ่าย"
            Height          =   495
            Index           =   10
            Left            =   2035
            TabIndex        =   6
            Top             =   3330
            Width           =   3615
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "จัดทำเช็ค"
            Height          =   495
            Index           =   4
            Left            =   6060
            TabIndex        =   8
            Top             =   330
            Width           =   3615
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "รายงาน"
            Height          =   495
            Index           =   9
            Left            =   4000
            TabIndex        =   16
            Top             =   4530
            Width           =   3615
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "การสืบค้นข้อมูล"
            Height          =   495
            Index           =   8
            Left            =   6075
            TabIndex        =   15
            Top             =   3930
            Width           =   3615
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "บันทึกเลขที่อ้างอิงการขอเบิกเงิน"
            Height          =   495
            Index           =   2
            Left            =   2035
            TabIndex        =   3
            Top             =   1530
            Width           =   3615
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "ปรับปรุงสถานะเช็ค"
            Height          =   495
            Index           =   5
            Left            =   6075
            TabIndex        =   9
            Top             =   930
            Width           =   3615
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "เงินยืมทดรองจ่าย"
            Height          =   495
            Index           =   3
            Left            =   2035
            TabIndex        =   5
            Top             =   2730
            Width           =   3615
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "บันทึกนำฝากเงิน - ถอนเงิน"
            Height          =   495
            Index           =   7
            Left            =   6075
            TabIndex        =   11
            Top             =   2130
            Width           =   3615
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "ตรวจนับเงินคงเหลือสิ้นวัน"
            Height          =   495
            Index           =   6
            Left            =   6075
            TabIndex        =   10
            Top             =   1530
            Width           =   3615
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "บันทึกข้อมูลการขอเบิกเงิน"
            Height          =   495
            Index           =   1
            Left            =   2035
            TabIndex        =   2
            Top             =   930
            Width           =   3615
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "บันทึกรับเอกสารใบสำคัญ"
            Height          =   495
            Index           =   0
            Left            =   2035
            TabIndex        =   1
            Top             =   330
            Width           =   3615
         End
      End
      Begin VB.Label lblExpire 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H000000FF&
         Height          =   285
         Left            =   3420
         TabIndex        =   28
         Top             =   6600
         Width           =   6285
      End
   End
End
Attribute VB_Name = "frmACCM301"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCM301"
Private Const SCREEN_ID = "ACCM301"
Private Const TITLE_NAME = "เมนูหลัก"

Private Const MENU_NAME_0 = "ระบบเบิกจ่ายเงิน"
Private Const MENU_NAME_1 = "ข้อมูลหลัก"

Private Const CONST_TAB0 = "ACCM301-F"
Private Const CONST_TAB1 = "ACCM301-M"

Private WithEvents frmWarning As frmACCS330
Attribute frmWarning.VB_VarHelpID = -1

Private Enum eMnu
   mnuSearchBudget = 0
   mnuSearchF101
   mnuReserve
   mnuSearchF128
   mnuCutOffMoney
   mnuTransfer
   mnuMakeVoucher
   mnuBindingBudget
   mnuTransferToCenter
   mnuSearch
   mnuReport
   mnuReceiveCheque
End Enum

Private Enum eMst
   mstExpenseType = 0
   mstReportAccountGroup
End Enum

'Private Sub cmdExample_Click(Index As Integer)
'On Error GoTo ErrHandle
'   If Not mLock.LockUI Then
'      Exit Sub
'   End If
'
'   Select Case Index
'      Case 0 'Transaction Screen
'         Call Openform_Child(frmEMSS101, frmMain.hwnd, True)
'      Case 1 'Master Screen
'         Call Openform_Child(frmEMSS113, frmMain.hwnd, True)
'   End Select
'
'BEFORE_EXIT:
'   If Not mLock Is Nothing Then mLock.UnlockUI
'   Exit Sub
'ErrHandle:
'   mLock.UnlockUI
'   Call gErrhandler.LogError(MODULE_NAME, "cmdExample_Click")
'   MsgBox gErrhandler.LastErrMsg
'   If Not gErrhandler.WriteErrorStackTrace() Then
'      MsgBox gErrhandler.ErrorStack
'   End If
'End Sub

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
   
   Select Case Index
      Case 0
         Call Openform_Child(frmACCS301, frmMain.hWnd, True)
      Case 1
         Call Openform_Child(frmACCS302, frmMain.hWnd, True)
      Case 2
         Call Openform_Child(frmACCS303, frmMain.hWnd, True)
      Case 3
         Call Openform_Child(frmACCS304, frmMain.hWnd, True)
      Case 4
         Call Openform_Child(frmACCS306, frmMain.hWnd, True)
      Case 5
         Call Openform_Child(frmACCS307, frmMain.hWnd, True)
      Case 6
         Call Openform_Child(frmACCS308, frmMain.hWnd, True)
      Case 7
         Call Openform_Child(frmACCS309, frmMain.hWnd, True)
      Case 8
         Call Openform_Child(frmACCM302, frmMain.hWnd, True)
      Case 9
        Call Openform_Child(frmACCS360, frmMain.hWnd, True)
      Case 10
        Call Openform_Child(frmACCS305, frmMain.hWnd, True)
      Case 11
         Call Openform_Child(frmACCS310, frmMain.hWnd, True)
      Case 12
         Call Openform_Child(frmACCS311, frmMain.hWnd, True)
      Case 13
         Call Openform_Child(frmACCS384, frmMain.hWnd, True)
      Case 14
         Call Openform_Child(frmACCS312, frmMain.hWnd, True)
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
      Case 0
         Call Openform_Child(frmACCS380, frmMain.hWnd, True)
      Case 1
         Call Openform_Child(frmACCS381, frmMain.hWnd, True)
      Case 2
         Call Openform_Child(frmACCS382, frmMain.hWnd, True)
      Case 3
         Call Openform_Child(frmACCS383, frmMain.hWnd, True)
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

'Private Sub cmdCenter_Click(Index As Integer)
'On Error GoTo ErrHandle
'   If Not mLock.LockUI Then
'      Exit Sub
'   End If
'
'   Select Case Index
'      Case 0
'       '  Call Openform_Child(frmACCS101, frmMain.hwnd, True)
'      Case 1
'         Call Openform_Child(frmACCS112, frmMain.hwnd, True)
'      Case 2
'         Call Openform_Child(frmACCS114, frmMain.hwnd, True)
'      Case 3
'         Call Openform_Child(frmACCS117, frmMain.hwnd, True)
'      Case 4
'         Call Openform_Child(frmACCS119, frmMain.hwnd, True)
'      Case 5
'         Call Openform_Child(frmACCS120, frmMain.hwnd, True)
'      Case 6
'         Call Openform_Child(frmACCS121, frmMain.hwnd, True)
'      Case 7
'         Call Openform_Child(frmACCS123, frmMain.hwnd, True)
'      Case 8
'         Call Openform_Child(frmACCS125, frmMain.hwnd, True)
'   End Select
'
'BEFORE_EXIT:
'   If Not mLock Is Nothing Then mLock.UnlockUI
'   Exit Sub
'ErrHandle:
'   mLock.UnlockUI
'   Call gErrhandler.LogError(MODULE_NAME, "cmdCenter_Click")
'   MsgBox gErrhandler.LastErrMsg
'   If Not gErrhandler.WriteErrorStackTrace() Then
'      MsgBox gErrhandler.ErrorStack
'   End If
'End Sub

Private Sub Set_TabMenu()
On Error GoTo ErrHandle

   With stbMainMenu
      Call .AddMenu(MENU_NAME_0)
      Call .AddMenu(MENU_NAME_1)
   End With
   
'   fraMain(2).Visible = False
   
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

Private Sub cmdWarning_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set frmWarning = New frmACCS330
   Load frmWarning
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
   Call mLock.Init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If

   gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code
   gCurrBudgetEquipDesc = gBudgetEquipType.NonGov_Desc
   gCurrBudgetType = gBudgetType.NonGov_Code
   gCurrBudgetDesc = gBudgetType.NonGov_Desc
   gSelectBudget = gBudgetType.NonGov_Code

   Call SetButton
  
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
   Set frmACCM301 = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub

Private Sub frmWarning_UnloadForm()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set frmWarning = Nothing
   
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
   
   cmdMenu(0).tag = "ACCS301"
   cmdMenu(1).tag = "ACCS302"
   cmdMenu(2).tag = "ACCS303"
   cmdMenu(3).tag = "ACCS304"
   cmdMenu(4).tag = "ACCS306"
   cmdMenu(5).tag = "ACCS307"
   cmdMenu(6).tag = "ACCS308"
   cmdMenu(7).tag = "ACCS309"
   cmdMenu(8).tag = "ACCM302"
   cmdMenu(9).tag = "ACCS360"
   cmdMenu(10).tag = "ACCS305"
   cmdMenu(11).tag = "ACCS310"
   cmdMenu(12).tag = "ACCS311"
   cmdMenu(13).tag = "ACCS384"
   cmdMenu(14).tag = "ACCS312"
   
   Call SetTagPermission(Me, CONST_TAB0, True)

   cmdMaster(0).tag = "ACCS380"
   cmdMaster(1).tag = "ACCS381"
   cmdMaster(2).tag = "ACCS382"
   Call SetTagPermission(Me, CONST_TAB1, True)
   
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

