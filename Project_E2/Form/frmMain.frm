VERSION 5.00
Object = "{D2A89466-FC7D-4131-B447-ADBFB8A218C5}#77.4#0"; "SASc5CLI.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Object = "{3B7C8863-D78F-101B-B9B5-04021C009402}#1.2#0"; "RICHTX32.OCX"
Begin VB.Form frmMain 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "ระบบบริหารการเช่าเครื่องจักรกล"
   ClientHeight    =   9690
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   12255
   Icon            =   "frmMain.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   ScaleHeight     =   9690
   ScaleWidth      =   12255
   StartUpPosition =   3  'Windows Default
   Begin MSComDlg.CommonDialog CommonDialog1 
      Left            =   10410
      Top             =   1410
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.CommandButton cmdPrint 
      Height          =   420
      Left            =   10950
      Picture         =   "frmMain.frx":164A
      Style           =   1  'Graphical
      TabIndex        =   22
      TabStop         =   0   'False
      Top             =   1410
      Width           =   495
   End
   Begin SASc5CLI.SASc_5 sascDohems 
      Left            =   3120
      Top             =   3690
      _ExtentX        =   847
      _ExtentY        =   847
   End
   Begin VB.Frame fraStatus 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   2085
      Left            =   240
      TabIndex        =   18
      Top             =   6360
      Width           =   7035
      Begin VB.Label lblDeployMsg 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "AngsanaUPC"
            Size            =   18
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000C0&
         Height          =   495
         Left            =   90
         TabIndex        =   26
         Top             =   1680
         Width           =   60
      End
      Begin VB.Label lblProcess 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Ready .."
         BeginProperty Font 
            Name            =   "AngsanaUPC"
            Size            =   14.25
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000C0&
         Height          =   315
         Left            =   90
         TabIndex        =   19
         Top             =   1680
         Width           =   4875
      End
   End
   Begin VB.Frame fraLogin 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   2085
      Left            =   7320
      TabIndex        =   14
      Top             =   6360
      Width           =   4485
      Begin EMS.SmartTextBox txtUsername 
         Height          =   315
         Left            =   1320
         TabIndex        =   0
         Top             =   630
         Width           =   2685
         _ExtentX        =   4736
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
         Id              =   ""
         FixLength       =   0
         BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin VB.CommandButton cmdEnd_Program 
         Caption         =   "จบโปรแกรม"
         Height          =   345
         Left            =   2730
         TabIndex        =   3
         Top             =   1500
         Width           =   1125
      End
      Begin VB.CommandButton cmdLogin 
         Caption         =   "เข้าสู่ระบบ"
         Enabled         =   0   'False
         Height          =   345
         Left            =   1530
         TabIndex        =   2
         Top             =   1500
         Width           =   1125
      End
      Begin EMS.SmartTextBox txtPassword 
         Height          =   315
         Left            =   1320
         TabIndex        =   1
         Top             =   1080
         Width           =   2685
         _ExtentX        =   4736
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         PasswordChar    =   "*"
         MaxValue        =   0
         MaxLength       =   0
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
         Id              =   ""
         FixLength       =   0
         BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin VB.Label lblPassword 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "รหัสผ่าน :"
         BeginProperty Font 
            Name            =   "AngsanaUPC"
            Size            =   14.25
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   375
         Left            =   0
         TabIndex        =   17
         Top             =   1050
         Width           =   945
      End
      Begin VB.Label lblUser 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "ชื่อผู้ใช้ :"
         BeginProperty Font 
            Name            =   "AngsanaUPC"
            Size            =   14.25
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   375
         Left            =   0
         TabIndex        =   16
         Top             =   600
         Width           =   945
      End
      Begin VB.Label Label4 
         BackColor       =   &H00FFFFFF&
         Caption         =   "กรุณาระบุชื่อผู้ใช้ และ รหัสผ่านเพื่อเข้าสู่ระบบ"
         BeginProperty Font 
            Name            =   "AngsanaUPC"
            Size            =   14.25
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   495
         Left            =   270
         TabIndex        =   15
         Top             =   120
         Width           =   3645
      End
   End
   Begin VB.PictureBox ImgLogo 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   960
      Left            =   60
      Picture         =   "frmMain.frx":17A2
      ScaleHeight     =   960
      ScaleWidth      =   11865
      TabIndex        =   10
      TabStop         =   0   'False
      Top             =   360
      Width           =   11865
      Begin VB.Timer Timer1 
         Interval        =   60000
         Left            =   4185
         Top             =   225
      End
      Begin VB.Label lblDatabaseMode 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H0080FF80&
         Height          =   300
         Left            =   5505
         TabIndex        =   23
         Top             =   150
         Width           =   90
      End
      Begin VB.Label lblOrg_name 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         BeginProperty Font 
            Name            =   "AngsanaUPC"
            Size            =   15.75
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C0FFC0&
         Height          =   435
         Left            =   1575
         TabIndex        =   13
         Top             =   540
         Width           =   45
      End
      Begin VB.Label lblBudEquipType 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         BeginProperty Font 
            Name            =   "AngsanaUPC"
            Size            =   18
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   525
         Left            =   8940
         TabIndex        =   12
         Top             =   0
         Width           =   2670
      End
      Begin VB.Label lblScreenName 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "หน้าจอ"
         BeginProperty Font 
            Name            =   "AngsanaUPC"
            Size            =   20.25
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H008080FF&
         Height          =   495
         Left            =   5940
         TabIndex        =   11
         Top             =   420
         Width           =   5625
      End
      Begin VB.Label lblScreenNameShadow 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "หน้าจอ"
         BeginProperty Font 
            Name            =   "AngsanaUPC"
            Size            =   20.25
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   495
         Left            =   5970
         TabIndex        =   25
         Top             =   450
         Width           =   5625
      End
   End
   Begin VB.PictureBox ImgLogo1 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   960
      Left            =   180
      Picture         =   "frmMain.frx":27C76
      ScaleHeight     =   960
      ScaleWidth      =   4935
      TabIndex        =   6
      TabStop         =   0   'False
      Top             =   1920
      Visible         =   0   'False
      Width           =   4935
      Begin VB.Timer tmrClock 
         Interval        =   60000
         Left            =   0
         Top             =   0
      End
   End
   Begin VB.PictureBox picHide 
      AutoSize        =   -1  'True
      BorderStyle     =   0  'None
      Height          =   270
      Left            =   11280
      Picture         =   "frmMain.frx":29D3C
      ScaleHeight     =   270
      ScaleWidth      =   285
      TabIndex        =   5
      TabStop         =   0   'False
      Top             =   60
      Width           =   285
   End
   Begin VB.PictureBox PicClose 
      AutoSize        =   -1  'True
      BorderStyle     =   0  'None
      Height          =   270
      Left            =   11610
      Picture         =   "frmMain.frx":2A1B1
      ScaleHeight     =   270
      ScaleWidth      =   285
      TabIndex        =   4
      TabStop         =   0   'False
      Top             =   60
      Width           =   285
   End
   Begin EMS.cStatusBar cStatusBar1 
      Height          =   465
      Left            =   45
      TabIndex        =   7
      TabStop         =   0   'False
      Top             =   8565
      Width           =   11940
      _ExtentX        =   21061
      _ExtentY        =   820
   End
   Begin RichTextLib.RichTextBox lblDisplay_msg 
      Height          =   4380
      Left            =   900
      TabIndex        =   21
      Top             =   1840
      Width           =   10515
      _ExtentX        =   18547
      _ExtentY        =   7726
      _Version        =   393217
      BorderStyle     =   0
      ReadOnly        =   -1  'True
      ScrollBars      =   3
      Appearance      =   0
      TextRTF         =   $"frmMain.frx":2A664
   End
   Begin EMS.ComboSelect cboMain 
      Height          =   315
      Left            =   6720
      TabIndex        =   24
      Top             =   8100
      Visible         =   0   'False
      Width           =   375
      _ExtentX        =   661
      _ExtentY        =   556
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "ระบบบริหารเครื่องจักรกล - ระบบบริหารการเช่าเครื่องจักรกล"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   222
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   225
      Left            =   90
      TabIndex        =   20
      Top             =   90
      Width           =   7035
   End
   Begin VB.Image imgBorderRight 
      Height          =   8640
      Left            =   11925
      Stretch         =   -1  'True
      Top             =   360
      Width           =   75
   End
   Begin VB.Image imgTopbar 
      Height          =   375
      Left            =   0
      Top             =   0
      Width           =   12015
   End
   Begin VB.Image ImgBorderLeft 
      Height          =   8640
      Left            =   0
      Stretch         =   -1  'True
      Top             =   390
      Width           =   75
   End
   Begin VB.Label lblScreenNameHide 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      Caption         =   "หน้าจอ"
      BeginProperty Font 
         Name            =   "AngsanaUPC"
         Size            =   20.25
         Charset         =   222
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000C0&
      Height          =   525
      Left            =   5220
      TabIndex        =   9
      Top             =   1860
      Visible         =   0   'False
      Width           =   6420
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      Caption         =   "สำนักเครื่องกลและสื่อสาร"
      BeginProperty Font 
         Name            =   "AngsanaUPC"
         Size            =   15.75
         Charset         =   222
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00808080&
      Height          =   435
      Left            =   9540
      TabIndex        =   8
      Top             =   2520
      Visible         =   0   'False
      Width           =   2205
   End
End
Attribute VB_Name = "frmMain"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit


Private Declare Function ReleaseCapture Lib "user32" () As Long
Private Declare Function SendMessage Lib "user32" Alias "SendMessageA" (ByVal hWnd As Long, ByVal wMsg As Long, ByVal wParam As Long, lParam As Any) As Long
Private Const HTCAPTION = 2
Private Const WM_NCLBUTTONDOWN = &HA1

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmMain"
Private Const SCREEN_ID = "EMSM200"
Private Const TITLE_NAME = "ระบบบริหารการเช่าเครื่องจักรกล"

Private mFileID As String
Private mFileType As String
Private mCon_id As String

Private Sub cmdExit_Click()
    End
End Sub

Private Sub cmdLogOut_Click()
    ' ต้องการให้อยู่บนหน้าหลัก
    Call Openform_Child(frmEMSM201, frmMain.hWnd, True)
End Sub

Private Sub cmdEndProgram_Click()
On Error GoTo ErrHandle

   Unload Me
   Call EndProgram
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdEndProgram_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEnd_Program_Click()
On Error GoTo ErrHandle
   Unload Me
   Call EndProgram
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdEnd_Program_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdLogin_Click()
On Error GoTo ErrHandle
   Dim retCode As String
   Dim retMsg As String
   Dim retError As String
   
   Dim retCalMonth As String
   Dim retCalYear As String
   
   Dim warningCount As Long
'   Dim str As String
'   Dim result As VbMsgBoxResult
   
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not ValidateData Then GoTo BEFORE_EXIT
   If Not CheckLogin(Trim$(txtUsername.Text), Trim$(txtPassword.Text), retCode, retMsg) Then
      mLock.UnlockUI
      If txtPassword.Enabled Then txtPassword.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If val(retCode) = RET_CODE_PASSWORD_EXPIRE Then
      Call GetResMsg(0, retMsg, , vbCritical, MSG_TITLE_CRITICAL)
      mLock.UnlockUI
      Screen.MousePointer = vbDefault
      frmChangePassword.show vbModal
      GoTo BEFORE_EXIT
    End If
    
    If val(retCode) = RET_CODE_WARNING_CHANGE_PASSWORD Then
      mLock.UnlockUI
      If MsgBox(GetMsg(Confirm_Change_Password, retMsg), vbYesNo + vbQuestion + vbDefaultButton2, "ยืนยัน") = vbYes Then
         Screen.MousePointer = vbDefault
         frmChangePassword.show vbModal
         GoTo BEFORE_EXIT
      End If
    End If
    
   gUserName = gUser.UserName
   cStatusBar1.User = gUser.UserName
   lblOrg_name.Caption = gUser.Org_FullName

   Set gCboOfficer = cboMain
   Call LstOfficerComboSelect(gCboOfficer, gUser.ORG_ID)
   
   warningCount = CheckListWarning()
   
   'Todo : Comment ไว้ก่อน รอ Deploy ปี 2561 ค่อยเอา Comment ออก
   If CheckCalRentError(warningCount) > 0 Then
      fraLogin.Visible = False
      Me.MousePointer = vbDefault
      GoTo BEFORE_EXIT
   End If

   Call ShowWarning(warningCount)
   
   Me.MousePointer = vbDefault
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdLockin_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Public Sub ShowWarning(warningCount As Long)
On Error GoTo ErrHandle
   Dim str As String
   Dim result As VbMsgBoxResult
   
   If warningCount > 0 Then
      str = "มีงานค้าง ต้องการดำเนินการต่อหรือไม่"
      result = MsgBox(str, vbYesNo, "แจ้งเตือนงานค้างดำเนินการ")

      If result = vbYes Then
         Call Openform_Child(frmEMSS250, , True)
      Else
         Call Openform_Child(frmEMSM201, , True)
      End If
   Else
      Call Openform_Child(frmEMSM201, , True)
   End If
   
   fraLogin.Visible = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowWarnning")
   Err.Raise gErrhandler.LastErrNo, "ShowWarnning", gErrhandler.LastErrMsg
End Sub

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
  If Not printNotice(CommonDialog1, lblDisplay_msg, APP_CODE) Then GoTo BEFORE_EXIT
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdPrint_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   
   ' Test Msk Box
   
'   Dim tmpStr As String
'   tmpStr = "151-00  [ ศูนย์สร้างทางลำปาง ] \n152-00  [ สำนักงานทางหลวงตาก ] \n156-00  [ สำนักงานทางหลวงกระบี่(สุราษฏร์ธานี) ] " & _
'                "158-00  [ ศูนย์สร้างทางกาญจนบุรี ] \n310-00  [ สำนักทางหลวงที่\xA015(สงขลา) ] \n311-00  [ แขวงการทางสงขลาที่1 ] \n " & _
'                "312-00  [ แขวงการทางยะลา ] \n313-00  [ แขวงการทางปัตตานี ] \n314-00  [ แขวงการทางพัทลุง ] \n317-00  [ แขวงการทางนราธิวาส ] \n" & _
'                "319-00  [ สำนักงานบำรุงทางสงขลาที่\xA02 ] \n324-00  [ แขวงการทางภูเก็ต ] \n333-00  [ แขวงการทางประจวบคีรีขันธ์ ] \n" & _
'                "410-00  [ สำนักทางหลวงที่\xA011(กรุงเทพฯ) ] \n415-00  [ แขวงการทางสมุทรสาคร ] \n426-00  [ แขวงการทางระยอง ] \n " & _
'                "428-00  [ สำนักงานบำรุงทางชลบุรีที่\xA02\xA0 ] \n445-00  [ แขวงการทางกาญจนบุรี - สุพรรณบุรีที่ 2 ] \n523-00  [ แขวงการทางลำปางที่1 ] \n " & _
'                "530-00  [ สำนักทางหลวงที่\xA02(แพร่) ] \n535-00  [ แขวงการทางพะเยา ] \n536-00  [ แขวงการทางน่านที่ 1 ] \n537-00  [ แขวงการทางเชียงรายที่ 2 ] \n " & _
'                "550-00  [ สำนักทางหลวงที่\xA06(เพชรบูรณ์) ] \n555-00  [ แขวงการทางเลยที่\xA02 ] \n610-00  [ สำนักทางหลวงที่\xA08(นครราชสีมา) ] \n " & _
'                "611-00  [ แขวงการทางนครราชสีมาที่\xA01 ] \n 612-00  [ แขวงการทางนครราชสีมาที่\xA02 ] \n615-00  [ แขวงการทางสุรินทร์ ] \n618-00  [ แขวงการทางปราจีนบุรี ] \n " & _
'                "620-00  [ สำนักทางหลวงที่\xA05(ขอนแก่น) ] \n622-00  [ แขวงการทางมหาสารคาม ] \n623-00  [ แขวงการทางอุดรธานี ] \n624-00  [ สำนักงานบำรุงทางอุดรธานีที่\xA02 ] \n626-00  [ แขวงการทางชัยภูมิ ] \n627-00  [ แขวงการทางขอนแก่นที่ 2 ] \n628-00  [ แขวงการทางขอนแก่นที่\xA03 ] \n629-00  [ สำนักงานบำรุงทางหนองบัวลำภู ] \n630-00  [ สำนักทางหลวงที่\xA07(อุบลราชธานี) ] \n631-00  [ แขวงการทางอุบลราชธานีที่\xA01 ] \n638-00  [ แขวงการทางศรีสะเกษ ] \n639-00  [ แขวงการทางมุกดาหาร ] \n640-00  [ สำนักทางหลวงที่\xA03(สกลนคร) ] \n642-00  [ แขวงการทางสกลนครที่\xA02 ] \n643-00  [ แขวงการทางหนองคายที่\xA02 ] \n644-00  [ แขวงการทางนครพนม ] \n719-00  [ ศูนย์สร้างและบูรณะสะพานที่\xA02(ขอนแก่น) ] \n755-00  [ ศูนย์สร้างและบูรณะสะพานที่\xA03(ปทุมธานี) ] \n636-00  [ สำนักงานบำรุงทางศรีสะเกษที่ 2 ] \n614-00  [ สำนักงานบำรุงทางนครราชสีมาที่ 3 ] \n"
'
'   tmpStr = Replace(tmpStr, "\n", Chr$(13) & Chr$(10))
'   Call GetMsg(RET_INVALID_PRECONDITION, , tmpStr)
'   'Call MsgBox(tmpStr)
'
'
   '#### 15/12/2010
   Set gSASc = frmGhost.SASc_51
   Call CreateLog(gSASc)
   
   ' set ตำแหน่รง หน้าจอ
   cStatusBar1.FormNo = SCREEN_ID
   lblScreenName.Caption = TITLE_NAME
   imgTopbar.Picture = LoadResPicture("TITLE_BAR", 0)
   ImgBorderLeft.Picture = LoadResPicture("VERTICLE_BAR", 0)
   imgBorderRight.Picture = LoadResPicture("VERTICLE_BAR", 0)
   Me.Move 0, 0, ScaleX(SCREEN_WIDTH, vbPixels, vbTwips), ScaleY(SCREEN_HEIGHT, vbPixels, vbTwips)
   Call CenterForm(Me)
   Call InitForm_Style(Me)
   Call Get_Default_Username(txtUsername)
   
   lblOrg_name.ForeColor = COLOR_HEADER_ORG_NAME
   lblBudEquipType.ForeColor = COLOR_HEADER_BUDGET_EQUIP_TYPE
   lblScreenName.ForeColor = COLOR_HEADER_SCREEN_NAME
'   lblDatabaseMode.ForeColor = COLOR_HEADER_DATABASE_MODE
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


Private Sub MoveForm()
On Error GoTo ErrHandle
   Dim r As Long
   r = ReleaseCapture()
   r = SendMessage(hWnd, WM_NCLBUTTONDOWN, HTCAPTION, 0)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MoveForm")
   Err.Raise gErrhandler.LastErrNo, "MoveForm", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Call ModDisConnect
   Call TerminateMain
   If Not mLock Is Nothing Then Set mLock = Nothing
   If Not frmMain Is Nothing Then Set frmMain = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub imgTopbar_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
On Error GoTo ErrHandle
    Call MoveForm
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "imgTopbar_MouseMove")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

ValidateData = False

If Trim$(txtUsername.Text) = "" Or Trim$(txtPassword.Text) = "" Then

   MsgBox "ชื่อผู้ใช้ / รหัสผ่าน ไม่ถูกต้อง", vbExclamation
   mLock.UnlockUI
   If txtUsername.Text = "" Then
      txtUsername.SetFocus
   Else
      txtPassword.SetFocus
   End If
   GoTo BEFORE_EXIT
      
End If

ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub lblScreenName_Change()
On Error GoTo ErrHandle
   lblScreenNameHide.Caption = lblScreenName.Caption
   Call SetLabelScreenName(lblScreenName, lblOrg_name, lblScreenNameShadow)
BEFORE_EXIT:
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "lblScreenName_Change")
    Err.Raise gErrhandler.LastErrNo, "lblScreenName_Change", gErrhandler.LastErrMsg
End Sub

Private Sub PicClose_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not gWaitCallService Then
      If Forms.count <> 1 Then
          If Not MsgBox_UnloadProgram Then GoTo BEFORE_EXIT
          Call ModDisConnect
          Unload Me
          TerminateMain
      Else
          Call ModDisConnect
          Unload Me
          TerminateMain
      End If
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "PicClose_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub picHide_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Me.WindowState = vbMinimized
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "picHide_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub





Private Sub txtPassword_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtPassword)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPassword_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


   

Private Sub txtUsername_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtUsername)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtUsername_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Function CheckListWarning() As Long
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   Dim sData As String
   Dim Cnt As Long
   Dim i As Long

   'ข้อมูลสำหรับเก็บลง pipe
   Dim out_CNT As String
  
   'ตัวเลขบอกลำดับข้อมูลบน pipe
   Dim lng_CNT As Long
   Dim blnEOF As Boolean

   Me.MousePointer = vbHourglass
   mLock.LockUI
   
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", "F") Then GoTo BEFORE_EXIT
   If Not modUtil.CallService(gSASc, "E2_LstWarning", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSASc, rcode, , , False) Then GoTo BEFORE_EXIT
   
   RowCount = val(SASDGetValue(gSASc, rcode, "ROWS"))

   CheckListWarning = RowCount
   
   Me.MousePointer = vbNormal
   
   mLock.UnlockUI
   
BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "CheckListWarning")
   Err.Raise gErrhandler.LastErrNo, "CheckListWarning", gErrhandler.LastErrMsg
End Function

Private Function CheckCalRentError(warningCount As Long) As Long
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long

   Dim retMsg As String
   Dim errMsg As String
   Dim CalMonth As Integer
   Dim CalYear As Integer

   Me.MousePointer = vbHourglass
   mLock.LockUI
   
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "RENT_ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", gBudgetEquipType.NonGov_Code) Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSASc, "E2_LstCalRentError", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSASc, rcode, , , False) Then GoTo BEFORE_EXIT
   
   retMsg = SASDGetValue(gSASc, rcode, "RET_MSG")
   errMsg = SASDGetValue(gSASc, rcode, "ERROR_MSG")
   CalMonth = SASDGetValue(gSASc, rcode, "MONTH")
   CalYear = SASDGetValue(gSASc, rcode, "YEAR")
   
   If Trim$(errMsg) <> "" Then
   
      gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code
      Call GetResMsg(0, retMsg, , vbOKOnly, MSG_TITLE_INFORMATION)
      With frmEMSS205
         .CallFromLogin = True
         .HaveWarnCount = IIf(warningCount > 0, True, False)
         .CalMonth = val(CalMonth)
         .CalYear = val(CalYear)
      End With
      Call Openform_Child(frmEMSS205, , True)
   
      CheckCalRentError = 1
   Else
      CheckCalRentError = 0
   End If

   Me.MousePointer = vbNormal
   
   mLock.UnlockUI
   
BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "CheckCalRentError")
   Err.Raise gErrhandler.LastErrNo, "CheckCalRentError", gErrhandler.LastErrMsg
End Function
