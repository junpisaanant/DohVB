VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Object = "{3B7C8863-D78F-101B-B9B5-04021C009402}#1.2#0"; "RICHTX32.OCX"
Begin VB.Form frmMain 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "ระบบควบคุมพัสดุ"
   ClientHeight    =   9075
   ClientLeft      =   1170
   ClientTop       =   765
   ClientWidth     =   12075
   Icon            =   "frmMain.frx":0000
   LinkTopic       =   "Form3"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   9075
   ScaleWidth      =   12075
   Begin VB.CommandButton cmdPrint 
      Height          =   420
      Left            =   10950
      Picture         =   "frmMain.frx":164A
      Style           =   1  'Graphical
      TabIndex        =   21
      TabStop         =   0   'False
      Top             =   1410
      Width           =   495
   End
   Begin VB.Timer tmrTerminate 
      Interval        =   500
      Left            =   7920
      Top             =   4440
   End
   Begin VB.Frame fraLogin 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   2085
      Left            =   7380
      TabIndex        =   15
      Top             =   6435
      Width           =   4485
      Begin EMS.SmartTextBox txtUserName 
         Height          =   315
         Left            =   1395
         TabIndex        =   0
         Top             =   570
         Width           =   2670
         _ExtentX        =   4710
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
      Begin VB.CommandButton cmdLogIn 
         Caption         =   "เข้าสู่ระบบ"
         Height          =   345
         Left            =   1500
         TabIndex        =   2
         Top             =   1620
         Width           =   1125
      End
      Begin VB.CommandButton cmdExit 
         Caption         =   "จบโปรแกรม"
         Height          =   345
         Left            =   2730
         TabIndex        =   3
         Top             =   1620
         Width           =   1125
      End
      Begin EMS.SmartTextBox txtPassword 
         Height          =   315
         Left            =   1395
         TabIndex        =   1
         Top             =   1035
         Width           =   2670
         _ExtentX        =   4710
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
         PasswordChar    =   "*"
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
         Left            =   135
         TabIndex        =   16
         Top             =   1005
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
         Left            =   135
         TabIndex        =   17
         Top             =   540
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
         Left            =   585
         TabIndex        =   18
         Top             =   90
         Width           =   3645
      End
   End
   Begin VB.PictureBox ImgLogo1 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   915
      Left            =   135
      Picture         =   "frmMain.frx":17A2
      ScaleHeight     =   915
      ScaleWidth      =   4905
      TabIndex        =   14
      TabStop         =   0   'False
      Top             =   2070
      Visible         =   0   'False
      Width           =   4905
      Begin VB.Timer tmrClock1 
         Interval        =   60000
         Left            =   4185
         Top             =   225
      End
   End
   Begin VB.Frame fraStatus 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   2085
      Left            =   180
      TabIndex        =   12
      Top             =   6420
      Width           =   7005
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
         Left            =   150
         TabIndex        =   13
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
         Left            =   150
         TabIndex        =   25
         Top             =   1680
         Width           =   6645
      End
   End
   Begin VB.PictureBox ImgLogo 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   960
      Left            =   60
      Picture         =   "frmMain.frx":3868
      ScaleHeight     =   960
      ScaleWidth      =   11865
      TabIndex        =   8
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
         TabIndex        =   22
         Top             =   150
         Width           =   90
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
         ForeColor       =   &H0080FFFF&
         Height          =   495
         Left            =   9180
         TabIndex        =   11
         Top             =   420
         Width           =   2385
      End
      Begin VB.Label lblBudEquipType 
         Alignment       =   1  'Right Justify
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
         Height          =   525
         Left            =   8940
         TabIndex        =   10
         Top             =   60
         Width           =   2670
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
         ForeColor       =   &H00FFFFFF&
         Height          =   435
         Left            =   1575
         TabIndex        =   9
         Top             =   540
         Width           =   45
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
         Left            =   9210
         TabIndex        =   24
         Top             =   450
         Width           =   2385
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
      Top             =   90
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
      Top             =   90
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
   Begin VB.Timer tmrClock 
      Interval        =   60000
      Left            =   6030
      Top             =   0
   End
   Begin RichTextLib.RichTextBox lblDisplay_msg 
      Height          =   3405
      Left            =   960
      TabIndex        =   20
      Top             =   2700
      Width           =   10155
      _ExtentX        =   17912
      _ExtentY        =   6006
      _Version        =   393217
      BorderStyle     =   0
      Enabled         =   -1  'True
      ReadOnly        =   -1  'True
      ScrollBars      =   3
      Appearance      =   0
      TextRTF         =   $"frmMain.frx":2A664
   End
   Begin MSComDlg.CommonDialog CommonDialog1 
      Left            =   10320
      Top             =   1560
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin EMS.ComboSelect cboMain 
      Height          =   315
      Left            =   360
      TabIndex        =   23
      Top             =   3630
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
   Begin VB.Label lblScreenNameHide 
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
      ForeColor       =   &H00FFFFFF&
      Height          =   555
      Left            =   10845
      TabIndex        =   19
      Top             =   1350
      Width           =   825
   End
   Begin VB.Image Image1 
      Height          =   1005
      Left            =   90
      Picture         =   "frmMain.frx":2A6F6
      Stretch         =   -1  'True
      Top             =   2250
      Visible         =   0   'False
      Width           =   9330
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "ระบบบริหารเครื่องจักรกล - ระบบควบคุมพัสดุ"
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
      Left            =   150
      TabIndex        =   6
      Top             =   90
      Width           =   3975
   End
   Begin VB.Image imgBorderRight 
      Height          =   8640
      Left            =   11925
      Stretch         =   -1  'True
      Top             =   390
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
Private Const SCREEN_ID = "EMSM700"
Private Const TITLE_NAME = "ระบบควบคุมพัสดุ"

Private Sub cmdExit_Click()
   On Error GoTo ErrHandle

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
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdLogin_Click()
   On Error GoTo ErrHandle

   Dim retCode As String
   Dim retMsg As String
   If Not mLock.LockUI Then
      Exit Sub
   End If

   ' ต้องการให้อยู่บนหน้าหลัก
   If Not ValidateData Then GoTo BEFORE_EXIT
   gUserName = txtUserName.Text
   If Not CheckLogin(Trim$(txtUserName.Text), Trim$(txtPassword.Text), retCode, retMsg) Then GoTo BEFORE_EXIT
    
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
   fraLogin.Visible = False
    
   Set gCboOfficer = cboMain
   
   Call LstOfficerComboSelect(gCboOfficer, gUser.Org_ID)
    
   If Not AlertTransfer Then
      Call Openform_Child(frmMainMenu, , True)
   End If
 
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdLogIn_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Public Sub TerminateTest()
   Unload Me
End Sub

Private Sub cmdPrint_Click()
   On Error GoTo ErrHandle

   If Not printNotice(CommonDialog1, lblDisplay_msg, APP_CODE) Then GoTo BEFORE_EXIT

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdPrint_Click")
   Err.Raise gErrhandler.LastErrNo, "cmdPrint_Click", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Load()
   On Error GoTo ErrHandle

   Set mLock = New clsLockUI
   Call mLock.Init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Set gSASc = frmGhost.SASc_51
   Call CreateLog(gSASc)
   
   ' set ตำแหน่รง หน้าจอ
   cStatusBar1.FormNo = SCREEN_ID
   lblScreenName.Caption = TITLE_NAME
   lblOrg_name.Caption = ""
   imgTopbar.Picture = LoadResPicture("TITLE_BAR", 0)
   ImgBorderLeft.Picture = LoadResPicture("VERTICLE_BAR", 0)
   imgBorderRight.Picture = LoadResPicture("VERTICLE_BAR", 0)
   Me.Move 0, 0, ScaleX(SCREEN_WIDTH, vbPixels, vbTwips), ScaleY(SCREEN_HEIGHT, vbPixels, vbTwips)
   Call CenterForm(Me)
   Call InitForm_Style(Me)
   Call Get_Default_Username(txtUserName)
   
   lblOrg_name.ForeColor = COLOR_HEADER_ORG_NAME
   lblBudEquipType.ForeColor = COLOR_HEADER_BUDGET_EQUIP_TYPE
   lblScreenName.ForeColor = COLOR_HEADER_SCREEN_NAME
   '   lblDatabaseMode.ForeColor = COLOR_HEADER_DATABASE_MODE
   
   '*** Mod Design ***
   'frmMain.Top = 130
   'frmMain.left = 1400
   '*********************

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

   Call TerminateMain
   If Not mLock Is Nothing Then Set mLock = Nothing
   If Not gSASc Is Nothing Then
      Call DisConnect(gSASc)
   End If
   If Not frmMain Is Nothing Then Set frmMain = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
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

Private Sub imgTopbar_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
   On Error GoTo ErrHandle

   Call MoveForm

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "imgTopbar_MouseMove")
   Err.Raise gErrhandler.LastErrNo, "imgTopbar_MouseMove", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData() As Boolean
   On Error GoTo ErrHandle

   ValidateData = False

   If Trim$(txtUserName.Text) = "" Or Trim$(txtPassword.Text) = "" Then

      MsgBox "ชื่อผู้ใช้ / รหัสผ่าน ไม่ถูกต้อง", vbExclamation
      mLock.UnlockUI
      If txtUserName.Text = "" Then
         txtUserName.SetFocus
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

   If Not gWaitCallService Then

      If Not MsgBox_UnloadProgram Then GoTo BEFORE_EXIT
      If Forms.count <> 1 Then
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
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PicClose_Click")
   Err.Raise gErrhandler.LastErrNo, "PicClose_Click", gErrhandler.LastErrMsg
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
   Err.Raise gErrhandler.LastErrNo, "txtPassword_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub txtUsername_GotFocus()
   On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtUserName)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtUsername_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "txtUsername_GotFocus", gErrhandler.LastErrMsg
End Sub

Public Sub ModDisConnect()
   On Error GoTo ErrHandle

   If Not gSASc Is Nothing Then
      Call DisConnect(gSASc)
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DisConnect")
   Err.Raise gErrhandler.LastErrNo, "DisConnect", gErrhandler.LastErrMsg
End Sub

Private Function AlertTransfer() As Boolean
   On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   Dim strTmp As String
   
   AlertTransfer = False
   
   strServiceName = "E7_AlertTransfer"
   
   lngSin = gSASc.SASDAlloc
   If Not SASDClear(gSASc, lngSin) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_TYPE", "F") Then GoTo BEFORE_EXIT

   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_List(gSASc, lngSout, lngRetCode, strRetMsg, False) Then GoTo BEFORE_EXIT
   If lngRetCode <> RET_OK Then GoTo BEFORE_EXIT
   
   If MsgBox("มีเอกสารการโอน/การคืน/การจำหน่าย ที่รอรับโอน/รับคืน/จำหน่ายอยู่  ต้องการรับโอน/รับคืน/จำหน่ายหรือไม่", vbYesNo + vbQuestion + vbDefaultButton2, "แจ้งเตือนเอกสารที่รอรับโอน/รับคืน/จำหน่าย") = vbNo Then
      GoTo BEFORE_EXIT
   End If
   
   Load frmEMSS753
   frmEMSS753.FlagFromLogin = True
   Call frmEMSS753.Init(lngSout)
   Call Openform_Child(frmEMSS753)
   
   AlertTransfer = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "AlertTransfer")
   Err.Raise gErrhandler.LastErrNo, "AlertTransfer", gErrhandler.LastErrMsg
End Function
