VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Object = "{3B7C8863-D78F-101B-B9B5-04021C009402}#1.2#0"; "RICHTX32.OCX"
Begin VB.Form frmMain 
   AutoRedraw      =   -1  'True
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "ระบบทะเบียนเครื่องจักรกล"
   ClientHeight    =   9690
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   12255
   Icon            =   "frmMain.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   ScaleHeight     =   9690
   ScaleWidth      =   12255
   Begin MSComDlg.CommonDialog CommonDialog1 
      Left            =   6060
      Top             =   8010
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.CommandButton cmdPrint 
      Height          =   420
      Index           =   0
      Left            =   10950
      Picture         =   "frmMain.frx":164A
      Style           =   1  'Graphical
      TabIndex        =   21
      TabStop         =   0   'False
      Top             =   1410
      Width           =   495
   End
   Begin VB.Frame fraStatus 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   2085
      Left            =   240
      TabIndex        =   17
      Top             =   6360
      Width           =   6885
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
         Left            =   0
         TabIndex        =   24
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
         Left            =   30
         TabIndex        =   18
         Top             =   1680
         Width           =   4875
      End
   End
   Begin VB.Frame fraLogin 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   2085
      Left            =   7200
      TabIndex        =   13
      Top             =   6330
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
      Begin VB.CommandButton cmdLogIn 
         Caption         =   "เข้าสู่ระบบ"
         Height          =   345
         Left            =   1500
         TabIndex        =   2
         Top             =   1620
         Width           =   1125
      End
      Begin VB.CommandButton cmdEndProgram 
         Caption         =   "จบโปรแกรม"
         Height          =   345
         Left            =   2730
         TabIndex        =   3
         Top             =   1620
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
         TabIndex        =   16
         Top             =   120
         Width           =   3645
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
         TabIndex        =   15
         Top             =   600
         Width           =   945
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
         TabIndex        =   14
         Top             =   1050
         Width           =   945
      End
   End
   Begin VB.PictureBox PicClose 
      AutoSize        =   -1  'True
      BorderStyle     =   0  'None
      Height          =   270
      Left            =   11640
      Picture         =   "frmMain.frx":17A2
      ScaleHeight     =   270
      ScaleWidth      =   285
      TabIndex        =   7
      TabStop         =   0   'False
      Top             =   60
      Width           =   285
   End
   Begin VB.PictureBox picHide 
      AutoSize        =   -1  'True
      BorderStyle     =   0  'None
      Height          =   270
      Left            =   11280
      Picture         =   "frmMain.frx":1C55
      ScaleHeight     =   270
      ScaleWidth      =   285
      TabIndex        =   6
      TabStop         =   0   'False
      Top             =   60
      Width           =   285
   End
   Begin EMS.cStatusBar cStatusBar1 
      Height          =   465
      Left            =   45
      TabIndex        =   8
      TabStop         =   0   'False
      Top             =   8580
      Width           =   11940
      _ExtentX        =   21061
      _ExtentY        =   820
   End
   Begin VB.PictureBox ImgLogo 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   960
      Left            =   60
      Picture         =   "frmMain.frx":20CA
      ScaleHeight     =   960
      ScaleWidth      =   11865
      TabIndex        =   9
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
         ForeColor       =   &H00C0FFFF&
         Height          =   495
         Left            =   9180
         TabIndex        =   12
         Top             =   420
         Width           =   2385
      End
      Begin VB.Label lblBudEquipType 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "เงินทุนหมุนเวียน"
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
         TabIndex        =   11
         Top             =   0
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
         ForeColor       =   &H00C0FFC0&
         Height          =   435
         Left            =   1575
         TabIndex        =   10
         Top             =   540
         Width           =   45
      End
   End
   Begin RichTextLib.RichTextBox lblDisplay_msg 
      Height          =   4380
      Left            =   900
      TabIndex        =   20
      Top             =   1840
      Width           =   10515
      _ExtentX        =   18547
      _ExtentY        =   7726
      _Version        =   393217
      BorderStyle     =   0
      ReadOnly        =   -1  'True
      ScrollBars      =   3
      Appearance      =   0
      TextRTF         =   $"frmMain.frx":2859E
   End
   Begin EMS.ComboSelect cboMain 
      Height          =   315
      Left            =   6690
      TabIndex        =   22
      Top             =   8130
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
   Begin VB.Label lblBranch 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "แขวงการทางสระบุรี สำนักทางหลวงที่ 9"
      BeginProperty Font 
         Name            =   "AngsanaUPC"
         Size            =   15.75
         Charset         =   222
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C04411&
      Height          =   435
      Left            =   1680
      TabIndex        =   4
      Top             =   1320
      Visible         =   0   'False
      Width           =   3975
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
      Left            =   10980
      TabIndex        =   19
      Top             =   1350
      Width           =   825
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "ระบบบริหารเครื่องจักรกล - ระบบทะเบียนเครื่องจักรกล"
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
      TabIndex        =   5
      Top             =   90
      Width           =   5685
   End
   Begin VB.Image ImgBorderLeft 
      Height          =   8640
      Left            =   0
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
   Begin VB.Image imgBorderRight 
      Height          =   8640
      Left            =   11925
      Stretch         =   -1  'True
      Top             =   360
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
Private Declare Function SendMessage Lib "user32" Alias "SendMessageA" (ByVal hwnd As Long, ByVal wMsg As Long, ByVal wParam As Long, lParam As Any) As Long
Private Const HTCAPTION = 2
Private Const WM_NCLBUTTONDOWN = &HA1

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmMain"
Private Const SCREEN_ID = "EMSM100"
Private Const TITLE_NAME = "ระบบทะเบียนเครื่องจักรกล"

Private str As String
Private result As VbMsgBoxResult

Private Sub cmdExit_Click()
On Error GoTo ErrHandle

    Unload Me
    Call EndProgram
    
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

    Call Openform_Child(frmEMSM101, frmMain.hwnd, True)
    
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdLogout_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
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

Private Sub cmdLockin_Click()
On Error GoTo ErrHandle
      Dim retCode As String
    Dim retMsg As String
    If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not ValidateData Then GoTo BEFORE_EXIT
   If Not CheckLogin(Trim$(txtUsername.Text), Trim$(txtPassword.Text), retCode, retMsg) Then
      mLock.UnlockUI
      If txtPassword.enabled Then txtPassword.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If val(retCode) = RET_CODE_PASSWORD_EXPIRE Then
      Call GetResMsg(0, retMsg, , vbCritical, MSG_TITLE_CRITICAL)
      mLock.UnlockUI
      Screen.MousePointer = vbDefault
      frmChangePassword.TempUser = txtUsername.Text
      frmChangePassword.Show vbModal
      GoTo BEFORE_EXIT
    End If
    
    If val(retCode) = RET_CODE_WARNING_CHANGE_PASSWORD Then
      mLock.UnlockUI
      If MsgBox(GetMsg(Confirm_Change_Password, retMsg), vbYesNo + vbQuestion + vbDefaultButton2, "ยืนยัน") = vbYes Then
         Screen.MousePointer = vbDefault
         frmChangePassword.TempUser = txtUsername.Text
         frmChangePassword.Show vbModal
         GoTo BEFORE_EXIT
      End If
    End If
    
   gUserName = gUser.UserName
   cStatusBar1.User = gUser.UserName
   lblOrg_name.Caption = gUser.Org_FullName
   
   Call CheckEQDisposalNoConfirm

'   Call Openform_Child(frmEMSM101, frmMain.hwnd, True)
   Call Openform_Child(frmEMSM101, , True)
   
   fraLogin.Visible = False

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

Private Sub cmdLogIn_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call E1_LogIn
   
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
Private Function E1_LogIn() As Boolean
On Error GoTo ErrHandle

   Dim retCode As String
   Dim retMsg As String
   If Not ValidateData Then GoTo BEFORE_EXIT
   If Not CheckLogin(Trim$(txtUsername.Text), Trim$(txtPassword.Text), retCode, retMsg) Then
      mLock.UnlockUI
      txtUsername.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   
   If val(retCode) = RET_CODE_PASSWORD_EXPIRE Then
      Call GetResMsg(0, retMsg, , vbCritical, MSG_TITLE_CRITICAL)
      mLock.UnlockUI
      Screen.MousePointer = vbDefault
      frmChangePassword.TempUser = txtUsername.Text
      frmChangePassword.Show vbModal
      GoTo BEFORE_EXIT
    End If
    
    If val(retCode) = RET_CODE_WARNING_CHANGE_PASSWORD Then
      mLock.UnlockUI
      If MsgBox(GetMsg(Confirm_Change_Password, retMsg), vbYesNo + vbQuestion + vbDefaultButton2, "ยืนยัน") = vbYes Then
         Screen.MousePointer = vbDefault
         frmChangePassword.TempUser = txtUsername.Text
         frmChangePassword.Show vbModal
         GoTo BEFORE_EXIT
      End If
    End If

   gUserName = gUser.UserName
   cStatusBar1.User = gUser.UserName
   lblOrg_name.Caption = gUser.Org_FullName
   
   Call CheckEQDisposalNoConfirm

   Set gCboOfficer = cboMain
   Call LstOfficerComboSelect(gCboOfficer, gUser.Org_ID)

   If CheckEquip() > 0 Then
      str = "มีงานค้าง ต้องการดำเนินการต่อหรือไม่"
      result = MsgBox(str, vbYesNo, "แจ้งเตือนงานค้างดำเนินการ")

      If result = vbYes Then
         Call Openform_Child(frmEMSS180, , True)
      Else
         Call Openform_Child(frmEMSM101, , True)
      End If
   Else
      Call Openform_Child(frmEMSM101, , True)
   End If

   
   fraLogin.Visible = False
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "E1_LogIn")
   Err.Raise gErrhandler.LastErrNo, "E1_LogIn", gErrhandler.LastErrMsg
End Function
Private Sub cmdPrint_Click(Index As Integer)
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
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If

   'taweewat 23/07/2004
   'SmartUpdate.start APP_CODE, App.Major, App.Minor, App.Revision, 0
   
'
'   Dim pMsgDetail As String
'   pMsgDetail = "จำนวนเท่าของอายุการใช้งานมาตรฐาน" & vbNewLine & "กรุณากำหนดจำนวนเท่าของอายุการใช้งานมาตรฐานก่อน"
'  ' Call MsgBox(GetMsg(Invalid_Data, pMsgDetail), vbInformation, MSG_TITLE_CRITICAL)
'   Call GetResMsg(0, GetMsg(No_Data_Found, pMsgDetail), , vbInformation, MSG_TITLE_INFORMATION)

   
   '#### 15/12/2010 ####
   Set gSaSc = frmGhost.SASc_51
   Call CreateLog(gSaSc)
   ' set ตำแหน่รง หน้าจอ
   cStatusBar1.FormNo = SCREEN_ID
   lblScreenName.Caption = TITLE_NAME
   lblBudEquipType = ""
   imgTopbar.Picture = LoadResPicture("TITLE_BAR", 0)
   ImgBorderLeft.Picture = LoadResPicture("VERTICLE_BAR", 0)
   imgBorderRight.Picture = LoadResPicture("VERTICLE_BAR", 0)
   Me.Move 0, 0, ScaleX(SCREEN_WIDTH, vbPixels, vbTwips), ScaleY(SCREEN_HEIGHT, vbPixels, vbTwips)
   Call CenterForm(Me)
   Call InitForm_Style(Me)
   Call Get_Default_Username(txtUsername)
   '*** Mod Design ***
   'frmMain.Top = 130
   'frmMain.left = 1400
   '*********************
   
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
   r = SendMessage(hwnd, WM_NCLBUTTONDOWN, HTCAPTION, 0)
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
   Call SetLabelScreenName(lblScreenName, lblOrg_name)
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

Private Sub CheckEQDisposalNoConfirm()
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim sData As String
Dim s As String
Dim lRows As Long
Dim lCols As Long
Dim bFound As Boolean
Dim i As Long
Dim bEOF As Boolean
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE_SCODE", gUser.Org_Code & gUser.Org_SubCode) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", "F") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", "L") Then GoTo BEFORE_EXIT
   ' If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "E1_SrhEQDisposalNoConfirm", pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   sData = gSaSc.SASDGetValue(rcode, "RET_CODE")
   If Not SASDShow_Return_Get(gSaSc, rcode, , , False) Then
      GoTo BEFORE_EXIT
   End If

   Dim aP126DocNo() As String
   Dim nP126DocNo As Integer
   
   sData = gSaSc.SASDGetValue(rcode, "ROW_COUNT")
   RowCount = val(sData)
   For lRows = 0 To RowCount - 1
      lCols = 1
      ReDim Preserve aP126DocNo(lRows + 1) As String
      
      sData = SASDGetValue_Array(gSaSc, rcode, "RECORD", lRows)
      
      s = GetParam(sData, lCols, bEOF) 'ORG_ID
      s = GetParam(sData, lCols, bEOF) 'ORG_CODE_SCODE
      s = GetParam(sData, lCols, bEOF) 'BUDGET_YEAR
      s = ThaiDate(GetParam(sData, lCols, bEOF)) 'P126_DOC_DATE
      
      bFound = False
      s = GetParam(sData, lCols, bEOF) 'P126_DOC_NO
      
      aP126DocNo(lRows) = s
      
      If bEOF Then Exit For
   Next lRows
   
   If RowCount > 0 Then
      s = "เลขที่ พ.126 ที่ยังไม่ยืนยันการรับรอง "
      For i = 0 To RowCount - 1
         If i > 0 Then s = s & ", "
         s = s & aP126DocNo(i)
      Next
      MsgBox s
   End If
      
BEFORE_EXIT:
   Call gSaSc.SASDFree(pSASD)
   Exit Sub
ErrHandle:
   Call gSaSc.SASDFree(pSASD)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Sub

Private Function CheckEquip() As Long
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

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", "F") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", "2") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT

   If Not modUtil.CallService(gSaSc, "E1_LstWarning", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_List(gSaSc, rcode) Then GoTo BEFORE_EXIT

   RowCount = val(SASDGetValue(gSaSc, rcode, ROW_COUNT))


   CheckEquip = RowCount

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "CheckEquip")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function
