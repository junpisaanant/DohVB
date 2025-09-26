VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Object = "{3B7C8863-D78F-101B-B9B5-04021C009402}#1.2#0"; "RICHTX32.OCX"
Begin VB.Form frmMain 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "ระบบจำหน่ายเครื่องจักรกล"
   ClientHeight    =   9540
   ClientLeft      =   1725
   ClientTop       =   1845
   ClientWidth     =   12270
   Icon            =   "frmMain.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   ScaleHeight     =   9540
   ScaleWidth      =   12270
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
   Begin EMS.ComboSelect cboMain 
      Height          =   315
      Left            =   540
      TabIndex        =   21
      Top             =   2070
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
   Begin VB.Frame fraLogin 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   2085
      Left            =   7350
      TabIndex        =   15
      Top             =   6330
      Width           =   4485
      Begin VB.CommandButton cmdExit 
         Caption         =   "จบโปรแกรม"
         Height          =   345
         Left            =   2730
         TabIndex        =   3
         Top             =   1620
         Width           =   1125
      End
      Begin VB.CommandButton cmdLogIn 
         Caption         =   "เข้าสู่ระบบ"
         Height          =   345
         Left            =   1500
         TabIndex        =   2
         Top             =   1620
         Width           =   1125
      End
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
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   10
         ScrollBars      =   0
         TabOnEnter      =   -1  'True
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
         MaxValue        =   10
         MaxLength       =   0
         ScrollBars      =   0
         TabOnEnter      =   -1  'True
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
         Left            =   480
         TabIndex        =   18
         Top             =   90
         Width           =   3645
      End
      Begin VB.Label lblUser 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "ชื่อผู้ใช้ "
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
         Left            =   270
         TabIndex        =   17
         Top             =   570
         Width           =   945
      End
      Begin VB.Label lblPassword 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "รหัสผ่าน "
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
         Left            =   270
         TabIndex        =   16
         Top             =   1020
         Width           =   945
      End
   End
   Begin VB.Frame fraStatus 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   2085
      Left            =   240
      TabIndex        =   14
      Top             =   6330
      Width           =   6705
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
         TabIndex        =   24
         Top             =   1650
         Width           =   60
      End
      Begin VB.Label lblProcess 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Ready .."
         BeginProperty Font 
            Name            =   "AngsanaUPC"
            Size            =   15.75
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000C0&
         Height          =   375
         Left            =   150
         TabIndex        =   19
         Top             =   1650
         Width           =   6285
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
      TabIndex        =   9
      TabStop         =   0   'False
      Top             =   360
      Width           =   11865
      Begin VB.Timer tmrClock 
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
      Begin VB.Label lblBranch 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "สำนักทางหลวงที่ 11 กรุงเทพฯ"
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
         Left            =   1515
         TabIndex        =   12
         Top             =   585
         Width           =   3570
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
         Height          =   420
         Left            =   9000
         TabIndex        =   11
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
         Height          =   555
         Left            =   10800
         TabIndex        =   10
         Top             =   405
         Width           =   825
      End
   End
   Begin VB.PictureBox picHide 
      AutoSize        =   -1  'True
      BorderStyle     =   0  'None
      Height          =   270
      Left            =   11250
      MouseIcon       =   "frmMain.frx":27C76
      MousePointer    =   99  'Custom
      Picture         =   "frmMain.frx":27F80
      ScaleHeight     =   270
      ScaleWidth      =   285
      TabIndex        =   8
      TabStop         =   0   'False
      Top             =   45
      Width           =   285
   End
   Begin VB.PictureBox PicClose 
      AutoSize        =   -1  'True
      BorderStyle     =   0  'None
      Height          =   270
      Left            =   11580
      MouseIcon       =   "frmMain.frx":283F5
      MousePointer    =   99  'Custom
      Picture         =   "frmMain.frx":286FF
      ScaleHeight     =   270
      ScaleWidth      =   285
      TabIndex        =   7
      TabStop         =   0   'False
      Top             =   45
      Width           =   285
   End
   Begin EMS.cStatusBar cStatusBar1 
      Height          =   450
      Left            =   125
      TabIndex        =   6
      TabStop         =   0   'False
      Top             =   8550
      Width           =   11760
      _ExtentX        =   20743
      _ExtentY        =   794
   End
   Begin VB.PictureBox ImgLogo1 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   915
      Left            =   345
      Picture         =   "frmMain.frx":28BB2
      ScaleHeight     =   915
      ScaleWidth      =   4905
      TabIndex        =   5
      TabStop         =   0   'False
      Top             =   4785
      Visible         =   0   'False
      Width           =   4905
      Begin VB.Timer tmrClock1 
         Interval        =   60000
         Left            =   4185
         Top             =   225
      End
   End
   Begin RichTextLib.RichTextBox lblDisplay_msg 
      Height          =   2835
      Left            =   1410
      TabIndex        =   20
      Top             =   1980
      Width           =   10155
      _ExtentX        =   17912
      _ExtentY        =   5001
      _Version        =   393217
      BorderStyle     =   0
      ReadOnly        =   -1  'True
      ScrollBars      =   3
      Appearance      =   0
      TextRTF         =   $"frmMain.frx":2AC78
   End
   Begin MSComDlg.CommonDialog CommonDialog1 
      Left            =   10560
      Top             =   1470
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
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
      Left            =   10890
      TabIndex        =   13
      Top             =   1305
      Width           =   825
   End
   Begin VB.Image Image1 
      Height          =   1005
      Left            =   300
      Picture         =   "frmMain.frx":2AD0A
      Stretch         =   -1  'True
      Top             =   5010
      Visible         =   0   'False
      Width           =   9330
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "ระบบบริหารเครื่องจักรกล - ระบบจำหน่ายเครื่องจักรกล"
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
      Height          =   195
      Left            =   90
      TabIndex        =   4
      Top             =   90
      Width           =   4200
   End
   Begin VB.Image ImgBorderLeft 
      Height          =   8745
      Left            =   0
      Stretch         =   -1  'True
      Top             =   390
      Width           =   135
   End
   Begin VB.Image imgTopbar 
      Height          =   375
      Left            =   0
      Top             =   0
      Width           =   12015
   End
   Begin VB.Image imgBorderRight 
      Height          =   8745
      Left            =   11880
      Stretch         =   -1  'True
      Top             =   360
      Width           =   150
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
Private Const SCREEN_ID = "EMSM800"
Private Const TITLE_NAME = "ระบบจำหน่ายเครื่องจักรกล"

Private Sub cmdExit_Click()
   On Error GoTo ErrHandle

   Call ModDisConnect
   Unload Me
   TerminateMain
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   Err.Raise gErrhandler.LastErrNo, "cmdExit_Click", gErrhandler.LastErrMsg
End Sub

Private Sub cmdLogIn_Click()
   On Error GoTo ErrHandle

   Dim retCode As String
   Dim retMsg As String
   Dim Cnt As Integer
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
      frmChangePassword.show vbModal
      GoTo BEFORE_EXIT
   End If
    
   If val(retCode) = RET_CODE_WARNING_CHANGE_PASSWORD Then
      mLock.UnlockUI
      If MsgBox(GetMsg(Confirm_Change_Password, retMsg), vbYesNo + vbQuestion + vbDefaultButton2, "ยืนยัน") = vbYes Then
         Screen.MousePointer = vbDefault
         frmChangePassword.TempUser = txtUsername.Text
         frmChangePassword.show vbModal
         GoTo BEFORE_EXIT
      End If
   End If
    
   gUserName = gUser.UserName
   lblBranch.Caption = gUser.Org_FullName
   cStatusBar1.User = gUserName
   Set gCboOfficer = cboMain
   
   Call LstOfficerComboSelect(gCboOfficer, gUser.ORG_ID)
   
   Cnt = E8_LstWarning
   If Cnt > 0 Then
      mLock.UnlockUI
      If MsgBox("พบรายการเครื่องจักรกลที่อนุมัติจำหน่าย จากศูนย์เครื่องจักรกลอื่น " & Cnt & " รายการ ต้องการทำรายการต่อ หรือไม่", vbYesNo + vbQuestion + vbDefaultButton2, "ยืนยัน") = vbYes Then
         Dim frm As frmEMSS869
         Set frm = New frmEMSS869
         frm.SetBudgetType = gConst_FUND
         frm.SetfrmMainMenu = False
         Call Openform_Child(frm, frmMain.hwnd, True)
         GoTo BEFORE_EXIT
      End If
   End If
    
   Call CheckEQDisposalNoConfirm
   Call Openform_Child(frmMainMenu, , True)
   fraLogin.Visible = False
    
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

Private Function E8_LstWarning() As Integer
   On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim Rowcount As Long
   
   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT

   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "SERVICE_OPTION", "1") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "BUDGET_EQUIP_TYPE", gConst_FUND) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, "E8_LstWarning", lngSin, lngSout, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, lngSout, , , False) Then GoTo BEFORE_EXIT
   
   Rowcount = val(SASDGetValue(gSaSc, lngSout, "CNT"))
   
   E8_LstWarning = Rowcount

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "E8_LstWarning")
   Err.Raise gErrhandler.LastErrNo, "E8_LstWarning", gErrhandler.LastErrMsg
End Function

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
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Set gSaSc = frmGhost.SASc_51
   Call CreateLog(gSaSc)
   
   lblProcess.Caption = gDBMode
   cStatusBar1.FormNo = SCREEN_ID
   lblScreenName.Caption = TITLE_NAME
   lblBranch.Caption = ""
   lblBudEquipType.Caption = ""
   imgTopbar.Picture = LoadResPicture("TITLE_BAR", 0)
   ImgBorderLeft.Picture = LoadResPicture("VERTICLE_BAR", 0)
   imgBorderRight.Picture = LoadResPicture("VERTICLE_BAR", 0)
   Me.Move 0, 0, ScaleX(SCREEN_WIDTH, vbPixels, vbTwips), ScaleY(SCREEN_HEIGHT, vbPixels, vbTwips)
   Call CenterForm(Me)
   Call InitForm_Style(Me)
   Call Get_Default_Username(txtUsername)
   
   lblBranch.ForeColor = COLOR_HEADER_ORG_NAME
   lblBudEquipType.ForeColor = COLOR_HEADER_BUDGET_EQUIP_TYPE
   lblScreenName.ForeColor = COLOR_HEADER_SCREEN_NAME
   lblDatabaseMode.ForeColor = COLOR_HEADER_DATABASE_MODE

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

   If Not mLock Is Nothing Then Set mLock = Nothing
   If Not frmMain Is Nothing Then Set frmMain = Nothing
   If Not gSaSc Is Nothing Then
      Call DisConnect(gSaSc)
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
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

Private Sub lblScreenName_Change()
   On Error GoTo ErrHandle

   lblScreenNameHide.Caption = lblScreenName.Caption
   Call SetLabelScreenName(lblScreenName, lblBranch)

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

   Me.WindowState = vbMinimized

BEFORE_EXIT:

   Exit Sub
ErrHandle:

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

   Call SetHighLightTextBox(txtUsername)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtUsername_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "txtUsername_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub CheckEQDisposalNoConfirm()
   On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim Rowcount As Long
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
   'If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "E1_SrhEQDisposalNoConfirm", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   sData = gSaSc.SASDGetValue(rcode, "RET_CODE")
   If Not SASDShow_Return_Get(gSaSc, rcode, , , False) Then
      GoTo BEFORE_EXIT
   End If

   Dim aP126DocNo(0 To 9) As String
   Dim nP126DocNo As Integer
   
   sData = gSaSc.SASDGetValue(rcode, "ROW_COUNT")
   Rowcount = val(sData)
   For lRows = 0 To Rowcount - 1
      lCols = 1
      sData = SASDGetValue_Array(gSaSc, rcode, "RECORD", lRows)
      
      s = GetParam(sData, lCols, bEOF) 'ORG_ID
      s = GetParam(sData, lCols, bEOF) 'ORG_CODE_SCODE
      s = GetParam(sData, lCols, bEOF) 'BUDGET_YEAR
      s = ThaiDate(GetParam(sData, lCols, bEOF)) 'P126_DOC_DATE
      
      bFound = False
      s = GetParam(sData, lCols, bEOF) 'P126_DOC_NO
      For i = 0 To nP126DocNo - 1
         If aP126DocNo(i) = s Then
            bFound = True
            Exit For
         End If
      Next
      If Not bFound Then
         aP126DocNo(nP126DocNo) = s
         nP126DocNo = nP126DocNo + 1
         If nP126DocNo > 10 Then
            Exit For
         End If
      End If
            
      s = Format_Machine(GetParam(sData, lCols, bEOF)) 'DOH_NO
      
      If bEOF Then Exit For
   Next lRows
   
   If nP126DocNo > 0 Then
      s = "เลขที่ พ.1-26 ที่ยังไม่ยืนยันการรับรอง "
      For i = 0 To nP126DocNo - 1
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

