VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Object = "{3B7C8863-D78F-101B-B9B5-04021C009402}#1.2#0"; "RICHTX32.OCX"
Begin VB.Form frmMain 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "ระบบการซ่อมเครื่องจักรกล"
   ClientHeight    =   9075
   ClientLeft      =   1080
   ClientTop       =   1080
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
   Begin VB.Frame fraStatus 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   2085
      Left            =   75
      TabIndex        =   17
      Top             =   6390
      Width           =   7215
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
         Top             =   1635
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
         Height          =   405
         Left            =   150
         TabIndex        =   18
         Top             =   1635
         Width           =   6075
      End
   End
   Begin VB.Frame fraLogin 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   2085
      Left            =   7380
      TabIndex        =   13
      Top             =   6390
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
         ForeColor       =   &H00FF0000&
         Height          =   495
         Left            =   585
         TabIndex        =   16
         Top             =   90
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
         ForeColor       =   &H00FF0000&
         Height          =   375
         Left            =   135
         TabIndex        =   15
         Top             =   540
         Width           =   945
      End
      Begin VB.Label Label3 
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
         ForeColor       =   &H00FF0000&
         Height          =   375
         Left            =   135
         TabIndex        =   14
         Top             =   1005
         Width           =   945
      End
   End
   Begin VB.PictureBox imgLogo 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   1020
      Left            =   60
      Picture         =   "frmMain.frx":17A2
      ScaleHeight     =   1020
      ScaleWidth      =   11865
      TabIndex        =   8
      TabStop         =   0   'False
      Top             =   360
      Width           =   11865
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
      Begin VB.Label lblShowScreenName 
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
         Left            =   10560
         TabIndex        =   11
         Top             =   420
         Width           =   825
      End
      Begin VB.Label lblOrg_Name 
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
         Left            =   1515
         TabIndex        =   10
         Top             =   555
         Width           =   45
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
         Left            =   8160
         TabIndex        =   9
         Top             =   60
         Width           =   3210
      End
   End
   Begin VB.PictureBox picHide 
      AutoSize        =   -1  'True
      BorderStyle     =   0  'None
      Height          =   270
      Left            =   11280
      Picture         =   "frmMain.frx":27C76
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
      Picture         =   "frmMain.frx":280EB
      ScaleHeight     =   270
      ScaleWidth      =   285
      TabIndex        =   4
      TabStop         =   0   'False
      Top             =   90
      Width           =   285
   End
   Begin VB.Timer tmrClock 
      Interval        =   60000
      Left            =   6030
      Top             =   0
   End
   Begin EMS.cStatusBar cStatusBar1 
      Height          =   450
      Left            =   60
      TabIndex        =   7
      TabStop         =   0   'False
      Top             =   8550
      Width           =   11860
      _ExtentX        =   20929
      _ExtentY        =   794
   End
   Begin RichTextLib.RichTextBox lblDisplay_msg 
      Height          =   2925
      Left            =   600
      TabIndex        =   19
      Top             =   2010
      Width           =   10515
      _ExtentX        =   18547
      _ExtentY        =   5159
      _Version        =   393217
      BorderStyle     =   0
      ReadOnly        =   -1  'True
      ScrollBars      =   3
      Appearance      =   0
      TextRTF         =   $"frmMain.frx":2859E
   End
   Begin EMS.ComboSelect cboMain 
      Height          =   315
      Left            =   270
      TabIndex        =   20
      Top             =   1590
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
   Begin MSComDlg.CommonDialog CommonDialog1 
      Left            =   10080
      Top             =   1500
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin EMS.ComboSelect cboEngineer 
      Height          =   315
      Left            =   810
      TabIndex        =   23
      Top             =   1590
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
      ForeColor       =   &H00FFFFFF&
      Height          =   555
      Left            =   4440
      TabIndex        =   12
      Top             =   1380
      Width           =   7125
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "ระบบบริหารเครื่องจักรกล - ระบบการซ่อมเครื่องจักรกล"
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
      Left            =   150
      TabIndex        =   6
      Top             =   90
      Width           =   4215
   End
   Begin VB.Image imgBorderRight 
      Height          =   8745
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
      Height          =   8745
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
Private Declare Function SendMessage Lib "user32" Alias "SendMessageA" (ByVal hwnd As Long, ByVal wMsg As Long, ByVal wParam As Long, lParam As Any) As Long
Private Const HTCAPTION = 2
Private Const WM_NCLBUTTONDOWN = &HA1
Private Const MODULE_NAME = "frmMain"
Private mLock As clsLockUI
Private Const TITLE_NAME = "ระบบการซ่อมเครื่องจักรกล"


Private Sub cmdExit_Click()
On Error GoTo ErrHandle

   'If Not MsgBox_UnloadProgram Then
   '   GoTo BEFORE_EXIT
   'End If
   'Call EndProgram
   If Not gSASc Is Nothing Then
      Call DisConnect(gSASc)
   End If
   Unload Me
   TerminateMain
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdLogIn_Click()
On Error GoTo ErrHandle
    Dim retCode As String
    Dim retMsg As String
    If Not mLock.lockUI Then
        Exit Sub
    End If

   If Not ValidateData Then
      GoTo BEFORE_EXIT
   End If
   
   gUserName = txtUserName.Text
   
   If Not CheckLogin(Trim$(txtUserName.Text), Trim$(txtPassword.Text), retCode, retMsg) Then
      GoTo BEFORE_EXIT
   End If
   
   If Val(retCode) = RET_CODE_PASSWORD_EXPIRE Then
      Call GetResMsg(0, retMsg, , vbCritical, MSG_TITLE_CRITICAL)
      mLock.UnlockUI
      Screen.MousePointer = vbDefault
      frmChangePassword.show vbModal
      GoTo BEFORE_EXIT
    End If
    
    If Val(retCode) = RET_CODE_WARNING_CHANGE_PASSWORD Then
      mLock.UnlockUI
      If MsgBox(GetMsg(Confirm_Change_Password, retMsg), vbYesNo + vbQuestion + vbDefaultButton2, "ยืนยัน") = vbYes Then
         Screen.MousePointer = vbDefault
         frmChangePassword.show vbModal
         GoTo BEFORE_EXIT
      End If
    End If
    
   fraLogin.Enabled = False
   fraLogin.Visible = False
   cStatusBar1.User = gUser.UserName
   lblOrg_Name.Caption = gUser.Org_FullName

   Set gCboOfficer = cboMain
   Set gCboEngineer = cboEngineer
''PENG 26/11/2553 MODIFY GLOBAL CBOSELECT OFFICE BY ORG_ID
   Call LstOfficerComboSelect(gCboOfficer, gUser.ORG_ID)
   Call LstEngineerComboSelect(gCboEngineer)
   
'   If gUser.Org_Center = "Y" Then
'      Call ListWarning
'   End If
   
    If ListWarning Then
        Call Openform_Child(frmEMSS400, , True)
    Else
        Call Openform_Child(frmMainMenu, frmMain.hwnd, True)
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

Private Function ListWarning() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim sServiceName As String
Dim rcode As Long
Dim strMsg As String

'   pSASD = gSASc.SASDAlloc
'   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
'
'   If Not modUtil.SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", "F") Then GoTo BEFORE_EXIT
'   If Not modUtil.CallService(gSASc, "E3_LstWarning", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
'
'   strMsg = SASDGetValue(gSASc, rcode, "RET_MSG_TH")
'
'   If Len(strMsg) <> 0 Then
'      Call MsgBox(strMsg, vbInformation, , , , True)
'   End If
   
   If Not E4_LstWarning(pSASD, rcode, "F") Then GoTo BEFORE_EXIT
   If Val(SASDGetValue(gSASc, rcode, "ROW_COUNT")) > 0 Then
      If MsgBox("มีงานค้าง ต้องการดำเนินการต่อหรือไม่", vbYesNo, "แจ้งเตือนงานค้างดำเนินการ") = vbNo Then
         GoTo BEFORE_EXIT
      End If
   Else
      GoTo BEFORE_EXIT
   End If
   
   ListWarning = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "ListWarning")
   err.Raise gErrhandler.LastErrNo, "ListWarning", gErrhandler.LastErrMsg
End Function

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

ValidateData = False

If Trim$(txtUserName.Text) = "" Or Trim$(txtPassword.Text) = "" Then

   MsgBox GetMsg(Invalid_UserOrPassWord), vbExclamation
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
   err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
  If Not printNotice(CommonDialog1, lblDisplay_msg, APP_CODE) Then GoTo BEFORE_EXIT
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdPrint_Click")
   err.Raise gErrhandler.LastErrNo, "cmdPrint_Click", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
   
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   
   
   Set gSASc = frmGhost.SASc_51
   Call CreateLog(gSASc)
   lblBudEquipType.Caption = ""
   lblScreenName.Caption = TITLE_NAME
   imgTopbar.Picture = LoadResPicture("TITLE_BAR", 0)
   ImgBorderLeft.Picture = LoadResPicture("VERTICLE_BAR", 0)
   imgBorderRight.Picture = LoadResPicture("VERTICLE_BAR", 0)
   Me.Move 0, 0, ScaleX(SCREEN_WIDTH, vbPixels, vbTwips), ScaleY(SCREEN_HEIGHT, vbPixels, vbTwips)
   cStatusBar1.FormNo = "เข้าสู่ระบบ"
   Call CenterForm(Me)
   Call InitForm_Style(Me)
   Call Get_Default_Username(txtUserName)
   
   lblOrg_Name.ForeColor = COLOR_HEADER_ORG_NAME
   lblBudEquipType.ForeColor = COLOR_HEADER_BUDGET_EQUIP_TYPE
   lblShowScreenName.ForeColor = COLOR_HEADER_SCREEN_NAME
'   lblDatabaseMode.ForeColor = COLOR_HEADER_DATABASE_MODE

BEFORE_EXIT:
   Exit Sub
ErrHandle:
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
   err.Raise gErrhandler.LastErrNo, "MoveForm", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set frmMain = Nothing
   If Not gSASc Is Nothing Then
    Call DisConnect(gSASc)
  End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Image1_Click()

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

Private Sub lblScreenName_Change()
On Error GoTo ErrHandle

   lblShowScreenName.Caption = lblScreenName.Caption
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "lblScreenName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub lblShowScreenName_Change()
On Error GoTo ErrHandle

   Call SetLabelScreenName(lblShowScreenName, lblOrg_Name)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "lblShowScreenName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub PicClose_Click()
On Error GoTo ErrHandle
   
If Not gWaitCallService Then

   If Forms.count <> 1 Then
      If Not MsgBox_UnloadProgram Then GoTo BEFORE_EXIT
      'Call EndProgram
      If Not gSASc Is Nothing Then
         Call DisConnect(gSASc)
      End If
      Unload Me
      TerminateMain
   Else
       'Call EndProgram
      If Not gSASc Is Nothing Then
         Call DisConnect(gSASc)
      End If
      Unload Me
      TerminateMain
   End If

End If

   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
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
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'Private Sub txtPassword_KeyDown(KeyCode As Integer, Shift As Integer)
'On Error GoTo ErrHandle
'   If Not mLock.LockUI Then
'      Exit Sub
'   End If
'
'   If KeyCode = 13 Then
'      If Not ValidateData Then
'         GoTo BEFORE_EXIT
'      End If
'
'      gUserName = txtUserName.Text
'
'      If Not CheckLogin(Trim$(txtUserName.Text), Trim$(txtPassword.Text)) Then
'         GoTo BEFORE_EXIT
'      End If
'
'      fraLogin.Enabled = False
'      fraLogin.Visible = False
'      cStatusBar1.User = gUser.UserName
'      lblOrg_Name.Caption = gUser.Org_FullName
'
'      Call Openform_Child(frmMainMenu, frmMain.hwnd, True)
'   End If
'
'BEFORE_EXIT:
'   If Not mLock Is Nothing Then mLock.UnlockUI
'   Exit Sub
'ErrHandle:
'   If Not mLock Is Nothing Then mLock.UnlockUI
'   Call gErrhandler.LogError(MODULE_NAME, "txtPassword_KeyDown")
'   MsgBox gErrhandler.LastErrMsg
'   If Not gErrhandler.WriteErrorStackTrace() Then
'      MsgBox gErrhandler.ErrorStack
'   End If
'End Sub

Private Sub txtUserName_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtUserName)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtUserName_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'Private Sub txtUserName_KeyDown(KeyCode As Integer, Shift As Integer)
'On Error GoTo ErrHandle
'   If Not mLock.LockUI Then
'      Exit Sub
'   End If
'
'   If KeyCode = 13 Then
'      If Not ValidateData Then
'         GoTo BEFORE_EXIT
'      End If
'
'      gUserName = txtUserName.Text
'
'      If Not CheckLogin(Trim$(txtUserName.Text), Trim$(txtPassword.Text)) Then
'         GoTo BEFORE_EXIT
'      End If
'
'      fraLogin.Enabled = False
'      fraLogin.Visible = False
'      cStatusBar1.User = gUser.UserName
'      lblOrg_Name.Caption = gUser.Org_FullName
'
'      Call Openform_Child(frmMainMenu, frmMain.hwnd, True)
'   End If
'
'BEFORE_EXIT:
'   If Not mLock Is Nothing Then mLock.UnlockUI
'   Exit Sub
'ErrHandle:
'   If Not mLock Is Nothing Then mLock.UnlockUI
'   Call gErrhandler.LogError(MODULE_NAME, "txtUserName_KeyDown")
'   MsgBox gErrhandler.LastErrMsg
'   If Not gErrhandler.WriteErrorStackTrace() Then
'      MsgBox gErrhandler.ErrorStack
'   End If
'End Sub
