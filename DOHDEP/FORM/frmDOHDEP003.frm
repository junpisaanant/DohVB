VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Object = "{9549825A-3FC1-4B06-A75C-63817C37DA3A}#1.0#0"; "SmartUI.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmDOHDEP003 
   AutoRedraw      =   -1  'True
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "จัดการ Deploy"
   ClientHeight    =   9435
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   14595
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   ScaleHeight     =   9435
   ScaleWidth      =   14595
   ShowInTaskbar   =   0   'False
   Begin MSComDlg.CommonDialog CommonDialog1 
      Left            =   660
      Top             =   6150
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin MSComctlLib.ProgressBar ctlProgressBar 
      Height          =   285
      Left            =   3540
      TabIndex        =   16
      Top             =   5310
      Width           =   6735
      _ExtentX        =   11880
      _ExtentY        =   503
      _Version        =   393216
      BorderStyle     =   1
      Appearance      =   0
   End
   Begin VB.Frame fraMain 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      ClipControls    =   0   'False
      Height          =   390
      Left            =   420
      TabIndex        =   17
      Top             =   7635
      Width           =   11070
      Begin VB.CommandButton cmdExit 
         Appearance      =   0  'Flat
         Caption         =   "หน้าหลัก"
         Height          =   360
         HelpContextID   =   1
         Left            =   9840
         MaskColor       =   &H80000012&
         TabIndex        =   18
         Top             =   30
         WhatsThisHelpID =   1
         Width           =   1170
      End
   End
   Begin SmartUI.SUIFrame SUIFrame3 
      Height          =   2820
      Left            =   420
      TabIndex        =   0
      TabStop         =   0   'False
      Top             =   2190
      Width           =   11025
      _ExtentX        =   19447
      _ExtentY        =   4974
      enabled         =   -1  'True
      borderstyle     =   1
      caption         =   "Deploy Application"
      BeginProperty captionfont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   222
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      captioncolor    =   0
      bordercolor1    =   4210752
      bordercolor2    =   8421504
      bordercolor3    =   14737632
      backcolor       =   16777215
      backstyle       =   1
      Begin MSMask.MaskEdBox mskStartTime 
         Height          =   315
         Left            =   4260
         TabIndex        =   9
         Top             =   1200
         Width           =   675
         _ExtentX        =   1191
         _ExtentY        =   556
         _Version        =   393216
         MaxLength       =   5
         Mask            =   "##:##"
         PromptChar      =   "_"
      End
      Begin VB.CommandButton cmdSearch 
         Appearance      =   0  'Flat
         Caption         =   "ค้นหา"
         Height          =   360
         HelpContextID   =   1
         Left            =   4620
         MaskColor       =   &H80000012&
         TabIndex        =   13
         Top             =   2310
         WhatsThisHelpID =   1
         Width           =   1170
      End
      Begin VB.CommandButton cmdAdd 
         Appearance      =   0  'Flat
         Caption         =   "เพิ่ม"
         Height          =   360
         HelpContextID   =   1
         Left            =   150
         MaskColor       =   &H80000012&
         TabIndex        =   12
         Top             =   2310
         WhatsThisHelpID =   1
         Width           =   1170
      End
      Begin VB.CommandButton cmdCancel 
         Appearance      =   0  'Flat
         Caption         =   "ยกเลิก"
         Height          =   360
         HelpContextID   =   1
         Left            =   9720
         MaskColor       =   &H80000012&
         TabIndex        =   15
         Top             =   2310
         WhatsThisHelpID =   1
         Width           =   1170
      End
      Begin VB.CommandButton cmdOK 
         Appearance      =   0  'Flat
         Caption         =   "ตกลง"
         Height          =   360
         HelpContextID   =   1
         Left            =   8550
         MaskColor       =   &H80000012&
         TabIndex        =   14
         Top             =   2310
         WhatsThisHelpID =   1
         Width           =   1170
      End
      Begin VB.ComboBox cboApp 
         Height          =   315
         ItemData        =   "frmDOHDEP003.frx":0000
         Left            =   2640
         List            =   "frmDOHDEP003.frx":0034
         Style           =   2  'Dropdown List
         TabIndex        =   4
         Top             =   810
         Width           =   2145
      End
      Begin VB.CommandButton cmdSetupFile 
         Appearance      =   0  'Flat
         Caption         =   "..."
         Height          =   315
         Left            =   7860
         MaskColor       =   &H80000012&
         TabIndex        =   11
         Tag             =   "0"
         Top             =   1530
         WhatsThisHelpID =   2
         Width           =   375
      End
      Begin VB.CommandButton cmdDate 
         Caption         =   "..."
         Height          =   315
         Index           =   0
         Left            =   3870
         TabIndex        =   8
         Top             =   1200
         Width           =   375
      End
      Begin SmartUI.SUITextCtrl txtAppVersion 
         Height          =   345
         Left            =   4950
         TabIndex        =   5
         Top             =   810
         Width           =   2385
         _ExtentX        =   4207
         _ExtentY        =   609
         enabled         =   "True"
         maxlength       =   "0"
         inputstyle      =   "1"
         passwordchar    =   ""
         BeginProperty captionfont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         captionwidth    =   "750"
         caption         =   "Version :"
         captioncolor    =   0
         backcolor       =   16777215
         BeginProperty textfont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         text            =   ""
         textcolor       =   0
         textbackcolor   =   -2147483643
         textdisablefgcolor=   0
         textdisablebkcolor=   -2147483633
         textlockedcolor =   -2147483643
         textalignment   =   0
         bordercolor     =   -2147483642
         hinttext        =   ""
         tabonenter      =   -1  'True
         locked          =   0   'False
         appearance      =   0
      End
      Begin SmartUI.SUITextCtrl txtSetupFile 
         Height          =   345
         Left            =   1290
         TabIndex        =   10
         Top             =   1530
         Width           =   6615
         _ExtentX        =   11668
         _ExtentY        =   609
         enabled         =   "True"
         maxlength       =   "1024"
         inputstyle      =   "7"
         passwordchar    =   ""
         BeginProperty captionfont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         captionwidth    =   "1300"
         caption         =   "Setup File :"
         captioncolor    =   0
         backcolor       =   16777215
         BeginProperty textfont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         text            =   ""
         textcolor       =   0
         textbackcolor   =   -2147483643
         textdisablefgcolor=   0
         textdisablebkcolor=   -2147483633
         textlockedcolor =   -2147483643
         textalignment   =   0
         bordercolor     =   -2147483642
         hinttext        =   ""
         tabonenter      =   -1  'True
         locked          =   0   'False
         appearance      =   0
      End
      Begin MSMask.MaskEdBox mskStartDate 
         Height          =   315
         Left            =   2640
         TabIndex        =   7
         Top             =   1200
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   556
         _Version        =   393216
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin SmartUI.SUITextCtrl txtDTMS_PORT 
         Height          =   345
         Left            =   5205
         TabIndex        =   2
         Top             =   480
         Width           =   1995
         _ExtentX        =   3519
         _ExtentY        =   609
         enabled         =   "False"
         maxlength       =   "0"
         inputstyle      =   "2"
         passwordchar    =   ""
         BeginProperty captionfont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         captionwidth    =   "500"
         caption         =   "Port :"
         captioncolor    =   0
         backcolor       =   16777215
         BeginProperty textfont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         text            =   ""
         textcolor       =   0
         textbackcolor   =   -2147483643
         textdisablefgcolor=   0
         textdisablebkcolor=   -2147483633
         textlockedcolor =   -2147483643
         textalignment   =   0
         bordercolor     =   -2147483642
         hinttext        =   ""
         tabonenter      =   -1  'True
         locked          =   0   'False
         appearance      =   0
      End
      Begin SmartUI.SUITextCtrl txtDTMS_IP 
         Height          =   345
         Left            =   1110
         TabIndex        =   1
         Top             =   450
         Width           =   3495
         _ExtentX        =   6165
         _ExtentY        =   609
         enabled         =   "False"
         maxlength       =   "50"
         inputstyle      =   "1"
         passwordchar    =   ""
         BeginProperty captionfont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         captionwidth    =   "1500"
         caption         =   "DTM Server IP :"
         captioncolor    =   0
         backcolor       =   16777215
         BeginProperty textfont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         text            =   ""
         textcolor       =   0
         textbackcolor   =   -2147483643
         textdisablefgcolor=   0
         textdisablebkcolor=   -2147483633
         textlockedcolor =   -2147483643
         textalignment   =   0
         bordercolor     =   -2147483642
         hinttext        =   ""
         tabonenter      =   -1  'True
         locked          =   0   'False
         appearance      =   0
      End
      Begin VB.Label lblApp 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "Application : "
         ForeColor       =   &H00000000&
         Height          =   225
         Left            =   1500
         TabIndex        =   3
         Top             =   840
         Width           =   1125
      End
      Begin VB.Label lblStartDate 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "วันเวลาที่ให้เริ่มใช้ :"
         ForeColor       =   &H00000000&
         Height          =   345
         Left            =   810
         TabIndex        =   6
         Top             =   1230
         Width           =   1785
      End
   End
   Begin VB.Label lblProgress 
      Alignment       =   1  'Right Justify
      Caption         =   "กำลัง Upload File"
      Height          =   255
      Left            =   1260
      TabIndex        =   19
      Top             =   5340
      Width           =   2145
   End
End
Attribute VB_Name = "frmDOHDEP003"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmDOHDEP003"
Private Const OBJECT_CODE = "DEPS003"

Private Enum eScreenMode
   View
   Add
End Enum

Private mLock As clsLockUI
Private mMode As eScreenMode

Private m_DTMSHost As String
Private m_DTMSPort As String
Private m_aSecApp() As SEC_APP
Private m_nSecApp As Long
Private m_AppDeploy As DEP_APP_DEPLOY

Private m_frmAppDeployList As frmAppDeployList

Public Property Get ObjCode()
   ObjCode = OBJECT_CODE
End Property

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   mLock.Init Me
   Theme_SetForm Me
   
Dim sErrMsg As String

   If Not EMS_LstCommonProperty(sErrMsg, m_DTMSHost, m_DTMSPort) Then
      Call ShowMsg(sErrMsg, vbInformation, g_SASC.fmtDBErrMsg)
      GoTo BEFORE_EXIT
   End If
   If Not SEC_LstApp(sErrMsg, m_aSecApp, m_nSecApp) Then
      Call ShowMsg(sErrMsg, vbInformation, g_SASC.fmtDBErrMsg)
      GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   On Error Resume Next
   
   Call LoadComboApp
   Call ClearAppDeploy
   Call SetMode(eScreenMode.View)
   
   lblProgress.Visible = False
   ctlProgressBar.Visible = False
   
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
   Resume BEFORE_EXIT
End Sub

Private Sub Form_Activate()
On Error Resume Next
Static bInitialized As Boolean
   If Not bInitialized Then
      bInitialized = True
      Screen.MousePointer = vbDefault
   End If
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error Resume Next
   If Not m_frmAppDeployList Is Nothing Then
      Unload m_frmAppDeployList
      Set m_frmAppDeployList = Nothing
   End If
   RestoreStatus
   Set frmDOHDEP003 = Nothing
End Sub

Private Sub LoadComboApp()
Dim i As Long
   cboApp.Clear
   cboApp.AddItem ""
   cboApp.ItemData(cboApp.ListCount - 1) = -1
   For i = 0 To m_nSecApp - 1
      cboApp.AddItem m_aSecApp(i).AppCode
      cboApp.ItemData(cboApp.ListCount - 1) = i
   Next
End Sub

Private Function FindComboApp(ByVal sAppCode As String) As Long
Dim i As Long
   FindComboApp = -1
   If Len(sAppCode) > 0 Then
      For i = 0 To cboApp.ListCount - 1
         If cboApp.List(i) = sAppCode Then
            FindComboApp = i
            Exit Function
         End If
      Next
   End If
End Function

Private Sub ClearAppDeploy(Optional ByVal bIncrementVersion As Boolean = False)
Dim sErrMsg As String
Dim sAppVersion As String
Dim lngMajor As Long
Dim lngMinor As Long
Dim lngRevision As Long
Dim k As Long
   txtDTMS_IP.Text = m_DTMSHost
   txtDTMS_PORT.Text = m_DTMSPort
   If bIncrementVersion Then
      k = GetComboItemData(cboApp)
      If k >= 0 Then
         sAppVersion = txtAppVersion.Text
         If Len(sAppVersion) Then
            If Validate_Version(sAppVersion, "Version", sErrMsg, True, lngMajor, lngMinor, lngRevision) Then
               txtAppVersion.Text = lngMajor & "." & lngMinor & "." & (lngRevision + 1)
            Else
               txtAppVersion.Text = ""
            End If
         End If
      Else
         cboApp.ListIndex = -1
         txtAppVersion.Text = ""
      End If
   Else
      cboApp.ListIndex = -1
      txtAppVersion.Text = ""
   End If
   mskStartDate.Text = CONST_MASK_DATE
   mskStartTime.Text = CONST_MASK_TIME
   txtSetupFile.Text = ""
End Sub

Private Sub FillAppDeloy(pAppDeploy As DEP_APP_DEPLOY)
Dim sDeployDate As String
Dim sDeployTime As String
Dim sTmp As String

   sTmp = pAppDeploy.DeployDtm
   If Len(sTmp) > 0 Then
      sDeployDate = DateFormat(GetToken(sTmp, " "), dfVarStrYYYYMMDD_ENG, dfVarStrDDMMYYYY_THA)
      sDeployTime = sTmp
      If Len(sDeployTime) >= 5 Then
         sDeployTime = Left$(sDeployTime, 5)
      End If
   End If
   If Len(sDeployDate) = 0 Then sDeployDate = CONST_MASK_DATE
   If Len(sDeployTime) = 0 Then sDeployTime = CONST_MASK_TIME

   txtDTMS_IP.Text = pAppDeploy.DTMSHost
   txtDTMS_PORT.Text = pAppDeploy.DTMSPort
   cboApp.ListIndex = FindComboApp(pAppDeploy.AppCode)
   txtAppVersion.Text = pAppDeploy.AppVersion
   mskStartDate.Text = sDeployDate
   mskStartTime.Text = sDeployTime
   txtSetupFile.Text = pAppDeploy.SetupFile
End Sub

Private Sub SetMode(ByVal pMode As eScreenMode)
   Select Case pMode
      Case eScreenMode.View
         SetDisabled cboApp
         SetDisabled txtAppVersion
         SetDisabled mskStartDate, cmdDate(0)
         SetDisabled mskStartTime
         SetDisabled txtSetupFile
         SetDisabled cmdSetupFile
         
         cmdAdd.Enabled = True
         cmdSearch.Visible = True
         cmdOk.Visible = False
         cmdCancel.Visible = False
         
      Case eScreenMode.Add
         SetEnabled cboApp
         SetEnabled txtAppVersion
         SetEnabled mskStartDate, cmdDate(0)
         SetEnabled mskStartTime
         SetEnabled txtSetupFile
         SetEnabled cmdSetupFile
         
         cmdAdd.Enabled = False
         cmdSearch.Visible = False
         cmdOk.Visible = True
         cmdCancel.Visible = True
   End Select
End Sub





Private Sub cmdExit_Click()
   Unload Me
End Sub

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle

   If m_frmAppDeployList Is Nothing Then
      Set m_frmAppDeployList = New frmAppDeployList
      Load m_frmAppDeployList
   End If
   m_frmAppDeployList.Show vbModal, Me
   If m_frmAppDeployList.RetVal <> ev_RET_OK Then
      GoTo BEFORE_EXIT
   End If
   
   m_AppDeploy.DepId = m_frmAppDeployList.RetDepId
   m_AppDeploy.DTMSHost = m_frmAppDeployList.RetDTMSHost
   m_AppDeploy.DTMSPort = m_frmAppDeployList.RetDTMSPort
   m_AppDeploy.AppId = m_frmAppDeployList.RetAppId
   m_AppDeploy.AppCode = m_frmAppDeployList.RetAppCode
   m_AppDeploy.AppVersion = m_frmAppDeployList.RetAppVersion
   m_AppDeploy.DeployDtm = m_frmAppDeployList.RetDeployDtm
   m_AppDeploy.SetupFile = ""
   Call FillAppDeloy(m_AppDeploy)

BEFORE_EXIT:
   On Error Resume Next
   If Not m_frmAppDeployList Is Nothing Then
      Unload m_frmAppDeployList
      Set m_frmAppDeployList = Nothing
   End If
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdSearch_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
   Resume BEFORE_EXIT
End Sub

Private Sub cmdDate_Click(Index As Integer)
On Error GoTo ErrHandle
   Call ShowCalendar(True, Me, mskStartDate)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDate_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSetupFile_Click()
On Error Resume Next
   Err.Clear
   CommonDialog1.DialogTitle = "ระบุชื่อ File"
   CommonDialog1.Flags = cdlOFNFileMustExist
   CommonDialog1.Filter = "Setup Files (*.EXE)|*.EXE"
   CommonDialog1.FilterIndex = 1
   CommonDialog1.CancelError = True
   CommonDialog1.ShowOpen
   If Err.Number <> 0 Then
      Exit Sub
   End If
   txtSetupFile.Text = CommonDialog1.FileName
End Sub

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle

   Call ClearAppDeploy(True)
   Call SetMode(Add)
   cboApp.ListIndex = -1
   txtAppVersion.Text = ""
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle

   If Len(m_AppDeploy.DepId) > 0 Then
      Call FillAppDeloy(m_AppDeploy)
   Else
      Call ClearAppDeploy
   End If
   Call SetMode(View)
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdOK_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Dim sErrMsg As String
Dim pAppDeploy As DEP_APP_DEPLOY
Dim sAppId As String
Dim sAppCode As String
Dim sAppVersion As String
Dim sDeployDate As String
Dim sDeployTime As String
Dim sDeployDtm As String
Dim sSetupFile As String
Dim k As Long
Dim i As Long

   k = GetComboItemData(cboApp)
   If k < 0 Then
      sErrMsg = Format_MSG(MSG_SEC_ERR_0038, "Application")
      Call ShowMsg(sErrMsg, vbInformation)
      mLock.UnlockUI
      cboApp.SetFocus
      GoTo BEFORE_EXIT
   End If
   sAppId = m_aSecApp(k).AppId
   sAppCode = m_aSecApp(k).AppCode
   
   sAppVersion = Trim$(txtAppVersion.Text)
   If Not Validate_Version(sAppVersion, "Version", sErrMsg) Then
      Call ShowMsg(sErrMsg, vbInformation)
      mLock.UnlockUI
      txtAppVersion.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(mskStartDate.Text, "วันที่ให้เริ่มใช้", sDeployDate, sErrMsg) Then
      Call ShowMsg(sErrMsg, vbInformation)
      mLock.UnlockUI
      mskStartDate.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Not Validate_Time(mskStartTime.Text, "เวลาที่ให้เริ่มใช้", sDeployTime, sErrMsg, False) Then
      Call ShowMsg(sErrMsg, vbInformation)
      mLock.UnlockUI
      mskStartTime.SetFocus
      GoTo BEFORE_EXIT
   End If
   sDeployDtm = sDeployDate & " " & sDeployTime & ":00"
   
   sSetupFile = Trim$(txtSetupFile.Text)
   If Len(sSetupFile) = 0 Then
      sErrMsg = Format_MSG(MSG_SEC_ERR_0031, "Setup File")
      Call ShowMsg(sErrMsg, vbInformation)
      mLock.UnlockUI
      txtSetupFile.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   pAppDeploy.DTMSHost = m_DTMSHost
   pAppDeploy.DTMSPort = m_DTMSPort
   pAppDeploy.AppId = sAppId
   pAppDeploy.AppCode = sAppCode
   pAppDeploy.AppVersion = sAppVersion
   pAppDeploy.DeployDtm = sDeployDtm
   pAppDeploy.SetupFile = sSetupFile
   
   If Not DEP_InsDeploy(sErrMsg, pAppDeploy, bCheckOnly:=True) Then
      Call ShowMsg(sErrMsg, vbInformation)
      GoTo BEFORE_EXIT
   End If
   
   lblProgress.Visible = True
   ctlProgressBar.Visible = True
   If Not DTMA_AppCreate(m_DTMSHost, m_DTMSPort, sAppCode, sAppVersion, sDeployDtm, sSetupFile, sErrMsg, ctlProgressBar) Then
      Call ShowMsg(sErrMsg, vbInformation)
      GoTo BEFORE_EXIT
   End If
   lblProgress.Visible = False
   ctlProgressBar.Visible = False
   
   If Not DEP_InsDeploy(sErrMsg, pAppDeploy) Then
      Call ShowMsg(sErrMsg, vbInformation)
      GoTo BEFORE_EXIT
   End If
   
   Call ShowMsg(MSG_ORG_ERR_0060, vbInformation)
   
   m_AppDeploy = pAppDeploy
   Call FillAppDeloy(m_AppDeploy)
   Call SetMode(eScreenMode.View)
   
BEFORE_EXIT:
   On Error Resume Next
   If Not mLock Is Nothing Then mLock.UnlockUI
   lblProgress.Visible = False
   ctlProgressBar.Visible = False
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdOK_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
   Resume Next
End Sub
