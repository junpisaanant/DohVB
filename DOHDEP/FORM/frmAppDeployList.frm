VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{9549825A-3FC1-4B06-A75C-63817C37DA3A}#1.0#0"; "SmartUI.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmAppDeployList 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "ค้นหา Deploy Application"
   ClientHeight    =   5400
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   7635
   Icon            =   "frmAppDeployList.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5400
   ScaleWidth      =   7635
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdAct 
      Appearance      =   0  'Flat
      Cancel          =   -1  'True
      Caption         =   "ยกเลิก"
      Height          =   360
      Index           =   1
      Left            =   6330
      MaskColor       =   &H80000012&
      TabIndex        =   15
      Top             =   4920
      WhatsThisHelpID =   2
      Width           =   1170
   End
   Begin VB.CommandButton cmdAct 
      Appearance      =   0  'Flat
      Caption         =   "เลือก"
      Height          =   360
      Index           =   0
      Left            =   120
      MaskColor       =   &H80000012&
      TabIndex        =   14
      Top             =   4920
      WhatsThisHelpID =   2
      Width           =   1170
   End
   Begin SmartUI.SUIFrame fraLogin 
      Height          =   1350
      Left            =   120
      TabIndex        =   0
      TabStop         =   0   'False
      Top             =   0
      Width           =   7395
      _ExtentX        =   13044
      _ExtentY        =   2381
      enabled         =   -1  'True
      borderstyle     =   1
      caption         =   ""
      BeginProperty captionfont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      captioncolor    =   8421504
      bordercolor1    =   0
      bordercolor2    =   16777215
      bordercolor3    =   16777215
      backcolor       =   16777215
      backstyle       =   1
      Begin VB.CheckBox chkCurrentVersion 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Version ล่าสุด"
         Height          =   255
         Left            =   1380
         TabIndex        =   10
         Top             =   1020
         Value           =   1  'Checked
         Width           =   1725
      End
      Begin VB.CommandButton cmdSearch 
         Appearance      =   0  'Flat
         Caption         =   "ค้นหา"
         Height          =   360
         Left            =   6135
         MaskColor       =   &H80000012&
         TabIndex        =   11
         Top             =   210
         WhatsThisHelpID =   2
         Width           =   1170
      End
      Begin VB.CommandButton cmdClear 
         Appearance      =   0  'Flat
         Caption         =   "ล้างเงื่อนไข"
         Height          =   360
         Left            =   6135
         MaskColor       =   &H80000012&
         TabIndex        =   12
         Top             =   645
         WhatsThisHelpID =   2
         Width           =   1170
      End
      Begin VB.ComboBox cboApp 
         Height          =   315
         ItemData        =   "frmAppDeployList.frx":000C
         Left            =   1380
         List            =   "frmAppDeployList.frx":0040
         Style           =   2  'Dropdown List
         TabIndex        =   2
         Top             =   240
         Width           =   2145
      End
      Begin VB.CommandButton cmdDate 
         Caption         =   "..."
         Height          =   315
         Index           =   0
         Left            =   2580
         TabIndex        =   6
         Top             =   630
         Width           =   375
      End
      Begin VB.CommandButton cmdDate 
         Caption         =   "..."
         Height          =   315
         Index           =   1
         Left            =   5610
         TabIndex        =   9
         Top             =   630
         Width           =   375
      End
      Begin MSMask.MaskEdBox mskStartDate 
         Height          =   315
         Index           =   0
         Left            =   1380
         TabIndex        =   5
         Top             =   630
         Width           =   1185
         _ExtentX        =   2090
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin SmartUI.SUITextCtrl txtAppVersion 
         Height          =   345
         Left            =   3525
         TabIndex        =   3
         Top             =   240
         Width           =   2490
         _ExtentX        =   4392
         _ExtentY        =   609
         enabled         =   "True"
         maxlength       =   "10"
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
         captionwidth    =   "850"
         caption         =   "Version :"
         captioncolor    =   -2147483640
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
         tabonenter      =   0   'False
         locked          =   0   'False
         appearance      =   0
      End
      Begin MSMask.MaskEdBox mskStartDate 
         Height          =   315
         Index           =   1
         Left            =   4410
         TabIndex        =   8
         Top             =   630
         Width           =   1185
         _ExtentX        =   2090
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "Application :"
         Height          =   225
         Index           =   0
         Left            =   300
         TabIndex        =   1
         Top             =   270
         Width           =   1005
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่ให้เริ่มใช้ :"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   2
         Left            =   270
         TabIndex        =   4
         Top             =   660
         Width           =   1065
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง :"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   1
         Left            =   4095
         TabIndex        =   7
         Top             =   660
         Width           =   270
      End
   End
   Begin GridEX20.GridEX GridEX2 
      Height          =   3435
      Left            =   120
      TabIndex        =   13
      Top             =   1410
      Width           =   7395
      _ExtentX        =   13044
      _ExtentY        =   6059
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      TabKeyBehavior  =   1
      HideSelection   =   2
      HeaderStyle     =   3
      MethodHoldFields=   -1  'True
      ContScroll      =   -1  'True
      AllowColumnDrag =   0   'False
      BorderStyle     =   3
      GroupByBoxVisible=   0   'False
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   2
      Column(1)       =   "frmAppDeployList.frx":00A4
      Column(2)       =   "frmAppDeployList.frx":016C
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmAppDeployList.frx":0210
      FormatStyle(2)  =   "frmAppDeployList.frx":02CC
      FormatStyle(3)  =   "frmAppDeployList.frx":0428
      FormatStyle(4)  =   "frmAppDeployList.frx":04D8
      FormatStyle(5)  =   "frmAppDeployList.frx":058C
      FormatStyle(6)  =   "frmAppDeployList.frx":0664
      ImageCount      =   0
      PrinterProperties=   "frmAppDeployList.frx":071C
   End
End
Attribute VB_Name = "frmAppDeployList"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Const MODULE_NAME = "frmAppDeployList"

Private mLock As clsLockUI

Private Const COL_APP_CODE = 0
Private Const COL_APP_VERSION = 1
Private Const COL_START_DTM_DISPLAY = 2
Private Const COL_DEP_ID = 3
Private Const COL_DTMS_HOST = 4
Private Const COL_DTMS_PORT = 5
Private Const COL_APP_ID = 6
Private Const COL_APP_NAME = 7
Private Const COL_START_DTM = 8
Private Const COL_COUNT = 9

Private m_arr As CgrdArray
Private WithEvents m_GrdEx As CGridEX
Attribute m_GrdEx.VB_VarHelpID = -1
Private m_aSecApp() As SEC_APP
Private m_nSecApp As Long

Public RetVal As eRetValue
Public RetDepId As String
Public RetDTMSHost As String
Public RetDTMSPort As String
Public RetAppId As String
Public RetAppCode As String
Public RetAppName As String
Public RetAppVersion As String
Public RetDeployDtm As String

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.Init(Me)
   Call Theme_SetForm(Me)
   SYS_RemoveMenus Me.hWnd, False, False, True, True, True, True, True
   
Dim sErrMsg As String

   If Not SEC_LstApp(sErrMsg, m_aSecApp, m_nSecApp) Then
      Call ShowMsg(sErrMsg, vbInformation, g_SASC.fmtDBErrMsg)
      GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   On Error Resume Next
   Call LoadComboApp
   Call chkCurrentVersion_Click
   Call InitGrid
   Call ClearGrid
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Activate")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
   Resume BEFORE_EXIT
End Sub

Private Sub Form_Activate()
On Error GoTo ErrHandle
Static bInitialized As Boolean
   If Not bInitialized Then
      bInitialized = True
      Screen.MousePointer = vbDefault
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Activate")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
   If UnloadMode = vbFormControlMenu Then
      RetVal = ev_RET_CANCEL
      Cancel = True
      Me.Hide
   End If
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

Private Sub InitGrid()
On Error GoTo ErrHandle
Dim col As JSColumn

   GridEX2.AllowAddNew = False
   GridEX2.AllowDelete = False
   GridEX2.AllowEdit = False
      
   GridEX2.Columns.Clear
   
   'COL_APP_CODE
   Set col = GridEX2.Columns.Add("Application", jgexText, jgexEditNone)
   col.Width = 500
   col.HeaderAlignment = jgexAlignCenter
   col.TextAlignment = jgexAlignCenter
   
   'COL_APP_VERSION
   Set col = GridEX2.Columns.Add("Version", jgexText, jgexEditNone)
   col.Width = 500
   col.HeaderAlignment = jgexAlignCenter
   col.TextAlignment = jgexAlignCenter
   
   'COL_START_DTM
   Set col = GridEX2.Columns.Add("วันเวลาที่ให้เริ่มใช้", jgexText, jgexEditNone)
   col.Width = 1000
   col.HeaderAlignment = jgexAlignCenter
   col.TextAlignment = jgexAlignCenter
   
   Set m_arr = New CgrdArray
   Call m_arr.Init(COL_COUNT)
   
   Set m_GrdEx = New CGridEX
   Call m_GrdEx.InitObject(GridEX2, m_arr, , True)
   m_GrdEx.Rebind
   
   Call Theme_SetGrid(m_GrdEx)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ClearGrid()
   m_arr.Clear
   Call RebindGrid
End Sub

Private Sub RebindGrid()
   m_GrdEx.Rebind
   If m_arr.ItemCount > 0 Then
      cmdAct(0).Enabled = True
   Else
      cmdAct(0).Enabled = False
   End If
End Sub


Private Sub chkCurrentVersion_Click()
On Error GoTo ErrHandle

   If chkCurrentVersion.Value = vbChecked Then
      txtAppVersion.Text = ""
      mskStartDate(0).Text = CONST_MASK_DATE
      mskStartDate(1).Text = CONST_MASK_DATE
      SetDisabled txtAppVersion
      SetDisabled cboApp
      SetDisabled mskStartDate(0), cmdDate(0)
      SetDisabled mskStartDate(1), cmdDate(1)
   Else
      SetEnabled txtAppVersion
      SetEnabled cboApp
      SetEnabled mskStartDate(0), cmdDate(0)
      SetEnabled mskStartDate(1), cmdDate(1)
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "chkCurrentVersion_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDate_Click(Index As Integer)
On Error GoTo ErrHandle
   Call ShowCalendar(True, Me, mskStartDate(Index))
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDate_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub GridEX2_DblClick()
   If cmdAct(0).Enabled Then
      Call cmdAct_Click(0)
   End If
End Sub


Private Sub cmdClear_Click()
On Error GoTo ErrHandle

   cboApp.ListIndex = -1
   txtAppVersion.Text = ""
   mskStartDate(0).Text = CONST_MASK_DATE
   mskStartDate(1).Text = CONST_MASK_DATE
   chkCurrentVersion.Value = vbChecked
   Call chkCurrentVersion_Click
   Call ClearGrid
   
   mLock.UnlockUI
   If cboApp.Enabled Then cboApp.SetFocus
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdClear_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
Dim sErrMsg As String
Dim sAppId As String
Dim sAppCode As String
Dim sAppVersion As String
Dim sFromStartDate As String
Dim sToStartDate As String
Dim bCurrentVersion As Boolean
Dim k As Long
Dim i As Long

   If chkCurrentVersion.Value = vbChecked Then
      bCurrentVersion = True
   End If

   k = GetComboItemData(cboApp)
   If k >= 0 Then
      sAppCode = m_aSecApp(k).AppCode
   End If
   If Not bCurrentVersion Then
      If Len(sAppCode) = 0 Then
         sErrMsg = Format_MSG(MSG_SEC_ERR_0038, "Application")
         Call ShowMsg(sErrMsg, vbInformation)
         mLock.UnlockUI
         cboApp.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If

   If Not bCurrentVersion Then
   
      k = GetComboItemData(cboApp)
      If k >= 0 Then
         sAppId = m_aSecApp(k).AppId
      End If
   
      sAppVersion = Trim$(txtAppVersion.Text)
      
      If Not Validate_Date(mskStartDate(0).Text, "วันที่ให้เริ่มใช้", sFromStartDate, sErrMsg, False) Then
         Call ShowMsg(sErrMsg, vbInformation)
         mLock.UnlockUI
         mskStartDate(0).SetFocus
         GoTo BEFORE_EXIT
      End If
      If Not Validate_Date(mskStartDate(1).Text, "ถึง", sToStartDate, sErrMsg, False) Then
         Call ShowMsg(sErrMsg, vbInformation)
         mLock.UnlockUI
         mskStartDate(1).SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   Call ClearGrid
   
Dim aAppDeploy() As DEP_APP_DEPLOY
Dim nAppDeploy As Long
Dim arr(0 To COL_COUNT - 1) As String
   
   If Not DEP_LstDeploy(sErrMsg, sAppId, sAppVersion, sFromStartDate, sToStartDate, bCurrentVersion, aAppDeploy, nAppDeploy) Then
      Call ShowMsg(sErrMsg, vbInformation, g_SASC.fmtDBErrMsg)
      GoTo BEFORE_EXIT
   End If
   If nAppDeploy > 0 Then
      For i = 0 To nAppDeploy - 1
         arr(COL_APP_CODE) = aAppDeploy(i).AppCode
         arr(COL_APP_VERSION) = aAppDeploy(i).AppVersion
         arr(COL_START_DTM_DISPLAY) = DateFormat(aAppDeploy(i).DeployDtm, dfVarStrYYYYMMDD_ENG, dfVarStrDDMMYYYY_THA, True)
         arr(COL_DEP_ID) = aAppDeploy(i).DepId
         arr(COL_DTMS_HOST) = aAppDeploy(i).DTMSHost
         arr(COL_DTMS_PORT) = aAppDeploy(i).DTMSPort
         arr(COL_APP_ID) = aAppDeploy(i).AppId
         arr(COL_APP_NAME) = aAppDeploy(i).AppName
         arr(COL_START_DTM) = aAppDeploy(i).DeployDtm
         m_arr.Add (arr)
      Next
      Call RebindGrid
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdSearch_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdAct_Click(Index As Integer)
On Error GoTo ErrHandle
Dim k As Long

   Select Case Index
   Case 0
      If GridEX2.Row <= 0 Then GoTo BEFORE_EXIT
      k = GridEX2.RowIndex(GridEX2.Row)
      RetDepId = m_arr(k, COL_DEP_ID)
      RetDTMSHost = m_arr(k, COL_DTMS_HOST)
      RetDTMSPort = m_arr(k, COL_DTMS_PORT)
      RetAppId = m_arr(k, COL_APP_ID)
      RetAppCode = m_arr(k, COL_APP_CODE)
      RetAppName = m_arr(k, COL_APP_NAME)
      RetAppVersion = m_arr(k, COL_APP_VERSION)
      RetDeployDtm = m_arr(k, COL_START_DTM)
      RetVal = ev_RET_OK
      Me.Hide

   Case 1
      RetVal = ev_RET_CANCEL
      Me.Hide
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdAct_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

