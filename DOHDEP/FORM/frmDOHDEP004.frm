VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{9549825A-3FC1-4B06-A75C-63817C37DA3A}#1.0#0"; "SmartUI.ocx"
Begin VB.Form frmDOHDEP004 
   AutoRedraw      =   -1  'True
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "ตรวจสอบสถานะการ Deploy"
   ClientHeight    =   9435
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   14595
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   9435
   ScaleWidth      =   14595
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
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
   Begin GridEX20.GridEX GridEX1 
      Height          =   4875
      Left            =   420
      TabIndex        =   16
      Top             =   2730
      Width           =   11040
      _ExtentX        =   19473
      _ExtentY        =   8599
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      TabKeyBehavior  =   1
      HideSelection   =   2
      HeaderStyle     =   3
      MethodHoldFields=   -1  'True
      ContScroll      =   -1  'True
      BorderStyle     =   3
      GroupByBoxVisible=   0   'False
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   2
      Column(1)       =   "frmDOHDEP004.frx":0000
      Column(2)       =   "frmDOHDEP004.frx":00C8
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmDOHDEP004.frx":016C
      FormatStyle(2)  =   "frmDOHDEP004.frx":0228
      FormatStyle(3)  =   "frmDOHDEP004.frx":0384
      FormatStyle(4)  =   "frmDOHDEP004.frx":0434
      FormatStyle(5)  =   "frmDOHDEP004.frx":04E8
      FormatStyle(6)  =   "frmDOHDEP004.frx":05C0
      ImageCount      =   0
      PrinterProperties=   "frmDOHDEP004.frx":0678
   End
   Begin SmartUI.SUIFrame SUIFrame3 
      Height          =   2220
      Left            =   420
      TabIndex        =   0
      TabStop         =   0   'False
      Top             =   420
      Width           =   11025
      _ExtentX        =   19447
      _ExtentY        =   3916
      enabled         =   -1  'True
      borderstyle     =   1
      caption         =   "เงื่อนไขการค้นหา"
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
      Begin VB.CheckBox chkCurrentVersion 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Version ล่าสุด"
         Height          =   255
         Left            =   7620
         TabIndex        =   5
         Top             =   270
         Value           =   1  'Checked
         Width           =   1725
      End
      Begin VB.ComboBox cboVersion 
         Height          =   315
         ItemData        =   "frmDOHDEP004.frx":0850
         Left            =   5610
         List            =   "frmDOHDEP004.frx":0852
         Style           =   2  'Dropdown List
         TabIndex        =   4
         Top             =   240
         Width           =   1815
      End
      Begin VB.ComboBox cboStatus 
         Height          =   315
         ItemData        =   "frmDOHDEP004.frx":0854
         Left            =   2160
         List            =   "frmDOHDEP004.frx":0856
         Style           =   2  'Dropdown List
         TabIndex        =   13
         Top             =   1800
         Width           =   2145
      End
      Begin VB.ComboBox cboProvince 
         Height          =   315
         ItemData        =   "frmDOHDEP004.frx":0858
         Left            =   5610
         List            =   "frmDOHDEP004.frx":085A
         Style           =   2  'Dropdown List
         TabIndex        =   11
         Top             =   1410
         Width           =   2145
      End
      Begin VB.ComboBox cboRegion 
         Height          =   315
         ItemData        =   "frmDOHDEP004.frx":085C
         Left            =   2160
         List            =   "frmDOHDEP004.frx":0872
         Style           =   2  'Dropdown List
         TabIndex        =   9
         Top             =   1410
         Width           =   2145
      End
      Begin VB.CommandButton cmdSearch 
         Appearance      =   0  'Flat
         Caption         =   "ค้นหา"
         Height          =   360
         Left            =   9570
         MaskColor       =   &H80000012&
         TabIndex        =   14
         Tag             =   "0"
         Top             =   270
         WhatsThisHelpID =   2
         Width           =   1170
      End
      Begin VB.CommandButton cmdClear 
         Appearance      =   0  'Flat
         Caption         =   "ล้างเงื่อนไข"
         Height          =   360
         Left            =   9570
         MaskColor       =   &H80000012&
         TabIndex        =   15
         Tag             =   "0"
         Top             =   660
         WhatsThisHelpID =   2
         Width           =   1170
      End
      Begin VB.ComboBox cboApp 
         Height          =   315
         ItemData        =   "frmDOHDEP004.frx":08C2
         Left            =   2160
         List            =   "frmDOHDEP004.frx":08F6
         Style           =   2  'Dropdown List
         TabIndex        =   2
         Top             =   270
         Width           =   2145
      End
      Begin DOHDEP.ucrLookupOrg usrOrg 
         Height          =   375
         Index           =   0
         Left            =   810
         TabIndex        =   6
         Top             =   630
         Width           =   6615
         _ExtentX        =   11668
         _ExtentY        =   661
         clr_bk          =   16777215
         caption         =   "หน่วยงาน :"
      End
      Begin DOHDEP.ucrLookupOrg usrOrg 
         Height          =   375
         Index           =   1
         Left            =   810
         TabIndex        =   7
         Top             =   1020
         Width           =   6615
         _ExtentX        =   11668
         _ExtentY        =   661
         clr_bk          =   16777215
         caption         =   "ถึง :"
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "Version : "
         Height          =   225
         Left            =   4470
         TabIndex        =   3
         Top             =   270
         Width           =   1125
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "สถานะ : "
         Height          =   225
         Left            =   1020
         TabIndex        =   12
         Top             =   1830
         Width           =   1125
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "จังหวัด : "
         Height          =   225
         Left            =   4770
         TabIndex        =   10
         Top             =   1440
         Width           =   825
      End
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "ภาค : "
         Height          =   225
         Left            =   1020
         TabIndex        =   8
         Top             =   1440
         Width           =   1125
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "Application : "
         Height          =   225
         Left            =   1050
         TabIndex        =   1
         Top             =   330
         Width           =   1125
      End
   End
End
Attribute VB_Name = "frmDOHDEP004"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmDOHDEP004"
Private Const OBJECT_CODE = "DEPS004"

Private Enum COL
   CLIENT_ID = 0
   MAC_ADDRESS
   COMPUTER_NAME
   ORG_ID
   ORG_FULLCODE
   ORG_NAME
   Remark
   Status
   DEPLOY_FLAG
   BPS
   APPROVE_USER
   APPROVE_DATETIME
   LAST_ACCESS_DATETIME
   CREATE_USER
   CREATE_DATETIME
   UPDATE_USER
   UPDATE_DATETIME
   INSTALLED_STATUS
   Count
End Enum

Private Const CONST_STATUS_UNDEPLOY = 1
Private Const CONST_STATUS_READY = 2
Private Const CONST_STATUS_SENDING = 3
Private Const CONST_STATUS_DEPLOYED = 4
Private Const CONST_STATUS_INSTALLED = 5

Private Const COL_MAC_ADDRESS = 0
Private Const COL_COMPUTER_NAME = 1
Private Const COL_ORG_NAME = 2
Private Const COL_BPS = 3
Private Const COL_STATUS_DESC = 4
Private Const COL_DEPLOY_FLAG = 5
Private Const COL_DEPLOY_START_DTM = 6
Private Const COL_DEPLOY_FINISH_DTM = 7
Private Const COL_STATUS = 8
Private Const COL_INSTALLED_STATUS = 9
Private Const COL_COUNT = 10

Private mLock As clsLockUI

Private m_DTMSHost As String
Private m_DTMSPort As String
Private m_aAppDeploy() As DEP_APP_DEPLOY, m_nAppDeploy As Long
Private m_aProvince() As ORG_PROVINCE, m_nProvince As Long
Private m_aRegion() As ORG_REGION, m_nRegion As Long

Private m_arr As CgrdArray
Private WithEvents m_GrdEx As CGridEX
Attribute m_GrdEx.VB_VarHelpID = -1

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
   If Not DEP_LstDeploy(sErrMsg, "", "", "", "", False, m_aAppDeploy, m_nAppDeploy) Then
      Call ShowMsg(sErrMsg, vbInformation, g_SASC.fmtDBErrMsg)
      GoTo BEFORE_EXIT
   End If
   If Not ORG_LstPrv(sErrMsg, m_aProvince, m_nProvince) Then
      Call ShowMsg(sErrMsg, vbInformation, g_SASC.fmtDBErrMsg)
      GoTo BEFORE_EXIT
   End If
   If Not ORG_LstRegion(sErrMsg, m_aRegion, m_nRegion) Then
      Call ShowMsg(sErrMsg, vbInformation, g_SASC.fmtDBErrMsg)
      GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   On Error Resume Next
   Call InitGrid
   Call LoadComboApp
   Call LoadComboRegion
   Call LoadComboStatus
   Call chkCurrentVersion_Click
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
   RestoreStatus
   Set frmDOHDEP004 = Nothing
End Sub

Private Sub LoadComboRegion()
Dim i As Long
   cboRegion.Clear
   cboRegion.AddItem ""
   cboRegion.ItemData(cboRegion.ListCount - 1) = -1
   For i = 0 To m_nRegion - 1
      cboRegion.AddItem m_aRegion(i).RegionName
      cboRegion.ItemData(cboRegion.ListCount - 1) = i
   Next
End Sub

Private Sub ClearComboProvince()
   cboProvince.Clear
   cboProvince.AddItem ""
   cboProvince.ItemData(cboProvince.ListCount - 1) = -1
End Sub

Private Sub LoadComboProvince(ByVal sRegionCode As String)
Dim i As Long
   For i = 0 To m_nProvince - 1
      If m_aProvince(i).RegionCode = sRegionCode Then
         cboProvince.AddItem m_aProvince(i).PrvName
         cboProvince.ItemData(cboProvince.ListCount - 1) = i
      End If
   Next
End Sub

Private Sub LoadComboApp()
Dim sLastAppCode As String
Dim i As Long
   cboApp.Clear
   cboApp.AddItem ""
   cboApp.ItemData(cboApp.ListCount - 1) = -1
   For i = 0 To m_nAppDeploy - 1
      If m_aAppDeploy(i).AppCode <> sLastAppCode Then
         cboApp.AddItem m_aAppDeploy(i).AppCode
         cboApp.ItemData(cboApp.ListCount - 1) = i
      End If
      sLastAppCode = m_aAppDeploy(i).AppCode
   Next
End Sub

Private Sub ClearComboAppVersion()
   cboVersion.Clear
   cboVersion.AddItem ""
   cboVersion.ItemData(cboVersion.ListCount - 1) = -1
End Sub

Private Sub LoadComboAppVersion(ByVal sAppCode As String)
Dim i As Long
   For i = 0 To m_nAppDeploy - 1
      If m_aAppDeploy(i).AppCode = sAppCode Then
         cboVersion.AddItem m_aAppDeploy(i).AppVersion
         cboVersion.ItemData(cboVersion.ListCount - 1) = i
      End If
   Next
   If chkCurrentVersion.Value = vbChecked Then
      If cboVersion.ListCount >= 2 Then
         cboVersion.ListIndex = 1
      End If
   End If
End Sub

Private Function GetStatusDesc(ByVal lngStatus As Long) As String
   Select Case lngStatus
      Case CONST_STATUS_UNDEPLOY: GetStatusDesc = "ไม่อยู่ใน Node List"
      Case CONST_STATUS_READY: GetStatusDesc = "พร้อม Deploy"
      Case CONST_STATUS_SENDING: GetStatusDesc = "กำลัง Deploy"
      Case CONST_STATUS_DEPLOYED: GetStatusDesc = "Deploy เสร็จแล้ว"
      Case CONST_STATUS_INSTALLED: GetStatusDesc = "ติดตั้งแล้ว"
   End Select
End Function

Private Sub LoadComboStatus()
   cboStatus.Clear
   cboStatus.AddItem ""
   cboStatus.ItemData(cboStatus.ListCount - 1) = -1
   cboStatus.AddItem GetStatusDesc(CONST_STATUS_UNDEPLOY)
   cboStatus.ItemData(cboStatus.ListCount - 1) = CONST_STATUS_UNDEPLOY
   cboStatus.AddItem GetStatusDesc(CONST_STATUS_READY)
   cboStatus.ItemData(cboStatus.ListCount - 1) = CONST_STATUS_READY
   cboStatus.AddItem GetStatusDesc(CONST_STATUS_SENDING)
   cboStatus.ItemData(cboStatus.ListCount - 1) = CONST_STATUS_SENDING
   cboStatus.AddItem GetStatusDesc(CONST_STATUS_DEPLOYED)
   cboStatus.ItemData(cboStatus.ListCount - 1) = CONST_STATUS_DEPLOYED
   cboStatus.AddItem GetStatusDesc(CONST_STATUS_INSTALLED)
   cboStatus.ItemData(cboStatus.ListCount - 1) = CONST_STATUS_INSTALLED
End Sub

Private Sub InitGrid()
On Error GoTo ErrHandle
Dim COL As JSColumn
Dim i As Long, n As Long

   GridEX1.AllowAddNew = False
   GridEX1.AllowDelete = False
   GridEX1.AllowEdit = False

   GridEX1.Columns.Clear
   
   'COL_MAC_ADDRESS
   Set COL = GridEX1.Columns.Add(" MAC Address ", jgexText, jgexEditTextBox)
   COL.Width = 1000
   COL.HeaderAlignment = jgexAlignCenter
   COL.TextAlignment = jgexAlignLeft
   
   'COL_COMPUTER_NAME
   Set COL = GridEX1.Columns.Add(" Computer Name ", jgexText, jgexEditTextBox)
   COL.Width = 1000
   COL.HeaderAlignment = jgexAlignCenter
   COL.TextAlignment = jgexAlignLeft
   
   'COL_ORG_NAME
   Set COL = GridEX1.Columns.Add(" หน่วยงาน ", jgexText, jgexEditTextBox)
   COL.Width = 1500
   COL.HeaderAlignment = jgexAlignCenter
   COL.TextAlignment = jgexAlignLeft
   
   'COL_BPS
   Set COL = GridEX1.Columns.Add(" Bps ", jgexText, jgexEditTextBox)
   COL.Width = 1000
   COL.HeaderAlignment = jgexAlignCenter
   COL.TextAlignment = jgexAlignRight
   
   'COL_STATUS_DISPLAY
   Set COL = GridEX1.Columns.Add("สถานะ", jgexText, jgexEditTextBox)
   COL.Width = 1000
   COL.HeaderAlignment = jgexAlignCenter
   COL.TextAlignment = jgexAlignCenter
   
   Set m_arr = New CgrdArray
   m_arr.Init COL_COUNT
   
   Set m_GrdEx = New CGridEX
   Call m_GrdEx.InitObject(GridEX1, m_arr, , True)
   m_GrdEx.Rebind
   
   Theme_SetGrid m_GrdEx

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "Init_Control", gErrhandler.LastErrMsg
End Sub

Private Sub ClearGrid()
   m_arr.Clear
   Call RebindGrid
End Sub

Private Sub RebindGrid()
   m_GrdEx.Rebind
End Sub





Private Sub chkCurrentVersion_Click()
On Error GoTo ErrHandle
   
   If chkCurrentVersion.Value = vbChecked Then
      If cboVersion.ListCount >= 2 Then
         cboVersion.ListIndex = 1
      End If
      SetDisabled cboVersion
   Else
      SetEnabled cboVersion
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

Private Sub cboApp_Click()
On Error GoTo ErrHandle
Dim sAppCode As String
Dim k As Long

   Call ClearComboAppVersion

   k = GetComboItemData(cboApp)
   If k >= 0 Then
      sAppCode = m_aAppDeploy(k).AppCode
      Call LoadComboAppVersion(sAppCode)
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboApp_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboRegion_Click()
On Error GoTo ErrHandle
Dim sRegionCode As String
Dim k As Long

   Call ClearComboProvince

   k = GetComboItemData(cboRegion)
   If k >= 0 Then
      sRegionCode = m_aRegion(k).RegionCode
      Call LoadComboProvince(sRegionCode)
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboRegion_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExit_Click()
   Unload Me
End Sub

Private Sub cmdClear_Click()
On Error GoTo ErrHandle

   cboApp.ListIndex = -1
   usrOrg(0).Clear
   usrOrg(1).Clear
   cboRegion.ListIndex = -1
   cboStatus.ListIndex = -1
   Call ClearGrid
   
   cboApp.SetFocus
   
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
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Screen.MousePointer = vbHourglass

Dim sErrMsg As String
Dim sAppId As String
Dim sAppCode As String
Dim sAppVersion As String
Dim sFromOrgCode As String
Dim sToOrgCode As String
Dim sOrgPortion As String
Dim sPrvId As String
Dim lngStatus As Long
Dim sDeployFlag As String
Dim k As Long
      
   k = GetComboItemData(cboApp)
   If k < 0 Then
      sErrMsg = Format_MSG(MSG_SEC_ERR_0038, "Application")
      Call ShowMsg(sErrMsg, vbInformation)
      mLock.UnlockUI
      cboApp.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   k = GetComboItemData(cboVersion)
   If k < 0 Then
      sErrMsg = Format_MSG(MSG_SEC_ERR_0038, "Version")
      Call ShowMsg(sErrMsg, vbInformation)
      mLock.UnlockUI
      cboVersion.SetFocus
      GoTo BEFORE_EXIT
   End If
   sAppId = m_aAppDeploy(k).AppId
   sAppCode = m_aAppDeploy(k).AppCode
   sAppVersion = m_aAppDeploy(k).AppVersion
   
   If Not usrOrg(0).ValidateValue(sErrMsg, "หน่วยงาน", False) Then
      Call ShowMsg(sErrMsg, vbInformation)
      mLock.UnlockUI
      usrOrg(0).SetFocus
      GoTo BEFORE_EXIT
   End If
   If Not usrOrg(0).IsEmpty Then
      sFromOrgCode = usrOrg(0).ORG_CODE & usrOrg(0).ORG_SUBCODE
   End If
   
   If Not usrOrg(1).ValidateValue(sErrMsg, "หน่วยงานถึง", False) Then
      Call ShowMsg(sErrMsg, vbInformation)
      mLock.UnlockUI
      usrOrg(1).SetFocus
      GoTo BEFORE_EXIT
   End If
   If Not usrOrg(1).IsEmpty Then
      sToOrgCode = usrOrg(1).ORG_CODE & usrOrg(1).ORG_SUBCODE
   End If
   
'   sOrgPortion
   k = GetComboItemData(cboRegion)
   If k >= 0 Then
      sOrgPortion = m_aRegion(k).RegionCode
   End If
   
   k = GetComboItemData(cboProvince)
   If k >= 0 Then
      sPrvId = m_aProvince(k).PrvId
   End If
   
   lngStatus = GetComboItemData(cboStatus)
   Select Case lngStatus
      Case CONST_STATUS_UNDEPLOY
         sDeployFlag = "N"
      Case CONST_STATUS_READY, CONST_STATUS_SENDING, CONST_STATUS_DEPLOYED, CONST_STATUS_INSTALLED
         sDeployFlag = "Y"
   End Select
   
Dim arr(0 To COL_COUNT - 1) As String
Dim nRowCount As Long
Dim sAppLog As String
Dim sStartDtm As String
Dim sFinishDtm As String
Dim tmpStatus As Long
Dim i As Long
Dim r As Boolean
Dim sData() As String

   Call ClearGrid
   Debug.Print "SEC_LstClientRegister_v2 : " & Now
   If Not SEC_LstClientRegister_v2(sErrMsg, sFromOrgCode, sToOrgCode, sPrvId, sOrgPortion, "", "", "", "", "", sDeployFlag, sAppCode, sAppVersion, "2", nRowCount) Then
      Call ShowMsg(sErrMsg, vbInformation, g_SASC.fmtDBErrMsg)
      GoTo BEFORE_EXIT
   End If
   If nRowCount <= 0 Then
      Call ShowMsg(Format_MSG(MSG_SEC_ERR_0033), vbInformation)
      GoTo BEFORE_EXIT
   End If
   Debug.Print "DTMA_GetAppLog           : " & Now
   If Not DTMA_GetAppLog(m_DTMSHost, m_DTMSPort, sAppCode, sAppVersion, sAppLog, sErrMsg) Then
      Call ShowMsg(Format_MSG(MSG_SEC_ERR_0033), vbInformation)
      GoTo BEFORE_EXIT
   End If
   Debug.Print "BEFORE_LOOP              : " & Now
   For i = 0 To nRowCount - 1
      
      sData = Split(g_SASC.GetValue("RECORD", i), "|")
      
      arr(COL_MAC_ADDRESS) = sData(COL.MAC_ADDRESS)   'g_SASC.GetValue("MAC_ADDRESS", i)
      arr(COL_COMPUTER_NAME) = sData(COL.COMPUTER_NAME) 'g_SASC.GetValue("COMPUTER_NAME", i)
      arr(COL_ORG_NAME) = sData(COL.ORG_NAME) 'g_SASC.GetValue("ORG_NAME", i)
      arr(COL_BPS) = sData(COL.BPS)  'g_SASC.GetValue("BPS", i)
      arr(COL_DEPLOY_FLAG) = sData(COL.DEPLOY_FLAG) 'g_SASC.GetValue("DEPLOY_FLAG", i)
      arr(COL_INSTALLED_STATUS) = sData(COL.INSTALLED_STATUS) 'g_SASC.GetValue("INSTALLED_STATUS", i)
      
      Call DTMA_ParseAppLog(sAppLog, arr(COL_MAC_ADDRESS), arr(COL_DEPLOY_START_DTM), arr(COL_DEPLOY_FINISH_DTM))
      
      If arr(COL_DEPLOY_FLAG) = "Y" Then
         If arr(COL_INSTALLED_STATUS) = "Y" Then
            tmpStatus = CONST_STATUS_INSTALLED
         ElseIf Len(arr(COL_DEPLOY_FINISH_DTM)) > 0 Then
            tmpStatus = CONST_STATUS_DEPLOYED
         ElseIf Len(arr(COL_DEPLOY_START_DTM)) > 0 Then
            tmpStatus = CONST_STATUS_SENDING
         Else
            tmpStatus = CONST_STATUS_READY
         End If
      Else
         tmpStatus = CONST_STATUS_UNDEPLOY
      End If
      
      arr(COL_STATUS) = tmpStatus
      arr(COL_STATUS_DESC) = GetStatusDesc(tmpStatus)
      
      If lngStatus > 0 Then
         If tmpStatus = lngStatus Then
            Call m_arr.Add(arr)
         End If
      Else
         Call m_arr.Add(arr)
      End If
   Next
   If m_arr.ItemCount <= 0 Then
      Call ShowMsg(Format_MSG(MSG_SEC_ERR_0033), vbInformation)
      GoTo BEFORE_EXIT
   End If
   Call RebindGrid
   Debug.Print "AFTER_LOOP               : " & Now
   
BEFORE_EXIT:
   On Error Resume Next
   If Not mLock Is Nothing Then mLock.UnlockUI
   Screen.MousePointer = vbDefault
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdSearch_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
   Resume BEFORE_EXIT
End Sub

