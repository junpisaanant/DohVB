VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{9549825A-3FC1-4B06-A75C-63817C37DA3A}#1.0#0"; "SmartUI.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmDOHDEP005 
   AutoRedraw      =   -1  'True
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "ค้นหาเครื่องลูกข่ายที่อยู่ใน Node List"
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
   Begin VB.CheckBox chkSelectAll 
      Caption         =   "เลือกทั้งหมด"
      Height          =   255
      Left            =   450
      TabIndex        =   17
      Top             =   2640
      Width           =   1245
   End
   Begin VB.Frame fraMain 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      ClipControls    =   0   'False
      Height          =   390
      Left            =   330
      TabIndex        =   14
      Top             =   7650
      Width           =   11100
      Begin VB.CommandButton cmdUpdNode 
         Appearance      =   0  'Flat
         Caption         =   "เพิ่มเข้า Node List"
         Height          =   360
         HelpContextID   =   1
         Index           =   0
         Left            =   60
         MaskColor       =   &H80000012&
         TabIndex        =   10
         Top             =   30
         WhatsThisHelpID =   1
         Width           =   1710
      End
      Begin VB.CommandButton cmdUpdNode 
         Appearance      =   0  'Flat
         Caption         =   "ลบออกจาก Node List"
         Height          =   360
         HelpContextID   =   1
         Index           =   1
         Left            =   1770
         MaskColor       =   &H80000012&
         TabIndex        =   11
         Top             =   30
         WhatsThisHelpID =   1
         Width           =   1710
      End
      Begin VB.CommandButton cmdUpdNode 
         Appearance      =   0  'Flat
         Caption         =   "กำหนดค่า Bps"
         Height          =   360
         HelpContextID   =   1
         Index           =   2
         Left            =   3510
         MaskColor       =   &H80000012&
         TabIndex        =   12
         Top             =   30
         WhatsThisHelpID =   1
         Width           =   1710
      End
      Begin VB.CommandButton cmdExit 
         Appearance      =   0  'Flat
         Caption         =   "หน้าหลัก"
         Height          =   360
         HelpContextID   =   1
         Left            =   9900
         MaskColor       =   &H80000012&
         TabIndex        =   13
         Top             =   30
         WhatsThisHelpID =   1
         Width           =   1170
      End
   End
   Begin SmartUI.SUIFrame SUIFrame2 
      Height          =   2250
      Left            =   420
      TabIndex        =   0
      TabStop         =   0   'False
      Top             =   300
      Width           =   11025
      _ExtentX        =   19447
      _ExtentY        =   3969
      enabled         =   -1  'True
      borderstyle     =   1
      caption         =   "ค้นหาเครื่องลูกข่าย"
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
      Begin VB.CommandButton cmdDate 
         Caption         =   "..."
         Height          =   315
         Index           =   1
         Left            =   8955
         TabIndex        =   21
         Top             =   1680
         Width           =   375
      End
      Begin VB.CommandButton cmdDate 
         Caption         =   "..."
         Height          =   315
         Index           =   0
         Left            =   6930
         TabIndex        =   20
         Top             =   1680
         Width           =   375
      End
      Begin VB.ComboBox cboDeployFlag 
         Height          =   315
         ItemData        =   "frmDOHDEP005.frx":0000
         Left            =   1650
         List            =   "frmDOHDEP005.frx":0002
         Style           =   2  'Dropdown List
         TabIndex        =   15
         Top             =   1680
         Width           =   2265
      End
      Begin VB.CommandButton cmdClear 
         Appearance      =   0  'Flat
         Caption         =   "ล้างเงื่อนไข"
         Height          =   360
         Left            =   9570
         MaskColor       =   &H80000012&
         TabIndex        =   8
         Tag             =   "0"
         Top             =   720
         WhatsThisHelpID =   2
         Width           =   1170
      End
      Begin VB.CommandButton cmdSearch 
         Appearance      =   0  'Flat
         Caption         =   "ค้นหา"
         Height          =   360
         Left            =   9570
         MaskColor       =   &H80000012&
         TabIndex        =   7
         Tag             =   "0"
         Top             =   300
         WhatsThisHelpID =   2
         Width           =   1170
      End
      Begin VB.ComboBox cboProvince 
         Height          =   315
         ItemData        =   "frmDOHDEP005.frx":0004
         Left            =   5730
         List            =   "frmDOHDEP005.frx":0006
         Style           =   2  'Dropdown List
         TabIndex        =   6
         Top             =   840
         Width           =   2280
      End
      Begin VB.ComboBox cboRegion 
         Height          =   315
         ItemData        =   "frmDOHDEP005.frx":0008
         Left            =   1680
         List            =   "frmDOHDEP005.frx":000A
         Style           =   2  'Dropdown List
         TabIndex        =   4
         Top             =   840
         Width           =   2250
      End
      Begin DOHDEP.ucrLookupOrg usrOrg 
         Height          =   375
         Index           =   0
         Left            =   30
         TabIndex        =   1
         Top             =   330
         Width           =   4995
         _ExtentX        =   8811
         _ExtentY        =   661
         clr_bk          =   16777215
         clr_cap         =   0
         caption         =   "หน่วยงาน :"
      End
      Begin DOHDEP.ucrLookupOrg usrOrg 
         Height          =   375
         Index           =   1
         Left            =   4380
         TabIndex        =   2
         Top             =   330
         Width           =   4995
         _ExtentX        =   8811
         _ExtentY        =   661
         clr_bk          =   16777215
         clr_cap         =   0
         caption         =   "ถึง :"
      End
      Begin SmartUI.SUITextCtrl txtComputerName 
         Height          =   345
         Left            =   4200
         TabIndex        =   18
         Top             =   1260
         Width           =   3675
         _ExtentX        =   6482
         _ExtentY        =   609
         enabled         =   "True"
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
         caption         =   "Computer Name : "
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
         tabonenter      =   -1  'True
         locked          =   0   'False
         appearance      =   0
      End
      Begin SmartUI.SUITextCtrl txtMacAddress 
         Height          =   345
         Left            =   330
         TabIndex        =   19
         Top             =   1260
         Width           =   3585
         _ExtentX        =   6324
         _ExtentY        =   609
         enabled         =   "True"
         maxlength       =   "50"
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
         caption         =   "MAC Address : "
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
         tabonenter      =   -1  'True
         locked          =   0   'False
         appearance      =   0
      End
      Begin MSMask.MaskEdBox txtStartDate 
         Height          =   315
         Left            =   5730
         TabIndex        =   22
         Top             =   1680
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   556
         _Version        =   393216
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox txtEndDate 
         Height          =   315
         Left            =   7740
         TabIndex        =   23
         Top             =   1680
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   556
         _Version        =   393216
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   3
         Left            =   7515
         TabIndex        =   25
         Top             =   1740
         Width           =   180
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่เข้าใช้งานล่าสุด : "
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   2
         Left            =   4170
         TabIndex        =   24
         Top             =   1740
         Width           =   1515
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "สถานะ : "
         Height          =   225
         Left            =   510
         TabIndex        =   16
         Top             =   1710
         Width           =   1125
      End
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ภาค : "
         Height          =   195
         Left            =   1245
         TabIndex        =   3
         Top             =   885
         Width           =   420
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "จังหวัด : "
         Height          =   195
         Left            =   5085
         TabIndex        =   5
         Top             =   885
         Width           =   600
      End
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   4665
      Left            =   420
      TabIndex        =   9
      Top             =   2940
      Width           =   11010
      _ExtentX        =   19420
      _ExtentY        =   8229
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
      FormatStylesCount=   7
      FormatStyle(1)  =   "frmDOHDEP005.frx":000C
      FormatStyle(2)  =   "frmDOHDEP005.frx":0168
      FormatStyle(3)  =   "frmDOHDEP005.frx":0218
      FormatStyle(4)  =   "frmDOHDEP005.frx":02CC
      FormatStyle(5)  =   "frmDOHDEP005.frx":03A4
      FormatStyle(6)  =   "frmDOHDEP005.frx":045C
      FormatStyle(7)  =   "frmDOHDEP005.frx":053C
      ImageCount      =   0
      PrinterProperties=   "frmDOHDEP005.frx":055C
   End
End
Attribute VB_Name = "frmDOHDEP005"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmDOHDEP005"
Private Const OBJECT_CODE = "DEPS005"

Private Const CONST_DEPLOY_FLAG_Y = "Y"
Private Const CONST_DEPLOY_FLAG_N = "N"

Private Const COL_SELECT = 0
Private Const COL_ORG_NAME = 1
Private Const COL_MAC_ADDRESS = 2
Private Const COL_COMPUTER_NAME = 3
Private Const COL_BPS = 4
Private Const COL_DEPLOY_FLAG_DESC = 5
Private Const COL_CLIENT_ID = 6
Private Const COL_DEPLOY_FLAG = 7
Private Const COL_COUNT = 8

Private mLock As clsLockUI

Private m_DTMSHost As String
Private m_DTMSPort As String
Private m_aProvince() As ORG_PROVINCE, m_nProvince As Long
Private m_aRegion() As ORG_REGION, m_nRegion As Long

Private Const gConstMskDate = "##/##/####"

Private m_arr As CgrdArray
Private WithEvents m_GrdEx As CGridEX
Attribute m_GrdEx.VB_VarHelpID = -1

Public Property Get ObjCode()
   ObjCode = OBJECT_CODE
End Property

'------------------------------------- Edit 15/6/2554 -------------------------------------

Private Sub cmdDate_Click(Index As Integer)
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Select Case Index
      Case 0
         LK_SelectCalendar True, Me, txtStartDate
         
      Case 1
         LK_SelectCalendar True, Me, txtEndDate
   End Select
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDate_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Public Function LK_SelectCalendar(ByVal AllowClear As Boolean, ByVal Parent As Form, ByRef MskEdBox As MaskEdBox) As Boolean
   On Error GoTo ErrHandle
   Dim frm As frmCalendar
   Dim ret As Boolean
   Dim dRet As Boolean
   Dim s As String
   s = DateFormat(MskEdBox.Text, dfVarStrDDMMYYYY_THA, dfVarStrYYYYMMDD_ENG, False, dRet)
   Set frm = New frmCalendar
   If dRet Then
      frm.OldDate = s
   End If
   frm.Show vbModal, Parent
   If frm.Calendar1.selectDate = "CR" Then
      If AllowClear Then MskEdBox.Text = "__/__/____"
      ret = IIf(AllowClear, True, False)
   ElseIf Len(frm.Calendar1.selectDate) > 0 Then
      MskEdBox.Text = DateFormat(frm.Calendar1.selectDate, dfVarStrYYYYMMDD_ENG, dfVarStrDDMMYYYY_THA)
      ret = True
   Else
      ret = False
   End If
   Unload frm
   LK_SelectCalendar = ret
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   If Not frm Is Nothing Then
      Unload frm
   End If
   Call gErrhandler.LogError(MODULE_NAME, "LK_SelectCalendar")
   Err.Raise gErrhandler.LastErrNo, "LK_SelectCalendar", gErrhandler.LastErrMsg
End Function

'------------------------------------------------------------------------------------------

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
   Call LoadComboRegion
   Call LoadComboDeployFlag
   Call InitGrid
   Call ClearGrid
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
   Set frmDOHDEP005 = Nothing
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

Private Function GetDeployFlagDesc(ByVal sDeployFlag As String) As String
   If sDeployFlag = "Y" Then
      GetDeployFlagDesc = "อยู่ใน Node List"
   Else
      GetDeployFlagDesc = "ไม่อยู่ใน Node List"
   End If
End Function

Private Function GetDeployFlagByIndex(ByVal pIndex As Long) As String
   Select Case pIndex
   Case 0: GetDeployFlagByIndex = CONST_DEPLOY_FLAG_Y
   Case 1: GetDeployFlagByIndex = CONST_DEPLOY_FLAG_N
   End Select
End Function

Private Sub LoadComboDeployFlag()
   cboDeployFlag.Clear
   cboDeployFlag.AddItem ""
   cboDeployFlag.ItemData(cboDeployFlag.ListCount - 1) = -1
   cboDeployFlag.AddItem GetDeployFlagDesc(GetDeployFlagByIndex(0))
   cboDeployFlag.ItemData(cboDeployFlag.ListCount - 1) = 0
   cboDeployFlag.AddItem GetDeployFlagDesc(GetDeployFlagByIndex(1))
   cboDeployFlag.ItemData(cboDeployFlag.ListCount - 1) = 1
End Sub

Private Sub InitGrid()
On Error GoTo ErrHandle
Dim col As JSColumn
Dim i As Long, n As Long

   GridEX1.AllowAddNew = False
   GridEX1.AllowDelete = False
   GridEX1.AllowEdit = True

   GridEX1.Columns.Clear
   
   'COL_SELECT
   Set col = GridEX1.Columns.Add(" เลือก ", jgexCheckBox, jgexEditCheckBox)
   col.Width = 500
   col.HeaderAlignment = jgexAlignCenter
   col.TextAlignment = jgexAlignLeft
   col.Selectable = True
   
   'COL_ORG_NAME
   Set col = GridEX1.Columns.Add(" หน่วยงาน ", jgexText, jgexEditNone)
   col.Width = 1500
   col.HeaderAlignment = jgexAlignCenter
   col.TextAlignment = jgexAlignLeft
   col.Selectable = False
   
   'COL_MAC_ADDRESS
   Set col = GridEX1.Columns.Add(" MAC Address ", jgexText, jgexEditNone)
   col.Width = 1000
   col.HeaderAlignment = jgexAlignCenter
   col.TextAlignment = jgexAlignLeft
   col.Selectable = False
   
   'COL_COMPUTER_NAME
   Set col = GridEX1.Columns.Add(" Computer Name ", jgexText, jgexEditNone)
   col.Width = 1000
   col.HeaderAlignment = jgexAlignCenter
   col.TextAlignment = jgexAlignLeft
   col.Selectable = False
   
   'COL_BPS
   Set col = GridEX1.Columns.Add(" Bps ", jgexText, jgexEditNone)
   col.Width = 1000
   col.HeaderAlignment = jgexAlignCenter
   col.TextAlignment = jgexAlignRight
   col.Selectable = False
   
   'COL_DEPLOY_FLAG_DESC
   Set col = GridEX1.Columns.Add(" สถานะ ", jgexText, jgexEditNone)
   col.Width = 1000
   col.HeaderAlignment = jgexAlignCenter
   col.TextAlignment = jgexAlignCenter
   col.Selectable = False
   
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
   If m_arr.ItemCount > 0 Then
      chkSelectAll.Enabled = True
      cmdUpdNode(0).Enabled = True
      cmdUpdNode(1).Enabled = True
      cmdUpdNode(2).Enabled = True
   Else
      If chkSelectAll.Enabled Then
         chkSelectAll.Value = vbUnchecked
         chkSelectAll.Enabled = False
      End If
      cmdUpdNode(0).Enabled = False
      cmdUpdNode(1).Enabled = False
      cmdUpdNode(2).Enabled = False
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

Private Sub chkSelectAll_Click()
On Error GoTo ErrHandle
Dim i As Long
Dim lngSelect As Long
   
   If m_arr.ItemCount > 0 Then
      lngSelect = CLng(chkSelectAll.Value = vbChecked)
      For i = 1 To m_arr.ItemCount
         m_arr(i, COL_SELECT) = lngSelect
      Next
      m_GrdEx.Refresh
      If GridEX1.row >= 0 Then
         Call m_GrdEx.RefreshRowIndex(GridEX1.RowIndex(GridEX1.row))
      End If
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "chkSelectAll_Click")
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

   usrOrg(0).Clear
   usrOrg(1).Clear
   cboRegion.ListIndex = -1
   cboDeployFlag.ListIndex = -1
   Call ClearGrid
   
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

Dim sErrMsg As String
Dim sFromOrgCode As String
Dim sToOrgCode As String
Dim sPrvId As String
Dim sDeployFlag As String
Dim sOrgPortion As String
Dim k As Long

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

   k = GetComboItemData(cboRegion)
   If k >= 0 Then
      sOrgPortion = m_aRegion(k).RegionCode
   End If
   
   k = GetComboItemData(cboProvince)
   If k >= 0 Then
      sPrvId = m_aProvince(k).PrvId
   End If
   
   k = GetComboItemData(cboDeployFlag)
   sDeployFlag = GetDeployFlagByIndex(k)
   
'--------------------------------------- EDIT 15/06/2011 ---------------------------------------
   
Dim sMacAddress As String
Dim sComputerName As String

   sMacAddress = txtMacAddress.Text
   sComputerName = txtComputerName.Text
   
Dim sLastAccessFrom As String
Dim sLastAccessTo As String

   If Not Validate_Date(txtStartDate.Text, "วันที่ให้เริ่มใช้", sLastAccessFrom, sErrMsg, False) Then
      Call ShowMsg(sErrMsg, vbInformation)
      mLock.UnlockUI
      txtStartDate.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(txtEndDate.Text, "วันที่ให้เริ่มใช้", sLastAccessTo, sErrMsg, False) Then
      Call ShowMsg(sErrMsg, vbInformation)
      mLock.UnlockUI
      txtEndDate.SetFocus
      GoTo BEFORE_EXIT
   End If
   
'------------------------------------------ END EDIT -------------------------------------------

Dim arr(0 To COL_COUNT - 1) As String
Dim nRowCount As Long
Dim sAppLog As String
Dim sStartDtm As String
Dim sFinishDtm As String
Dim tmpStatus As Long
Dim i As Long
Dim r As Boolean
   
   Call ClearGrid
'--------------------------------------- EDIT 15/06/2011 ---------------------------------------
   
   If Not SEC_LstClientRegister(sErrMsg, sFromOrgCode, sToOrgCode, sPrvId, sOrgPortion, sMacAddress, sComputerName, sLastAccessFrom, sLastAccessTo, "", sDeployFlag, "", "", "2", nRowCount) Then
      Call ShowMsg(sErrMsg, vbInformation, g_SASC.fmtDBErrMsg)
      GoTo BEFORE_EXIT
   End If
'------------------------------------------ END EDIT -------------------------------------------
   
   If nRowCount <= 0 Then
      Call ShowMsg(Format_MSG(MSG_SEC_ERR_0033), vbInformation)
      GoTo BEFORE_EXIT
   End If
  
   For i = 0 To nRowCount - 1
      arr(COL_CLIENT_ID) = g_SASC.GetValue("CLIENT_ID", i)
      arr(COL_ORG_NAME) = g_SASC.GetValue("ORG_NAME", i)
      arr(COL_MAC_ADDRESS) = g_SASC.GetValue("MAC_ADDRESS", i)
      arr(COL_COMPUTER_NAME) = g_SASC.GetValue("COMPUTER_NAME", i)
      arr(COL_BPS) = g_SASC.GetValue("BPS", i)
      arr(COL_DEPLOY_FLAG) = g_SASC.GetValue("DEPLOY_FLAG", i)
      arr(COL_DEPLOY_FLAG_DESC) = GetDeployFlagDesc(arr(COL_DEPLOY_FLAG))
      Call m_arr.Add(arr)
   Next
   Call RebindGrid
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdSearch_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
   Resume BEFORE_EXIT
End Sub

Private Sub cmdUpdNode_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Dim sErrMsg As String
Dim nSelected As Long
Dim nEmptyBps As Long
Dim sDeployFlag As String
Dim sDeployFlagDesc As String
Dim nRowCount As Long
Dim i As Long
   
Dim pFrmInputBps As frmInputBps
Dim sUpdateBps As String
   
   nSelected = 0
   nEmptyBps = 0
   For i = 1 To m_arr.ItemCount
      If val(m_arr(i, COL_SELECT)) <> 0 Then
         nSelected = nSelected + 1
         
         If Len(m_arr(i, COL_BPS)) = 0 Then
            nEmptyBps = nEmptyBps + 1
         End If
      End If
   Next
   If nSelected <= 0 Then
      Call ShowMsg(Format_MSG(MSG_SEC_ERR_0018), vbInformation)
      GoTo BEFORE_EXIT
   End If
   
   If Index = 0 Or Index = 1 Then
      '== Add/Remove Node List ==
      
      Select Case Index
         Case 0
            If nEmptyBps > 0 Then
               Call ShowMsg("ต้องกำหนดค่า BPS ของเครื่องลูกข่ายที่เลือกให้ครบ", vbInformation)
               GoTo BEFORE_EXIT
            End If
            If ShowMsg("คุณต้องการเพิ่มเครื่องลูกข่ายที่เลือกเข้าใน Node List ใช่หรือไม่", vbQuestion Or vbOKCancel) <> vbOK Then
               GoTo BEFORE_EXIT
            End If
            sDeployFlag = CStr(CONST_DEPLOY_FLAG_Y)
         Case 1
            If ShowMsg("คุณต้องการลบเครื่องลูกข่ายที่เลือกออกจาก Node List ใช่หรือไม่", vbQuestion Or vbOKCancel) <> vbOK Then
               GoTo BEFORE_EXIT
            End If
            sDeployFlag = CStr(CONST_DEPLOY_FLAG_N)
      End Select
      sDeployFlagDesc = GetDeployFlagDesc(sDeployFlag)
      
      If Not SEC_LstClientRegister(sErrMsg, "", "", "", "", "", "", "", "", "", "", "", "", "1", nRowCount) Then
         Call ShowMsg(sErrMsg, vbInformation, g_SASC.fmtDBErrMsg)
         GoTo BEFORE_EXIT
      End If
      If Not DTMA_AddNodeList(sErrMsg, m_DTMSHost, m_DTMSPort, sDeployFlag, "", nRowCount) Then
         Call ShowMsg(sErrMsg, vbInformation)
         GoTo BEFORE_EXIT
      End If
      If Not DEP_UpdNode(sErrMsg, sDeployFlag) Then
         Call ShowMsg(sErrMsg, vbInformation, g_SASC.fmtDBErrMsg)
         GoTo BEFORE_EXIT
      End If
      
      For i = 1 To m_arr.ItemCount
         If val(m_arr(i, COL_SELECT)) <> 0 Then
            m_arr(i, COL_DEPLOY_FLAG) = sDeployFlag
            m_arr(i, COL_DEPLOY_FLAG_DESC) = sDeployFlagDesc
         End If
      Next
      Call RebindGrid
      
      Call ShowMsg(Format_MSG(MSG_ORG_ERR_0060), vbInformation)
      
   ElseIf Index = 2 Then
      '== Change BPS ==
      
      Set pFrmInputBps = New frmInputBps
      Load pFrmInputBps
      pFrmInputBps.Show vbModal
      If pFrmInputBps.RetVal <> ev_RET_OK Then
         GoTo BEFORE_EXIT
      End If
      sUpdateBps = pFrmInputBps.RetBps
      Unload pFrmInputBps
      Set pFrmInputBps = Nothing
      
      If Not SEC_LstClientRegister(sErrMsg, "", "", "", "", "", "", "", "", "", "", "", "", "1", nRowCount) Then
         Call ShowMsg(sErrMsg, vbInformation, g_SASC.fmtDBErrMsg)
         GoTo BEFORE_EXIT
      End If
      If Not DTMA_AddNodeList(sErrMsg, m_DTMSHost, m_DTMSPort, "", sUpdateBps, nRowCount) Then
         Call ShowMsg(sErrMsg, vbInformation)
         GoTo BEFORE_EXIT
      End If
      If Not DEP_UpdBps(sErrMsg, sUpdateBps) Then
         Call ShowMsg(sErrMsg, vbInformation, g_SASC.fmtDBErrMsg)
         GoTo BEFORE_EXIT
      End If
      
      For i = 1 To m_arr.ItemCount
         If val(m_arr(i, COL_SELECT)) <> 0 Then
            m_arr(i, COL_BPS) = sUpdateBps
         End If
      Next
      Call RebindGrid
      
      Call ShowMsg(Format_MSG(MSG_ORG_ERR_0060), vbInformation)
   End If

BEFORE_EXIT:
   On Error Resume Next
   If Not mLock Is Nothing Then mLock.UnlockUI
   If Not pFrmInputBps Is Nothing Then
      Unload pFrmInputBps
      Set pFrmInputBps = Nothing
   End If
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdUpdNode_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
   Resume BEFORE_EXIT
End Sub

Private Function DEP_UpdNode(ByRef sErrMsg As String, ByVal sDeployFlag As String) As Boolean
On Error GoTo ErrHandle
Dim nSelected As Long
Dim i As Long

   Call SASC_Clear
   
   nSelected = 0
   For i = 1 To m_arr.ItemCount
      If val(m_arr(i, COL_SELECT)) <> 0 Then
         If Not SASC_AddValue("CLIENT_ID", m_arr(i, COL_CLIENT_ID), sErrMsg, nSelected) Then GoTo BEFORE_EXIT
         If Not SASC_AddValue("DEPLOY_FLAG", sDeployFlag, sErrMsg, nSelected) Then GoTo BEFORE_EXIT
         nSelected = nSelected + 1
      End If
   Next
   If Not SASC_AddValue("RECORD_COUNT", CStr(nSelected), sErrMsg) Then GoTo BEFORE_EXIT
   If Not SASC_CallService("DEP_UpdNode", sErrMsg, g_lTOSearch) Then GoTo BEFORE_EXIT
   If Not SASC_RetOK(sErrMsg) Then GoTo BEFORE_EXIT
   
   DEP_UpdNode = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DEP_UpdNode")
   Err.Raise gErrhandler.LastErrNo, "DEP_UpdNode", gErrhandler.LastErrMsg
End Function

Private Function DEP_UpdBps(ByRef sErrMsg As String, ByVal sBps As String) As Boolean
On Error GoTo ErrHandle
Dim nSelected As Long
Dim i As Long

   Call SASC_Clear
   
   nSelected = 0
   For i = 1 To m_arr.ItemCount
      If val(m_arr(i, COL_SELECT)) <> 0 Then
         If Not SASC_AddValue("CLIENT_ID", m_arr(i, COL_CLIENT_ID), sErrMsg, nSelected) Then GoTo BEFORE_EXIT
         If Not SASC_AddValue("BPS", sBps, sErrMsg, nSelected) Then GoTo BEFORE_EXIT
         nSelected = nSelected + 1
      End If
   Next
   If Not SASC_AddValue("RECORD_COUNT", CStr(nSelected), sErrMsg) Then GoTo BEFORE_EXIT
   If Not SASC_CallService("DEP_UpdBps", sErrMsg, g_lTOSearch) Then GoTo BEFORE_EXIT
   If Not SASC_RetOK(sErrMsg) Then GoTo BEFORE_EXIT
   
   DEP_UpdBps = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DEP_UpdBps")
   Err.Raise gErrhandler.LastErrNo, "DEP_UpdBps", gErrhandler.LastErrMsg
End Function

Private Function DTMA_AddNodeList(ByRef sErrMsg As String, ByVal sDTMSHost As String, ByVal sDTMSPort As String, ByVal sUpdateDeployFlag As String, ByVal sUpdateBps As String, ByVal nRowCount As Long) As Boolean
On Error GoTo ErrHandle
Dim pFrmDTMA As frmDTMA
Dim ctlDTMA As DTMA
Dim lngDTMSPort As Long
Dim sMacAddress As String
Dim sComputerName As String
Dim sDeployFlag As String
Dim sBps As String
Dim lngBps As Long
Dim nAffected As Long
Dim i As Long
Dim k As Long

   Set pFrmDTMA = New frmDTMA
   Set ctlDTMA = pFrmDTMA.DTMA1
   lngDTMSPort = val(sDTMSPort)
   
   Call gErrhandler.WriteLog("=====================================================================")
   Call gErrhandler.WriteLog("#DTMA_AddNodeList")
   Call gErrhandler.WriteLog("#DTMSHost=[" & sDTMSHost & "]")
   Call gErrhandler.WriteLog("#DTMSPort=[" & lngDTMSPort & "]")
   
   If (Right$(App.path, 1) <> "\") Then
      If Not ctlDTMA.SetLogDir(App.path & "\" & "LOG" & "\") Then
         Call gErrhandler.WriteLog("#DTMA could not set LogDir [" & App.path & "\" & "LOG" & "\" & "]")
      End If
   Else
      If Not ctlDTMA.SetLogDir(App.path & "LOG" & "\") Then
         Call gErrhandler.WriteLog("#DTMA could not set LogDir [" & App.path & "LOG" & "\" & "]")
      End If
   End If
   
   If Not ctlDTMA.SetHost(sDTMSHost, lngDTMSPort) Then
      sErrMsg = ctlDTMA.GetLastError
      GoTo BEFORE_EXIT
   End If
   If Not ctlDTMA.ClearNodeList Then
      sErrMsg = ctlDTMA.GetLastError
      GoTo BEFORE_EXIT
   End If
   nAffected = 0
   For i = 0 To nRowCount - 1
      sMacAddress = g_SASC.GetValue("MAC_ADDRESS", i)
      'sComputerName = g_SASC.GetValue("COMPUTER_NAME", i)
      sComputerName = ""
      sDeployFlag = g_SASC.GetValue("DEPLOY_FLAG", i)
      sBps = g_SASC.GetValue("BPS", i)
      
      k = m_arr.FindItem(COL_MAC_ADDRESS, sMacAddress)
      If k > 0 Then
         If val(m_arr(k, COL_SELECT)) <> 0 Then
            If Len(sUpdateDeployFlag) > 0 Then
               If sDeployFlag <> sUpdateDeployFlag Then
                  sDeployFlag = sUpdateDeployFlag
                  nAffected = nAffected + 1
               End If
            ElseIf Len(sUpdateBps) > 0 Then
               sBps = sUpdateBps
               m_arr(k, COL_DEPLOY_FLAG) = sDeployFlag
               If sDeployFlag = CONST_DEPLOY_FLAG_Y Then
                  nAffected = nAffected + 1
               End If
            End If
         End If
      End If
      
      If sDeployFlag = CONST_DEPLOY_FLAG_Y Then
         lngBps = val(sBps)
         Call gErrhandler.WriteLog("#IP=[],#MAC=[" & sMacAddress & "],#COMPUTER_NAME=[" & sComputerName & "],#CPS=[" & lngBps & "]")
         If Not ctlDTMA.AddNodeList("", sMacAddress, sComputerName, lngBps) Then
            sErrMsg = ctlDTMA.GetLastError
            GoTo BEFORE_EXIT
         End If
      End If
   Next
   
   Call gErrhandler.WriteLog("#nAffected=[" & nAffected & "]")
   Call gErrhandler.WriteLog("--------------------------------------------------------------------")
   If nAffected > 0 Then
      If Not ctlDTMA.SendNodeList Then
         sErrMsg = ctlDTMA.GetLastError
         GoTo BEFORE_EXIT
      End If
      Call gErrhandler.WriteLog("Add node list successfully")
   Else
      Call gErrhandler.WriteLog("Reject add node list")
   End If
   
   DTMA_AddNodeList = True
BEFORE_EXIT:
   On Error Resume Next
   Set ctlDTMA = Nothing
   If Not pFrmDTMA Is Nothing Then
      Unload pFrmDTMA
      Set pFrmDTMA = Nothing
   End If
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DTMA_AddNodeList")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
   Resume BEFORE_EXIT
End Function
