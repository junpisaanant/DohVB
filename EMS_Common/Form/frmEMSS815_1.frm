VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS815_1 
   BackColor       =   &H80000014&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ค้นหาศูนย์เครื่องจักรกล"
   ClientHeight    =   6825
   ClientLeft      =   3510
   ClientTop       =   1485
   ClientWidth     =   10710
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6825
   ScaleWidth      =   10710
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton cmdEnd 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   9390
      TabIndex        =   6
      Top             =   6330
      Width           =   1230
   End
   Begin VB.CommandButton cmdChoose 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   60
      TabIndex        =   5
      Top             =   6330
      Width           =   1230
   End
   Begin VB.Frame fService_option 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการสืบค้น"
      ForeColor       =   &H00000000&
      Height          =   1670
      Left            =   60
      TabIndex        =   7
      Top             =   90
      Width           =   10575
      Begin VB.CheckBox chkAllRow 
         BackColor       =   &H80000005&
         Caption         =   "เลือกทั้งหมด"
         Height          =   255
         Left            =   360
         TabIndex        =   11
         Top             =   1320
         Width           =   1215
      End
      Begin EMS.SmartTextBox txtOrgName 
         Height          =   315
         Left            =   2100
         TabIndex        =   1
         Top             =   930
         Width           =   3465
         _ExtentX        =   6112
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   250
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
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   375
         Left            =   8385
         TabIndex        =   3
         Top             =   930
         Width           =   1365
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   375
         Left            =   8385
         TabIndex        =   2
         Top             =   540
         Width           =   1365
      End
      Begin MSMask.MaskEdBox MskAddress 
         Height          =   315
         Left            =   2100
         TabIndex        =   0
         Top             =   540
         Width           =   750
         _ExtentX        =   1323
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         BackColor       =   16777215
         ForeColor       =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin VB.Label Label3 
         Alignment       =   2  'Center
         BackColor       =   &H80000009&
         BackStyle       =   0  'Transparent
         Caption         =   "เครื่องจักรงานเงินทุน ฯ"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   2670
         TabIndex        =   10
         Top             =   150
         Width           =   4950
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ชื่อศูนย์เครื่องจักรกล"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   570
         TabIndex        =   9
         Top             =   960
         Width           =   1455
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "รหัสศูนย์เครื่องจักรกล"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   480
         TabIndex        =   8
         Top             =   570
         Width           =   1545
      End
   End
   Begin GridEX20.GridEX grdData 
      Height          =   4400
      Left            =   60
      TabIndex        =   4
      Top             =   1800
      Width           =   10560
      _ExtentX        =   18627
      _ExtentY        =   7752
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      HideSelection   =   2
      HeaderStyle     =   3
      MethodHoldFields=   -1  'True
      AllowEdit       =   0   'False
      BorderStyle     =   2
      GroupByBoxVisible=   0   'False
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS815_1.frx":0000
      FormatStyle(2)  =   "frmEMSS815_1.frx":015C
      FormatStyle(3)  =   "frmEMSS815_1.frx":020C
      FormatStyle(4)  =   "frmEMSS815_1.frx":02C0
      FormatStyle(5)  =   "frmEMSS815_1.frx":0398
      FormatStyle(6)  =   "frmEMSS815_1.frx":0450
      ImageCount      =   0
      PrinterProperties=   "frmEMSS815_1.frx":0530
   End
End
Attribute VB_Name = "frmEMSS815_1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS815_1"
Private SCREEN_ID As String ' "EMSS815_1"
Private TITLE_NAME  As String ' "ค้นหาหน่วยงาน"

Private Const CONST_COL_COUNT = 8
Private Const CONST_CHECKE_BOX = 0
Private Const CONST_ORG_CODE = 1
Private Const CONST_ORG_NAME = 2
Private Const CONST_ORG_CENTER = 3
Private Const CONST_ORG_TASK = 4
Private Const CONST_ORG_LEVEL = 5
Private Const CONST_STATUS = 6
Private Const CONST_Org_ID = 7

Private mOrg_ID As Long
Private mOrg_Code As String
Private mORG_SUBCODE As String
Private mOrg_Name As String
Private mOrg_Center As String
Private mORG_TASK As String
Private mORG_LEVEL As String
Private mStatus As String

Private mInOrgCode As String
Private mInOrgName As String
Private mLockOrg As Boolean
Private m_Cancel As Boolean
Private mServiceOption As String
Private mLevelType As String
Private mAmphurLevel  As String

Private sCode As String
Private sSubCode As String

Private mCase As String
Private mIN_STATUS As String
Private mORDER_BY As String
Private mINCLUDE_SUB_ORG As String
Private mWITH_IN_ORG_LOGIN As String

Private mCGridEx As CGridEX
Private mCArray As CgrdArray
Private globIsClickEvent As Boolean
Private smf As clsSMFStore
Private mRealKeys As Dictionary

Private isTxtOrgNameChangeEvent As Boolean
Private isMskOrgIdChangeEvent As Boolean
Private isChkAllRowClickEvent As Boolean
Private isLoadDefaultData As Boolean

Public Property Let gService_Option(pData As String)
   mServiceOption = pData
End Property

Public Property Let gINCLUDE_SUB_ORG(pData As String)
   mINCLUDE_SUB_ORG = pData
End Property

Public Property Let gWITH_IN_ORG_LOGIN(pData As String)
   mWITH_IN_ORG_LOGIN = pData
End Property

Public Property Let gORDER_BY(pData As String)
   mORDER_BY = pData
End Property

Public Property Let gSTATUS(pData As String)
   mIN_STATUS = pData
End Property

Public Property Let gCase(pData As String)
   mCase = pData
End Property

Public Property Let gSCREEN_ID(pData As String)
   SCREEN_ID = pData
End Property

Public Property Let gTITLE_NAME(pData As String)
   TITLE_NAME = pData
End Property

Public Property Get SelectCancel() As Boolean
   SelectCancel = m_Cancel
End Property

Public Property Let gService_Type(pData As String)
   mLevelType = pData
End Property

Public Property Let gAMPHUR_LEVEL(pData As String)
   mAmphurLevel = pData
End Property

Public Property Get gORG_ID() As Long
   gORG_ID = mOrg_ID
End Property

Public Property Get gORG_CODE() As String
   gORG_CODE = mOrg_Code
End Property

Public Property Get gORG_SUBCODE() As String
   gORG_SUBCODE = mORG_SUBCODE
End Property
Public Property Get gOrg_Name() As String
   gOrg_Name = mOrg_Name
End Property

Public Property Get gOrg_Center() As String
   gOrg_Center = mOrg_Center
End Property

Public Property Get gORG_TASK() As String
   gORG_TASK = mORG_TASK
End Property
Public Property Get gORG_LEVEL() As Long
   gORG_LEVEL = mORG_LEVEL
End Property

Public Property Get gSTATUS() As String
   gSTATUS = mStatus
End Property

Public Property Get selectedCodeArray() As String()
On Error GoTo errHandle
   selectedCodeArray = smf.selectedRowKeysArray
BEFORE_EXIT:
   Exit Property
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_selectedCodeArray")
   Err.Raise gErrhandler.LastErrNo, "PropGet_selectedCodeArray", gErrhandler.LastErrMsg
End Property

Public Property Get selectedCode() As Dictionary
On Error GoTo errHandle
   Set selectedCode = smf.getSelectedRowKeys
BEFORE_EXIT:
   Exit Property
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_selectedCode")
   Err.Raise gErrhandler.LastErrNo, "PropGet_selectedCode", gErrhandler.LastErrMsg
End Property

Public Property Let selectedCode(ByVal keys As Dictionary)
On Error GoTo errHandle
   If Not keys Is Nothing Then
      Set mRealKeys = keys
   Else
      Set mRealKeys = New Dictionary
   End If

BEFORE_EXIT:
   Exit Property
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropLet_selectedCode")
   Err.Raise gErrhandler.LastErrNo, "PropLet_selectedCode", gErrhandler.LastErrMsg
End Property

Private Sub chkAllRow_Click()
On Error GoTo errHandle
   Dim i As Long
   Dim chkAllRowChecked As Boolean

   chkAllRowChecked = chkAllRow.value = checked
   If isChkAllRowClickEvent Then
      Call smf.processAllCheck(chkAllRowChecked)
      grdData.Rebind
   End If

   If grdData.Rowcount > 0 Then
      cmdChoose.enabled = smf.selectedRowCount
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
errHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "chkAllRow_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Activate()
On Error GoTo errHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   TITLE_NAME = "ค้นหาข้อมูลศูนย์เครื่องจักรกลปัจจุบัน"
   Me.Caption = TITLE_NAME & Space(1) & "[" & SCREEN_ID & "]"
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
errHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Form_Activate")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancel_Click()
On Error GoTo errHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If mCase <> gConstCaseE9_EMSS907 Then
      If mCase = gConstCaseE9_EMSS905 Then
         If gUser.Org_Center = FLAG_Y Then
            If gUser.Org_Level = gOrgLevel.Region And gUser.ORG_TASK = gOrgTask.Support Then       'R  And S
               Call ClearField
            End If
         End If
      Else
         Call ClearField
      End If
   End If
   m_Cancel = True
   cmdChoose.enabled = False
   mLock.UnlockUI
   If MskAddress.enabled Then MskAddress.SetFocus

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
errHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdChoose_Click()
On Error GoTo errHandle
'   If mCArray.ItemCount > 0 Then
'      Call MyChooseClick
'      m_Cancel = False
'      Unload Me
'   End If

   If smf.dtArray.ItemCount > 0 Then
      Call MyChooseClick
      m_Cancel = False
      Unload Me
   End If

BEFORE_EXIT:
   Exit Sub
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdChoose_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEnd_Click()
On Error GoTo errHandle

   m_Cancel = True
   Unload Me

BEFORE_EXIT:
   Exit Sub
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdEnd_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSearch_Click()
On Error GoTo errHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not ValidateData Then GoTo BEFORE_EXIT
   'If mCase = gConstCaseE5_EMSS501 Or mCase = gConstCaseE5_EMSS503 Or mCase = gConstCaseE5_EMSS504 Or _
   '   mCase = gConstCaseE8_EMSS803 Or mCase = gConstCaseE8_EMSS805 Or mCase = gConstCaseE8_EMSS806 Or _
   '   mCase = gConstCaseE8_EMSS808 Then

      If Not LoadData Then cmdChoose.enabled = False: GoTo BEFORE_EXIT

   'Else
   '   If Not MySearchClick Then cmdChoose.Enabled = False: GoTo BEFORE_EXIT
   'End If

   Call smf.clearSelectedRowKeys
   mLock.UnlockUI
   If grdData.ItemCount > 0 Then
      grdData.SetFocus
      grdData.Row = 1
      'cmdChoose.enabled = True
   Else
      Call smf.dtArray_Clear
      cmdChoose.enabled = False
      If Trim$(MskAddress.Text) <> gConstOrgAddressFormat Then
         If MskAddress.enabled Then MskAddress.SetFocus
      ElseIf Trim$(txtOrgName.Text) <> "" Then
         If txtOrgName.enabled Then txtOrgName.SetFocus
      End If
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
errHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSearch_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Load()
On Error GoTo errHandle

   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If

   isTxtOrgNameChangeEvent = True
   isMskOrgIdChangeEvent = True
   isChkAllRowClickEvent = True
   Call InitForm_Style(Me, True, True)
   Call InitGrid
   Call SETUI
   Call CenterForm(Me)

   isLoadDefaultData = False
   If mRealKeys.count > 1 Then isLoadDefaultData = True

   If isLoadDefaultData Then
      Call smf.setSelectedRowKeys(mRealKeys)
   Else
      Call smf.clearSelectedRowKeys
      Set mRealKeys = New Dictionary
      cmdChoose.enabled = False
   End If

   MskAddress.enabled = Not mLockOrg
   MskAddress.Text = FormatMask(mInOrgCode, gConstOrgAddressMask)
   txtOrgName.enabled = Not mLockOrg
   txtOrgName.Text = mInOrgName
   
   If isLoadDefaultData Then
      isTxtOrgNameChangeEvent = False
      txtOrgName.Text = "*"
      If Not LoadData Then cmdChoose.enabled = False: GoTo BEFORE_EXIT
      cmdChoose.enabled = True
      
      txtOrgName.Text = ""
   End If
   
   isTxtOrgNameChangeEvent = False

'########## Comment ออก ส่ง parameter เข้ามา ###############
'      mLevelType = gUser.Org_Level
   If mLevelType = gOrgIntType.External Then              'E
    Label3.Caption = ORG_SEARCH_EX                          '"ภายนอกกรมทางหลวง"
   ElseIf mLevelType = gOrgLevel.Department Then          'D
    Label3.Caption = ORG_SEARCH_IN_ALL                      '"ภายในกรมทางหลวงทั้งหมด"
   ElseIf mLevelType = gOrgLevel.Region Then              'R
    Label3.Caption = ORG_SEARCH_IN_REGION                   '"สำนักและหน่วยงานในสังกัด"
   ElseIf mLevelType = gOrgLevel.Province Then            'P
    Label3.Caption = ORG_SEARCH_IN_PROVINCE                 '"แขวงและหน่วยงานในสังกัด"
   End If
   m_Cancel = True

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
errHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SETUI()
On Error GoTo errHandle
   If mCase = gConstCaseE9_EMSS907 Then
      MskAddress.Text = gUser.Org_Code & "-" & gUser.Org_SubCode
      MskAddress.enabled = False
      txtOrgName.enabled = False
   ElseIf mCase = gConstCaseE9_EMSS905 Then
      If gUser.Org_Center <> FLAG_Y Then
         MskAddress.Text = gUser.Org_Code & "-" & gUser.Org_SubCode
         MskAddress.enabled = False
         txtOrgName.enabled = False
      Else
         If gUser.Org_Level <> gOrgLevel.Region Or gUser.ORG_TASK <> gOrgTask.Support Then       'R  And S
            MskAddress.Text = gUser.Org_Code & "-" & gUser.Org_SubCode
            MskAddress.enabled = False
            txtOrgName.enabled = False
         End If
      End If
   End If

BEFORE_EXIT:
   Exit Sub
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SETUI")
   Err.Raise gErrhandler.LastErrNo, "SETUI", gErrhandler.LastErrMsg
End Sub

Private Sub ClearField()
On Error GoTo errHandle
   Dim obj As control

   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.Text = ""
      End If
   Next

   Call smf.clearSelectedRowKeys
   MskAddress.Text = gConstOrgAddressFormat
Exit Sub
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub InitGrid()
On Error GoTo errHandle
   Dim colNew As JSColumn

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexCheckBox, jgexEditCheckBox, "", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสศูนย์เครื่องจักรกล", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อศูนย์เครื่องจักรกล", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ส่วนกลาง", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทงาน", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ระดับหน่วยงาน", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสอ้างอิงหน่วยงาน", 0, jgexAlignCenter, , , False)

   m_TotalWidth = 16

   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   'Call mCArray.init(CONST_COL_COUNT)
   'Call mCGridEx.InitObject(grdData, mCArray, , False)

   globIsClickEvent = True
   Set smf = New clsSMFStore
   Call smf.dtArray_Init(CONST_COL_COUNT)
   Call mCGridEx.InitObject(grdData, smf.dtArray, , True)
   
   Call mCGridEx.Rebind
   
   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
   grdData.AllowEdit = True

BEFORE_EXIT:
   Exit Sub
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function MySearchClick() As Boolean
On Error GoTo errHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim sData As String

   Dim sService_option As String
   Dim sAmphur_level As String
   Dim sOrg_Code As String
   Dim sOrg_subcode As String
   Dim sOrg_name As String
   Dim sOrg_name_like As String
   Dim sStatus As String
   Dim sOrder_by As String
   Dim sHaveLike As String

   Dim Rowcount As Long
   Dim pData() As String
   Dim i As Long

   mCArray.Clear

   MySearchClick = False

   sOrg_Code = sCode           'Get From Validate
   sOrg_subcode = sSubCode     'Get From Validate
   sOrg_name = Trim$(txtOrgName.Text)

   sService_option = mLevelType
   sAmphur_level = mAmphurLevel
   sOrg_name_like = "N"

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Trim$(sOrg_Code) <> "" Then
      If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORG_CODE", sOrg_Code) Then GoTo BEFORE_EXIT
   End If

   If Trim$(sOrg_subcode) <> "" Then
      If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORG_SUBCODE", sOrg_subcode) Then GoTo BEFORE_EXIT
   End If

   If Trim$(sOrg_name) <> "" Then
      Call ReplaceStarWithPercent(sOrg_name, sOrg_name_like)
      If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORG_NAME", sOrg_name) Then GoTo BEFORE_EXIT
   End If
   
   If Trim$(mIN_STATUS) <> "" Then
      If Not modUtil.SASDAddVar(gSaSc, pSASD, "STATUS", mIN_STATUS) Then GoTo BEFORE_EXIT
   End If

   If Trim$(mORDER_BY) <> "" Then
      If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORDER_BY", mORDER_BY) Then GoTo BEFORE_EXIT
   End If

   If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORG_NAME_LIKE", sOrg_name_like) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", sService_option) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "AMPHUR_LEVEL", sAmphur_level) Then GoTo BEFORE_EXIT
   If Not modUtil.CallService(gSaSc, "E1_SrhOrg", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
   If rcode <= 0 Then
      Call GetResMsg(ERR_CODE_LOAD_FAIL, , "E1_SrhOrg " & gSaSc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
      Call EndProgram
      GoTo BEFORE_EXIT
   End If

   sData = gSaSc.SASDGetValue(rcode, "RET_CODE")
   If val(sData) = RET_DATA_NOT_FOUND Then
      mCGridEx.Rebind
      Call GetResMsg(0, GetMsg(No_Data_Found), , vbInformation, MSG_TITLE_INFORMATION)
      GoTo BEFORE_EXIT
   ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
      sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
      Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If

   sData = gSaSc.SASDGetValue(rcode, "ROWS")
   Rowcount = val(sData)

   ReDim pData(CONST_COL_COUNT - 1) As String
   For i = 0 To Rowcount - 1

      pData(CONST_Org_ID) = gSaSc.SASDGetValue(rcode, "ORG_ID" & "[" & i & "]")
      pData(CONST_ORG_CODE) = gSaSc.SASDGetValue(rcode, "ORG_CODE" & "[" & i & "]") & "-" & gSaSc.SASDGetValue(rcode, "ORG_SUBCODE" & "[" & i & "]")
      pData(CONST_ORG_NAME) = gSaSc.SASDGetValue(rcode, "ORG_NAME" & "[" & i & "]")
      If (gSaSc.SASDGetValue(rcode, "ORG_CENTER" & "[" & i & "]") = "Y") Then
         pData(CONST_ORG_CENTER) = "ส่วนกลาง"
      ElseIf (gSaSc.SASDGetValue(rcode, "ORG_CENTER" & "[" & i & "]") = "N") Then
         pData(CONST_ORG_CENTER) = "ภูมิภาค"
      Else
         pData(CONST_ORG_CENTER) = ""
      End If
      If (gSaSc.SASDGetValue(rcode, "ORG_TASK" & "[" & i & "]") = "C") Then
         pData(CONST_ORG_TASK) = "งานก่อสร้าง"
      ElseIf (gSaSc.SASDGetValue(rcode, "ORG_TASK" & "[" & i & "]") = "M") Then
         pData(CONST_ORG_TASK) = "งานบำรุง"
      ElseIf (gSaSc.SASDGetValue(rcode, "ORG_TASK" & "[" & i & "]") = "S") Then
         pData(CONST_ORG_TASK) = "สนับสนุน"
      Else
         pData(CONST_ORG_TASK) = ""
      End If

      If Trim$(gSaSc.SASDGetValue(rcode, "ORG_LEVEL" & "[" & i & "]")) = "D" Then
         pData(CONST_ORG_LEVEL) = "กรม"
      ElseIf ((gSaSc.SASDGetValue(rcode, "ORG_LEVEL" & "[" & i & "]") = "1") Or (gSaSc.SASDGetValue(rcode, "ORG_LEVEL" & "[" & i & "]") = "R")) Then
         pData(CONST_ORG_LEVEL) = "สำนัก / ศูนย์ / กอง"
      ElseIf ((gSaSc.SASDGetValue(rcode, "ORG_LEVEL" & "[" & i & "]") = "2") Or (gSaSc.SASDGetValue(rcode, "ORG_LEVEL" & "[" & i & "]") = "P")) Then
         pData(CONST_ORG_LEVEL) = "แขวง / โครงการ / ส่วน"
      ElseIf ((gSaSc.SASDGetValue(rcode, "ORG_LEVEL" & "[" & i & "]") = "3") Or (gSaSc.SASDGetValue(rcode, "ORG_LEVEL" & "[" & i & "]") = "A")) Then
         pData(CONST_ORG_LEVEL) = "หมวด"
      Else
         pData(CONST_ORG_LEVEL) = ""
      End If

      If (gSaSc.SASDGetValue(rcode, "STATUS" & "[" & i & "]") = "Y") Then
         pData(CONST_STATUS) = "ใช้งาน"
      ElseIf (gSaSc.SASDGetValue(rcode, "STATUS" & "[" & i & "]") = "N") Then
         pData(CONST_STATUS) = "ยกเลิก"
      Else
         pData(CONST_STATUS) = ""
      End If

      'mCArray.Add pData
      smf.newRow pData
STEP_OUT:
      '------------------
   Next i

   mCGridEx.Rebind

   MySearchClick = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
errHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "MySearchClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Private Function LoadData() As Boolean
On Error GoTo errHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim sData As String

   Dim sService_option As String
   Dim sAmphur_level As String
   Dim sOrg_Code As String
   Dim sOrg_subcode As String
   Dim sOrg_name As String
   Dim sOrg_name_like As String
   Dim sStatus As String
   Dim sOrder_by As String
   Dim sHaveLike As String
   Dim sOrg_Center As String
   Dim sORG_ID_LOGIN As String
   Dim Rowcount As Long
   Dim pData() As String
   Dim i As Long, iCount As Long
   Dim out_ORG_ID As String, out_ORG_CODE As String
   Dim out_ORG_SUBCODE As String, out_ORG_NAME As String
   Dim out_ORG_CENTER As String, out_ORG_TASK As String
   Dim out_ORG_LEVEL As String, out_status As String

   Dim lng_ORG_ID As Long, lng_ORG_CODE As Long
   Dim lng_ORG_SUBCODE As Long, lng_ORG_NAME As Long
   Dim lng_ORG_CENTER As Long, lng_ORG_TASK As Long
   Dim lng_ORG_LEVEL As Long, lng_STATUS As Long
   Dim blnFlagOverLimitRows As Boolean, blnEOF As Boolean

   mCArray.Clear
   Call smf.dtArray_Clear

   LoadData = False

   sOrg_Code = sCode           'Get From Validate
   sOrg_subcode = sSubCode     'Get From Validate
   sOrg_name = Trim$(txtOrgName.Text)
   sOrg_Center = gUser.Org_Center
   sORG_ID_LOGIN = gUser.ORG_ID
   If Len(mServiceOption) = 0 Then
      sService_option = gOrgIntType.Internal
   Else
      sService_option = mServiceOption
   End If
   sAmphur_level = mAmphurLevel
   sOrg_name_like = "N"
   If Trim$(mINCLUDE_SUB_ORG) = "" Then mINCLUDE_SUB_ORG = "Y"
   If Trim$(mWITH_IN_ORG_LOGIN) = "" Then mWITH_IN_ORG_LOGIN = "N"

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not modUtil.SASDAddVar(gSaSc, pSASD, "INCLUDE_SUB_ORG", mINCLUDE_SUB_ORG) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "WITH_IN_ORG_LOGIN", mWITH_IN_ORG_LOGIN) Then GoTo BEFORE_EXIT

   If Trim$(sOrg_Code) <> "" Then
      If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORG_CODE", sOrg_Code) Then GoTo BEFORE_EXIT
   End If

   If Trim$(sOrg_subcode) <> "" Then
      If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORG_SUBCODE", sOrg_subcode) Then GoTo BEFORE_EXIT
   End If

   If Trim$(sOrg_name) <> "" Then
      Call ReplaceStarWithPercent(sOrg_name, sOrg_name_like)
      If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORG_NAME", sOrg_name) Then GoTo BEFORE_EXIT
   End If

   If Trim$(mIN_STATUS) <> "" Then
      If Not modUtil.SASDAddVar(gSaSc, pSASD, "STATUS", mIN_STATUS) Then GoTo BEFORE_EXIT
   End If

   If Trim$(mORDER_BY) <> "" Then
      If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORDER_BY", mORDER_BY) Then GoTo BEFORE_EXIT
   End If

   If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORG_NAME_LIKE", sOrg_name_like) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", sService_option) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "AMPHUR_LEVEL", sAmphur_level) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORG_CENTER", sOrg_Center) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORG_ID_LOGIN", sORG_ID_LOGIN) Then GoTo BEFORE_EXIT

   If Not modUtil.CallService(gSaSc, "E5_SrhOrg", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
   If rcode <= 0 Then
      Call GetResMsg(ERR_CODE_LOAD_FAIL, , "E5_SrhOrg " & gSaSc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
      Call EndProgram
      GoTo BEFORE_EXIT
   End If

   sData = gSaSc.SASDGetValue(rcode, "RET_CODE")
   If val(sData) = RET_DATA_NOT_FOUND Then
      mCGridEx.Rebind
      Call GetResMsg(0, GetMsg(No_Data_Found), , vbInformation, MSG_TITLE_INFORMATION)
      GoTo BEFORE_EXIT
   ElseIf val(sData) = RET_OVER_MAX_LIMIT_ROW Then
      blnFlagOverLimitRows = True
   ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
      sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
      Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If

   sData = gSaSc.SASDGetValue(rcode, ROW_COUNT)
   Rowcount = val(sData)
   out_ORG_ID = SASDGetValue(gSaSc, rcode, "ORG_ID")
   out_ORG_CODE = SASDGetValue(gSaSc, rcode, "ORG_CODE")
   out_ORG_SUBCODE = SASDGetValue(gSaSc, rcode, "ORG_SUBCODE")
   out_ORG_NAME = SASDGetValue(gSaSc, rcode, "ORG_NAME")
   out_ORG_CENTER = SASDGetValue(gSaSc, rcode, "ORG_CENTER")
   out_ORG_TASK = SASDGetValue(gSaSc, rcode, "ORG_TASK")
   out_ORG_LEVEL = SASDGetValue(gSaSc, rcode, "ORG_LEVEL")
   out_status = SASDGetValue(gSaSc, rcode, "STATUS")

   lng_ORG_ID = 1: lng_ORG_CODE = 1
   lng_ORG_SUBCODE = 1: lng_ORG_NAME = 1
   lng_ORG_CENTER = 1: lng_ORG_TASK = 1
   lng_ORG_LEVEL = 1: lng_STATUS = 1

   ReDim pData(CONST_COL_COUNT - 1) As String
   For i = 0 To Rowcount - 1
      pData(CONST_Org_ID) = GetParam(out_ORG_ID, lng_ORG_ID, blnEOF)
      pData(CONST_ORG_CODE) = GetParam(out_ORG_CODE, lng_ORG_CODE, blnEOF) & "-" & GetParam(out_ORG_SUBCODE, lng_ORG_SUBCODE, blnEOF)
      pData(CONST_ORG_NAME) = GetParam(out_ORG_NAME, lng_ORG_NAME, blnEOF)
      pData(CONST_ORG_CENTER) = GetParam(out_ORG_CENTER, lng_ORG_CENTER, blnEOF)
      pData(CONST_ORG_TASK) = GetParam(out_ORG_TASK, lng_ORG_TASK, blnEOF)
      pData(CONST_ORG_LEVEL) = GetParam(out_ORG_LEVEL, lng_ORG_LEVEL, blnEOF)
      pData(CONST_STATUS) = GetParam(out_status, lng_STATUS, blnEOF)

      If mCase = gConstCaseE5_EMSS501 Then
         If (Trim$(pData(CONST_ORG_LEVEL)) = gOrgLevel.Region And Trim$(pData(CONST_ORG_TASK)) <> gOrgTask.Maintenance) Or _
            (Trim$(pData(CONST_ORG_LEVEL)) = gOrgLevel.Province And Trim$(pData(CONST_ORG_TASK)) <> gOrgTask.Constract) Then
            GoTo STEP_OUT
         End If
      End If

      If Trim$(pData(CONST_ORG_CENTER)) = gOrgCenter.Org_Center_Y_Code Then
         pData(CONST_ORG_CENTER) = gOrgCenter.Org_Center_Y_Name
      ElseIf Trim$(pData(CONST_ORG_CENTER)) = gOrgCenter.Org_Center_N_Code Then
         pData(CONST_ORG_CENTER) = gOrgCenter.Org_Center_N_Name
      Else
         pData(CONST_ORG_CENTER) = ""
      End If

      If Trim$(pData(CONST_ORG_TASK)) = gOrgTask.Constract Then
         pData(CONST_ORG_TASK) = gOrgTask.ConstractName
      ElseIf Trim$(pData(CONST_ORG_TASK)) = gOrgTask.Maintenance Then
         pData(CONST_ORG_TASK) = gOrgTask.MaintenanceName
      ElseIf Trim$(pData(CONST_ORG_TASK)) = gOrgTask.Support Then
         pData(CONST_ORG_TASK) = gOrgTask.SupportName
      Else
         pData(CONST_ORG_TASK) = ""
      End If

      If Trim$(pData(CONST_ORG_LEVEL)) = gOrgLevel.Department Then
         pData(CONST_ORG_LEVEL) = gOrgLevel.DepartmentName
      ElseIf Trim$(pData(CONST_ORG_LEVEL)) = gOrgLevel.Region Then
         pData(CONST_ORG_LEVEL) = gOrgLevel.RegionName
      ElseIf Trim$(pData(CONST_ORG_LEVEL)) = gOrgLevel.Province Then
         pData(CONST_ORG_LEVEL) = gOrgLevel.ProvinceName
      ElseIf Trim$(pData(CONST_ORG_LEVEL)) = gOrgLevel.Amphur Then
         pData(CONST_ORG_LEVEL) = gOrgLevel.AmphurName
      Else
         pData(CONST_ORG_LEVEL) = ""
      End If

      If Trim$(pData(CONST_STATUS)) = gOrgStatus.Status_Y_Code Then
         pData(CONST_STATUS) = gOrgStatus.Status_Y_Name
      ElseIf Trim$(pData(CONST_STATUS)) = gOrgStatus.Status_N_Code Then
         pData(CONST_STATUS) = gOrgStatus.Status_N_Name
      Else
         pData(CONST_STATUS) = ""
      End If

      If smf.isRowChecked(pData(CONST_ORG_CODE)) Then
         pData(CONST_CHECKE_BOX) = smf.GRID_CHECKED
      Else
         pData(CONST_CHECKE_BOX) = smf.GRID_UNCHECKED
      End If

      iCount = iCount + 1  '  count ในกรณีที่เอาแต่ Level = R
      'mCArray.Add pData
      Call smf.newRow(pData)
STEP_OUT:
      '------------------
   Next i

   If mCase = gConstCaseE5_EMSS501 Then

'      If mCArray.ItemCount < 1 Then
'         Call MsgBox(GetMsg(No_Data_Found), vbInformation, MSG_TITLE_INFORMATION)
'      End if

      If smf.isDataEmpty Then
         Call MsgBox(GetMsg(No_Data_Found), vbInformation, MSG_TITLE_INFORMATION)
         cmdChoose.enabled = False
         GoTo BEFORE_EXIT
      End If

      If iCount = Rowcount Then
         If blnFlagOverLimitRows Then
            'Call GetResMsg(0, GetMsg(Over_Limit_Data_Return, "[" & Rowcount & " Record]" & vbNewLine), , vbInformation, MSG_TITLE_INFORMATION)
            Call ShowMsgOverLimitRows(gSaSc, Rowcount)
         End If
      End If

   Else
      If blnFlagOverLimitRows Then
         'Call GetResMsg(0, GetMsg(Over_Limit_Data_Return, "[" & Rowcount & " Record]" & vbNewLine), , vbInformation, MSG_TITLE_INFORMATION)
         Call ShowMsgOverLimitRows(gSaSc, Rowcount)
      End If
   End If

   Call smf.updateKeys

   If smf.allChecked Then
      chkAllRow.value = checked
   End If

   mCGridEx.Rebind

   LoadData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
errHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo errHandle

   If Not mLock Is Nothing Then Set mLock = Nothing
   If Not mCArray Is Nothing Then Set mCArray = Nothing
   If Not mCGridEx Is Nothing Then Set mCGridEx = Nothing
   If Not frmEMSS815_1 Is Nothing Then Set frmEMSS815_1 = Nothing

BEFORE_EXIT:
   Exit Sub
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub

Private Sub grdData_Click()
On Error GoTo errHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim clickedCol As Long
   Dim clickedRowChecked As Boolean
   isChkAllRowClickEvent = False
   globIsClickEvent = False
   If grdData.Rowcount > 0 Then
      clickedCol = grdData.COL

      clickedRowChecked = grdData.value(CONST_CHECKE_BOX + 1) = smf.GRID_CHECKED

      If clickedCol <> 1 Then
         'Call toggleRowChk
      Else
         If clickedRowChecked Then
            Call addCurrFromTmp
         Else
            Call removeCurrFromTmp
         End If
      End If
      cmdChoose.enabled = smf.selectedRowCount
   End If
   isChkAllRowClickEvent = True
   globIsClickEvent = True

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
errHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdData_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_DblClick()
On Error GoTo errHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   'mLock.UnlockUI
   'Call cmdChoose_Click

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
errHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdData_DblClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo errHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyCode = vbKeyReturn Then
      Set mRealKeys = smf.getSelectedRowKeys
      mOrg_Name = smf.getSelectedItemDesc(CONST_ORG_NAME)
      KeyCode = 0
      mLock.UnlockUI
      Call cmdChoose_Click
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
errHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdData_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function MyChooseClick() As Boolean
On Error GoTo errHandle
   Dim i As Long
   Dim strCode As String

   MyChooseClick = False
   
'   mOrg_ID = Trim$(mCArray.data(grdData.RowIndex(grdData.Row), CONST_ORG_ID))
'   strCode = Trim$(mCArray.data(grdData.RowIndex(grdData.Row), CONST_ORG_CODE))
'   i = InStr(strCode, "-")
'   sCode = left$(strCode, i - 1)
'   sSubCode = Mid$(strCode, i + 1)
'   mOrg_Code = sCode
'   mORG_SUBCODE = sSubCode
'   mOrg_Name = Trim$(mCArray.data(grdData.RowIndex(grdData.Row), CONST_ORG_NAME))
'   mOrg_Center = Trim$(mCArray.data(grdData.RowIndex(grdData.Row), CONST_ORG_CENTER))
'   mORG_TASK = Trim$(mCArray.data(grdData.RowIndex(grdData.Row), CONST_ORG_TASK))
'   mORG_LEVEL = Trim$(mCArray.data(grdData.RowIndex(grdData.Row), CONST_ORG_LEVEL))
'   mStatus = Trim$(mCArray.data(grdData.RowIndex(grdData.Row), CONST_STATUS))

   mRealKeys.RemoveAll
   Set mRealKeys = smf.getSelectedRowKeys
   If mRealKeys.count > 0 Then
      'mOrg_ID = smf.getSelectedItemDesc(CONST_Org_ID)
      strCode = smf.getSelectedItemDesc(CONST_ORG_CODE)
      If strCode <> "" Then
         i = InStr(strCode, "-")
         sCode = left$(strCode, i - 1)
         sSubCode = Mid$(strCode, i + 1)
      End If

      mOrg_Code = sCode
      mORG_SUBCODE = sSubCode

      mOrg_Name = smf.getSelectedItemDesc(CONST_ORG_NAME)
      mOrg_Center = smf.getSelectedItemDesc(CONST_ORG_CENTER)
      mORG_TASK = smf.getSelectedItemDesc(CONST_ORG_TASK)
      mORG_LEVEL = smf.getSelectedItemDesc(CONST_ORG_LEVEL)
      mStatus = smf.getSelectedItemDesc(CONST_STATUS)
   End If

   MyChooseClick = True

BEFORE_EXIT:
   Exit Function
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MyChooseClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Private Sub MskAddress_Change()
On Error GoTo errHandle

'   If mCArray.ItemCount > 0 Then
'      mCArray.Clear
'      mCGridEx.Rebind
'      cmdChoose.enabled = False
'   End If
   If isMskOrgIdChangeEvent Then
      If smf.dtArray.ItemCount > 0 Then
         Call smf.dtArray_Clear
         mCGridEx.Rebind
         isChkAllRowClickEvent = False
         chkAllRow.value = Unchecked
         isChkAllRowClickEvent = True
         cmdChoose.enabled = False
      End If
   End If
BEFORE_EXIT:
   Exit Sub
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskAddress_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskAddress_GotFocus()
On Error GoTo errHandle

   Call SetHighLightMaskEdBox(MskAddress)

BEFORE_EXIT:
   Exit Sub
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskAddress_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtOrgName_Change()
On Error GoTo errHandle

'   If mCArray.ItemCount > 0 Then
'      mCArray.Clear
'      mCGridEx.Rebind
'      cmdChoose.enabled = False
'   End If

   If isTxtOrgNameChangeEvent Then
      If smf.dtArray.ItemCount > 0 Then
         Call smf.dtArray_Clear
         mCGridEx.Rebind
         chkAllRow.value = Unchecked
         cmdChoose.enabled = False
      End If
   End If

BEFORE_EXIT:
   Exit Sub
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtOrgName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtOrgName_GotFocus()
On Error GoTo errHandle

   Call SetHighLightTextBox(txtOrgName)

BEFORE_EXIT:
   Exit Sub
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtOrgName_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SplitOrg_Code(ByVal pData As String, ByRef sOrgCode As String, ByRef sOrgSubCode As String)
On Error GoTo errHandle
   Dim i As Integer

   sOrgCode = Mid$(pData, 1, 3)
   sOrgSubCode = Mid$(pData, 5, 2)

   sOrgCode = Replace(sOrgCode, "_", "0")
   sOrgSubCode = Replace(sOrgSubCode, "_", "0")

BEFORE_EXIT:
   Exit Sub
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SplitOrg_Code")
   Err.Raise gErrhandler.LastErrNo, "SplitOrg_Code", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData() As Boolean
On Error GoTo errHandle
   Dim sFormat As String

   ValidateData = False
   sCode = ""
   sSubCode = ""

   If Trim$(MskAddress.Text) = gConstOrgAddressFormat And Trim$(txtOrgName.Text) = "" Then
      Call GetResMsg(0, GetMsg(Require_Condition), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If MskAddress.enabled Then MskAddress.SetFocus
      GoTo BEFORE_EXIT
   End If

   If MskAddress.Text <> gConstOrgAddressFormat Then
      Call SplitOrg_Code(MskAddress.Text, sCode, sSubCode)
      MskAddress.Text = sCode & "-" & sSubCode
      If Not Validate_MskOrgAddress(MskAddress, True, "รหัสหน่วยงาน") Then
         mLock.UnlockUI
         If MskAddress.enabled Then MskAddress.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If

   ValidateData = True

BEFORE_EXIT:
   Exit Function
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Function SplitOrgCode(strTEMP As String, Optional ByRef strCode As String, Optional ByRef strSubCode As String) As Boolean
On Error GoTo errHandle

   Dim i As Long

   SplitOrgCode = False

   sCode = ""
   sSubCode = ""

   If Len(strTEMP) = 6 Then
      If InStr(strTEMP, "-") > 0 Then
         '###-##
         i = InStr(strTEMP, "-")
         strCode = left$(strTEMP, i - 1)
         strSubCode = Mid$(strTEMP, i + 1)
      Else
         GoTo BEFORE_EXIT
      End If
   ElseIf Len(strTEMP) = 5 Then
         '#####
         i = 3
         strCode = left$(strTEMP, i)
         strSubCode = Mid$(strTEMP, i + 1)
   ElseIf Len(strTEMP) = 3 Then
         strCode = strTEMP
         strSubCode = ""
   Else
         GoTo BEFORE_EXIT
   End If

   SplitOrgCode = True

BEFORE_EXIT:
   Exit Function
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SplitOrgCode")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Public Property Let LockOrg(pBln As Boolean)
   mLockOrg = pBln
End Property

Public Property Let InOrgCode(pStr As String)
   mInOrgCode = pStr
End Property

Public Property Let InOrgName(pStr As String)
   mInOrgName = pStr
End Property

Private Sub toggleRowChk()
On Error GoTo errHandle
   If smf.isRowChecked(grdData.value(CONST_ORG_CODE + 1)) Then
      Call unChkCurrRow
   Else
      Call chkCurrRow
   End If

BEFORE_EXIT:
    Exit Sub
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "toggleRowChk")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub chkCurrRow()
On Error GoTo errHandle
   grdData.value(CONST_CHECKE_BOX + 1) = smf.GRID_CHECKED
   Call addCurrFromTmp
BEFORE_EXIT:
    Exit Sub
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "chkCurrRow")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub unChkCurrRow()
On Error GoTo errHandle
   grdData.value(CONST_CHECKE_BOX + 1) = smf.GRID_UNCHECKED
   Call removeCurrFromTmp
BEFORE_EXIT:
   Exit Sub
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "unChkCurrRow")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub addCurrFromTmp()
On Error GoTo errHandle
   Dim key As String
   key = CStr(grdData.value(CONST_ORG_CODE + 1))
   Call smf.addSelectedRowKey(key)

   If Not globIsClickEvent Then
      Call handleChkAllRow
   End If

BEFORE_EXIT:
    Exit Sub
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "addCurrToTmp")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub removeCurrFromTmp()
On Error GoTo errHandle
   Dim key As String
   key = grdData.value(CONST_ORG_CODE + 1)
   Call smf.removeSelectedRowKey(key)

   If Not globIsClickEvent Then
     Call handleChkAllRow
   End If
BEFORE_EXIT:
   Exit Sub
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "removeCurrFromTmp")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cloneDictionary(ByRef src As Dictionary, ByRef dst As Dictionary)
On Error GoTo errHandle
   Dim v As Variant
   If Not dst Is Nothing Then
      dst.RemoveAll
   Else
      Set dst = New Dictionary
   End If

   For Each v In src.Items
      dst.Add CStr(v), CStr(v)
   Next

BEFORE_EXIT:
   Exit Sub
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cloneDictionary")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub handleChkAllRow()
On Error GoTo errHandle
   Dim eqItemCount As Boolean
   Dim isChecked As Boolean

   eqItemCount = smf.allChecked
   isChecked = (chkAllRow.value = vbChecked)

   globIsClickEvent = False
   If eqItemCount And Not isChecked Then
      chkAllRow.value = checked
   ElseIf Not eqItemCount And isChecked Then
      chkAllRow.value = Unchecked
   End If
   globIsClickEvent = True

BEFORE_EXIT:
    Exit Sub
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "handleChkAllRow")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
