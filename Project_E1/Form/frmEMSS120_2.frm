VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS120_2 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   6825
   ClientLeft      =   105
   ClientTop       =   675
   ClientWidth     =   10710
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6825
   ScaleWidth      =   10710
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame fService_option 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   1670
      Left            =   60
      TabIndex        =   7
      Top             =   0
      Width           =   10515
      Begin VB.CheckBox chkAllRow 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เลือกทั้งหมด"
         Height          =   255
         Left            =   315
         MaskColor       =   &H00FFFFFF&
         TabIndex        =   11
         Top             =   1245
         Width           =   2415
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   375
         Left            =   8655
         TabIndex        =   2
         Top             =   330
         Width           =   1335
      End
      Begin VB.CommandButton cmdClear 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   375
         Left            =   8655
         TabIndex        =   3
         Top             =   735
         Width           =   1335
      End
      Begin EMS.SmartTextBox txtOrgName 
         Height          =   315
         Left            =   1860
         TabIndex        =   1
         Top             =   885
         Width           =   4515
         _ExtentX        =   7964
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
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
      Begin MSMask.MaskEdBox MskOrg_id 
         Height          =   300
         Left            =   1860
         TabIndex        =   0
         Top             =   555
         Width           =   675
         _ExtentX        =   1191
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin VB.Label Labelcondition 
         BackColor       =   &H00FFFFFF&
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
         Left            =   1890
         TabIndex        =   10
         Top             =   195
         Width           =   4500
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "รหัสศูนย์เครื่องจักรกล"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   225
         TabIndex        =   9
         Top             =   570
         Width           =   1545
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ชื่อศูนย์เครื่องจักรกล"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   315
         TabIndex        =   8
         Top             =   885
         Width           =   1455
      End
   End
   Begin VB.CommandButton cmdChoose 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   120
      TabIndex        =   5
      Top             =   6375
      Width           =   1230
   End
   Begin VB.CommandButton cmdEnd 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   9315
      TabIndex        =   6
      Top             =   6375
      Width           =   1230
   End
   Begin GridEX20.GridEX grdData 
      Height          =   4535
      Left            =   75
      TabIndex        =   4
      TabStop         =   0   'False
      Top             =   1715
      Width           =   10470
      _ExtentX        =   18468
      _ExtentY        =   7990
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
      FormatStyle(1)  =   "frmEMSS120_2.frx":0000
      FormatStyle(2)  =   "frmEMSS120_2.frx":015C
      FormatStyle(3)  =   "frmEMSS120_2.frx":020C
      FormatStyle(4)  =   "frmEMSS120_2.frx":02C0
      FormatStyle(5)  =   "frmEMSS120_2.frx":0398
      FormatStyle(6)  =   "frmEMSS120_2.frx":0450
      ImageCount      =   0
      PrinterProperties=   "frmEMSS120_2.frx":0530
   End
End
Attribute VB_Name = "frmEMSS120_2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private smf As clsSMFStore
Private Const MODULE_NAME = "frmEMSS120_2"
Private Const SCREEN_ID = "EMSS120_2"
Private Const TITLE_NAME = "ค้นหาข้อมูลศูนย์เครื่องจักรกลปัจจุบัน"

Private Const CONST_COL_COUNT = 7
Private Const CONST_CHECKED = 0
Private Const CONST_ORG_FULL_CODE = 1
Private Const CONST_ORG_NAME = 2
Private Const CONST_ORG_CENTER = 3
Private Const CONST_ORG_TASK = 4
Private Const CONST_ORG_LEVEL = 5
Private Const CONST_STATUS = 6

Private mORG_ID As Long
Private mORG_CODE As String
Private mORG_SUBCODE As String
Private mORG_NAME As String
Private mORG_CENTER As String
Private mORG_TASK As String
Private mORG_LEVEL As String
Private mSTATUS As String
Private mLet_Status As String
Private m_Cancel As Boolean
Private mavarData() As Variant
Private mRowCount As Long

Private mLet_ServiceType As String
Private mLet_AmphurLevel As String

Private mCGridEX As CGridEX
Private mRealDictionary As Dictionary

Private sCode As String
Private sSubCode As String

Private isTxtOrgNameChangeEvent As Boolean
Private isMskOrgIdChangeEvent As Boolean
Private isChkAllRowClickEvent As Boolean
Private isLoadDefaultData As Boolean

Public Property Get SelectCancel() As Boolean
   SelectCancel = m_Cancel
End Property
Public Property Let gService_Type(pData As String)
   mLet_ServiceType = pData
End Property
Public Property Let gStatus(pData As String)
   mLet_Status = pData
End Property
Public Property Let gAmphur_Level(pData As String)
   mLet_AmphurLevel = pData
End Property
'Public Property Get gORG_ID() As Long
'   gORG_ID = mORG_ID
'End Property
'
'Public Property Get gORG_CODE() As String
'   gORG_CODE = mORG_CODE
'End Property
'
'Public Property Get gORG_SUBCODE() As String
'   gORG_SUBCODE = mORG_SUBCODE
'End Property
Public Property Get gORG_NAME() As String
   gORG_NAME = mORG_NAME
End Property

Public Property Get gORG_CENTER() As String
   gORG_CENTER = mORG_CENTER
End Property

Public Property Get gORG_TASK() As String
   gORG_TASK = mORG_TASK
End Property
Public Property Get gORG_LEVEL() As Long
   gORG_LEVEL = mORG_LEVEL
End Property

Public Property Get gStatus() As String
   gStatus = mSTATUS
End Property
Public Property Get selectedOrgCodeArray() As String()
   selectedOrgCodeArray = smf.selectedRowKeysArray
End Property

Public Property Get selectedOrgCode() As Dictionary
   Set selectedOrgCode = smf.getSelectedRowKeys
End Property

Public Property Let selectedOrgCode(dict As Dictionary)
   If Not dict Is Nothing Then
      Set mRealDictionary = dict
   Else
      Set mRealDictionary = New Dictionary
   End If
BEFORE_EXIT:
   Exit Property
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropLet_selectedOrgCode")
   Err.Raise gErrhandler.LastErrNo, "PropLet_selectedOrgCode", gErrhandler.LastErrMsg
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

   If grdData.RowCount > 0 Then
      cmdChoose.enabled = smf.selectedRowCount
   End If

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

Private Sub cmdClear_Click()
On Error GoTo errHandle
   Call ClearField
'   Call InitGrid
BEFORE_EXIT:
   Exit Sub
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdClear_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdChoose_Click()
On Error GoTo errHandle
   Set mRealDictionary = smf.getSelectedRowKeys
   mORG_NAME = smf.getSelectedItemDesc(2)

   m_Cancel = False
   Unload Me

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
   If Not mLock.LockUI Then
      Exit Sub
   End If

   m_Cancel = True
   Unload Me

BEFORE_EXIT:
   Exit Sub
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdClose_Click")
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

   Screen.MousePointer = vbHourglass

   If Not ValidateData Then
      'Call ClearField
      'mCArray.Clear
      Call smf.dtArray_Clear
      'mCGridEX.Rebind
      If MskOrg_id.enabled Then
         mLock.UnlockUI
         MskOrg_id.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

   Call smf.clearSelectedRowKeys

   If Not performSearch Then
     ' Call ClearField
      'mCArray.Clear
      Call smf.dtArray_Clear
      mCGridEX.Rebind
      cmdChoose.enabled = False
      MskOrg_id.SetFocus
      GoTo BEFORE_EXIT
   End If
BEFORE_EXIT:
   Screen.MousePointer = vbDefault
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
   Set smf = New clsSMFStore
   Call mLock.init(Me)
'   If Not mLock.LockUI Then
'      Exit Sub
'   End If
'   Call InitForm_Style(Me, True, True, True)

   Call InitForm_Style(Me, True, True)

   isLoadDefaultData = False
   If mRealDictionary.count > 1 Then isLoadDefaultData = True

   If isLoadDefaultData Then
      Call smf.setSelectedRowKeys(mRealDictionary)
   Else
      Call smf.clearSelectedRowKeys
      Set mRealDictionary = New Dictionary
      cmdChoose.enabled = False
   End If

   Call initGrid
   isTxtOrgNameChangeEvent = True
   isMskOrgIdChangeEvent = True
   isChkAllRowClickEvent = True
   Me.Caption = TITLE_NAME & Space(1) & "[" & SCREEN_ID & "]"
   MskOrg_id.Mask = gConstOrg
   If mLet_ServiceType = "E" Then
      Labelcondition.Caption = "ภายนอกกรมทางหลวง"
   ElseIf mLet_ServiceType = "D" Then
      Labelcondition.Caption = "ภายในกรมทางหลวงทั้งหมด"
   ElseIf mLet_ServiceType = "R" Then
      Labelcondition.Caption = "สำนักและหน่วยงานในสังกัด"
   ElseIf mLet_ServiceType = "P" Then
      Labelcondition.Caption = "แขวงและหน่วยงานในสังกัด"
   End If

   m_Cancel = True
   Screen.MousePointer = vbDefault

   If isLoadDefaultData Then
      txtOrgName.Text = "*"
      Call performSearch
      isTxtOrgNameChangeEvent = False
      cmdChoose.enabled = True
   End If

   txtOrgName.Text = ""
   isTxtOrgNameChangeEvent = True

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

Private Sub cmdExit_Click()
  Unload Me
End Sub

Private Sub ClearField()
On Error GoTo errHandle
   Dim obj As control

   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.Text = ""
      End If
      If TypeOf obj Is MaskEdBox Then
         obj.Text = gConstOrgFormat
      End If
   Next
   sCode = ""
   sSubCode = ""
   mLock.UnlockUI
   'Call SetHighLightMaskEdBox(MskOrg_id)
   cmdChoose.enabled = False
   MskOrg_id.SetFocus
   Call smf.clearSelectedRowKeys

Exit Sub
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub initGrid()
On Error GoTo errHandle
   Dim colNew As JSColumn
   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long
   Set mCGridEX = New CGridEX
   'Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexCheckBox, jgexEditCheckBox, "", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสศูนย์เครื่องจักรกล", 5, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อศูนย์เครื่องจักรกล", 8, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยงานส่วนกลาง", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทงาน", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ระดับหน่วยงาน", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 2, jgexAlignCenter)
   m_TotalWidth = 30

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 460)

   'Call mCArray.init(9)
   Call smf.dtArray_Init(CONST_COL_COUNT)
   'Call mCGridEX.InitObject(grdData, mCArray, , False)
   Call mCGridEX.InitObject(grdData, smf.dtArray, , False)
   Call mCGridEX.Rebind

   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True
   grdData.AllowEdit = True

   'mCArray.Clear
   Call smf.dtArray_Clear
   mCGridEX.DataClear

BEFORE_EXIT:
   Exit Sub
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function performSearch() As Boolean
On Error GoTo errHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim sData As String

   Dim sSERVICE_OPTION As String
   Dim sAmphur_level As String
   Dim sOrg_code As String
   Dim sOrg_subcode As String
   Dim sOrg_name As String
   Dim sOrg_name_like As String
   Dim sStatus As String
   Dim sOrder_by As String
   Dim sHaveLike As String
   Dim sOrg_center As String
   Dim sOrg_level As String
   Dim sOrg_task As String

   Dim RowCount As Long
   Dim pData() As String
   Dim i As Long

   Dim org_code As String
   Dim org_subcode As String
   Dim org_full_code As String
   Dim org_name As String
   Dim org_center As String
   Dim org_task As String
   Dim org_level As String
   Dim status As String

   performSearch = False
   sOrg_code = Trim$(sCode)
   sOrg_subcode = Trim$(sSubCode)
   sOrg_name = Trim$(txtOrgName.Text)

   sSERVICE_OPTION = mLet_ServiceType
   sAmphur_level = mLet_AmphurLevel
   sOrg_name_like = "N"

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then Call MsgBox("SASD Clear Fail", vbExclamation, "Error"): GoTo BEFORE_EXIT

   '###########################Organization Code Criteria#################################
   If sOrg_code <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE", sOrg_code) Then GoTo BEFORE_EXIT
         If sOrg_subcode <> "" Then
            If Not SASDAddVar(gSaSc, pSASD, "ORG_SUBCODE", sOrg_subcode) Then GoTo BEFORE_EXIT
      End If
   End If

   '############################### Organization Name Criteria ##############################
   If sOrg_name <> "" Then
      Call ReplaceStarWithPercent(sOrg_name, sOrg_name_like)
      If Not SASDAddVar(gSaSc, pSASD, "ORG_NAME", sOrg_name) Then GoTo BEFORE_EXIT
   End If

   If mLet_Status <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "STATUS", mLet_Status) Then GoTo BEFORE_EXIT
   End If

   If Not SASDAddVar(gSaSc, pSASD, "ORG_NAME_LIKE", sOrg_name_like) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", sSERVICE_OPTION) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "AMPHUR_LEVEL", sAmphur_level) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "E1_SrhOrg", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   'mCArray.Clear
   Call smf.dtArray_Clear
   sData = gSaSc.SASDGetValue(rcode, "ROWS")
   RowCount = val(sData)

   ReDim pData(CONST_COL_COUNT - 1) As String
   For i = 0 To RowCount - 1
      org_code = SASDGetValue_Array(gSaSc, rcode, "ORG_CODE", i)
      org_subcode = SASDGetValue_Array(gSaSc, rcode, "ORG_SUBCODE", i)
      org_full_code = org_code & "-" & org_subcode
      org_name = SASDGetValue_Array(gSaSc, rcode, "ORG_NAME", i)
      org_center = Get_Mod_Name("ORG_CENTER", SASDGetValue_Array(gSaSc, rcode, "ORG_CENTER", i))
      org_task = Get_Mod_Name("ORG_TASK", SASDGetValue_Array(gSaSc, rcode, "ORG_TASK", i))
      org_level = Get_Mod_Name("ORG_LEVEL", SASDGetValue_Array(gSaSc, rcode, "ORG_LEVEL", i))
      status = Get_Mod_Name("STATUS", SASDGetValue_Array(gSaSc, rcode, "STATUS", i))

      pData(CONST_CHECKED) = smf.GRID_UNCHECKED
      pData(CONST_ORG_FULL_CODE) = org_full_code
      pData(CONST_ORG_NAME) = org_name
      pData(CONST_ORG_CENTER) = org_center
      pData(CONST_ORG_TASK) = org_task
      pData(CONST_ORG_LEVEL) = org_level
      pData(CONST_STATUS) = status

      If smf.isRowChecked(pData(CONST_ORG_FULL_CODE)) Then
         pData(CONST_CHECKED) = smf.GRID_CHECKED
      End If

      'mCArray.Add pData
      Call smf.newRow(pData)
   Next i

   mCGridEX.Rebind

   If Not SASDFree(gSaSc, pSASD) Then
      GoTo BEFORE_EXIT
   End If

   Call smf.updateKeys

   If smf.allChecked Then
      chkAllRow.value = checked
   End If

   performSearch = True

BEFORE_EXIT:
   Exit Function
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "performSearch")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo errHandle
   'Set mCArray = Nothing
   Call smf.dtArray_Clear
   Set mCGridEX = Nothing
   Set mLock = Nothing
   Set frmEMSS120_2 = Nothing
BEFORE_EXIT:
   Exit Sub
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_Click()
On Error GoTo errHandle
   Dim clickedCol As Long
   Dim clickedRowChecked As Boolean

   clickedCol = grdData.COL
   clickedRowChecked = grdData.value(1) = smf.GRID_CHECKED

   isChkAllRowClickEvent = False
   If clickedCol <> 1 Then
      'Call toggleRowChk
   Else
      If clickedRowChecked Then
         Call addCurrCodeToTmp
      Else
         Call removeCurrCodeFromTmp
      End If
   End If
   isChkAllRowClickEvent = True

   If grdData.RowCount > 0 Then
      cmdChoose.enabled = smf.selectedRowCount
   End If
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

'Private Sub grdData_DblClick()
'On Error GoTo ErrHandle
'
'   Call MyChooseClick
'
'
'BEFORE_EXIT:
'   Exit Sub
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "grdData_DblClick")
'   MsgBox gErrhandler.LastErrMsg
'   If Not gErrhandler.WriteErrorStackTrace() Then
'      MsgBox gErrhandler.ErrorStack
'   End If
'End Sub

Private Sub grdData_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo errHandle
   If KeyCode = vbKeyReturn Then
      Set mRealDictionary = smf.getSelectedRowKeys
      mORG_NAME = smf.getSelectedItemDesc(2)
      m_Cancel = False

      Unload Me
   End If
BEFORE_EXIT:
   Exit Sub
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function ValidateData() As Boolean
On Error GoTo errHandle
Dim sFormat As String
   ValidateData = False
   If MskOrg_id.Text = gConstOrgFormat And Trim$(txtOrgName.Text) = "" Then
      Call GetResMsg(0, GetMsg(Require_Condition), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      MskOrg_id.SetFocus
      GoTo BEFORE_EXIT
   End If

   sCode = ""
   sSubCode = ""
   
   If Trim$(MskOrg_id.Text) <> gConstOrgFormat Then
      If Not Validate_Org(MskOrg_id, , Label1.Caption) Then
         Call SetHighLightMaskEdBox(MskOrg_id)
         mLock.UnlockUI
         MskOrg_id.SetFocus
         GoTo BEFORE_EXIT
      End If
      If Not SplitOrgCode(Trim$(MskOrg_id.Text), sCode, sSubCode) Then
         Call GetResMsg(0, GetMsg(Require_Condition), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         MskOrg_id.SetFocus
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

Private Sub MskOrg_id_Change()
On Error GoTo errHandle
   If isMskOrgIdChangeEvent Then
       'If mCArray.ItemCount > 0 Then
      If smf.dtArray.ItemCount > 0 Then
         'mCArray.Clear
         smf.dtArray_Clear
         mCGridEX.Rebind
         isChkAllRowClickEvent = False
         chkAllRow.value = Unchecked
         isChkAllRowClickEvent = True
         cmdChoose.enabled = False
      End If
   End If

BEFORE_EXIT:
   Exit Sub
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskOrg_id_Change")
   Err.Raise gErrhandler.LastErrNo, "MskOrg_id_Change", gErrhandler.LastErrMsg
End Sub

Private Sub MskOrg_id_GotFocus()
On Error GoTo errHandle
   'Call SetHighLightMaskEdBox(MskOrg_id)
BEFORE_EXIT:
   Exit Sub
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskOrg_id_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "MskOrg_id_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub txtOrgName_Change()
On Error GoTo errHandle
   If isTxtOrgNameChangeEvent Then
      'mCArray.Clear
      Call smf.dtArray_Clear
      mCGridEX.Rebind
      isChkAllRowClickEvent = False
      chkAllRow.value = Unchecked
      isChkAllRowClickEvent = True
      cmdChoose.enabled = False
   End If
BEFORE_EXIT:
   Exit Sub
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtOrgName_Change")
   Err.Raise gErrhandler.LastErrNo, "txtOrgName_Change", gErrhandler.LastErrMsg
End Sub

Private Sub txtOrgName_GotFocus()
On Error GoTo errHandle
      Call SetHighLightTextBox(txtOrgName)
BEFORE_EXIT:
   Exit Sub
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtOrgName_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "txtOrgName_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Function SplitOrgCode(strTEMP As String, Optional ByRef strCode As String, Optional ByRef strSubCode As String) As Boolean
On Error GoTo errHandle
   Dim i As Long

   SplitOrgCode = False

   sCode = ""
   sSubCode = ""

   '###-##
   i = InStr(strTEMP, "-")
   strCode = left$(strTEMP, i - 1)
   strSubCode = Mid$(strTEMP, i + 1)

   If Not IsNumeric(strCode) Then
      strCode = ""
   End If

   If Not IsNumeric(strSubCode) Then
      strSubCode = ""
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

Private Function Validate_Org(ByVal MskEd As MaskEdBox, Optional isRequire As Boolean = True, Optional ByVal pCaption1 = "", Optional ByVal pCaption2 = "") As Boolean
On Error GoTo errHandle
   Dim sFormat As String
   Dim sData As String
   Dim intLenght As Integer
   Dim ASplit() As String
   Dim i As Long
   Validate_Org = False

   sFormat = gConstOrgFormat
   intLenght = 5

   If Not isRequire Then
      If MskEd.Text = sFormat Then Validate_Org = True: GoTo BEFORE_EXIT
   Else
      If MskEd.Text = sFormat Then
         Call GetResMsg(0, GetMsg(Missing_Data, pCaption1), , vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
      End If

      sData = ""
      sData = Replace(MskEd.Text, "_", "")
      ASplit = Split(sData, "-")
      If UBound(ASplit) > -1 Then
         If Len(ASplit(0)) = 0 Then
            Call GetResMsg(0, GetMsg(Missing_Data, pCaption1 & " 3 หลักแรก"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            GoTo BEFORE_EXIT
         End If
         If Len(ASplit(0)) <> 3 Then
            Call GetResMsg(0, GetMsg(Missing_Data, pCaption1 & "3 หลักแรก ให้ครบ 3 หลัก"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            GoTo BEFORE_EXIT
         End If
         If Len(ASplit(0)) = 3 And Len(ASplit(1)) = 1 Then
            Call GetResMsg(0, GetMsg(Invalid_Data, pCaption1, pCaption2), , vbExclamation, MSG_TITLE_EXCLAMATION)
            GoTo BEFORE_EXIT
         End If
         If right$(MskEd.Text, 2) = "__" Then MskEd.Text = Mid$(MskEd.Text, 1, 3) & "-00"
      End If
   End If

   Validate_Org = True

BEFORE_EXIT:
   Exit Function
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Org")
   Err.Raise gErrhandler.LastErrNo, "Validate_Org", gErrhandler.LastErrMsg
End Function

Private Sub toggleRowChk()
On Error GoTo errHandle
   If smf.isRowChecked(grdData.value(2)) Then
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

Private Sub addCurrCodeToTmp()
On Error GoTo errHandle
   Dim key As String
   key = CStr(grdData.value(2))
   Call smf.addSelectedRowKey(key)
   If Not isChkAllRowClickEvent Then
      Call handleChkAllRow
   End If

BEFORE_EXIT:
   Exit Sub
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "addCurrCodeToTmp")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub removeCurrCodeFromTmp()
On Error GoTo errHandle
Dim key As String
   key = grdData.value(2)
   Call smf.removeSelectedRowKey(key)

   If Not isChkAllRowClickEvent Then
      Call handleChkAllRow
   End If

BEFORE_EXIT:
   Exit Sub
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "removeCurrCodeFromTmp")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub chkCurrRow()
On Error GoTo errHandle
   grdData.value(1) = smf.GRID_CHECKED
   Call addCurrCodeToTmp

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
   grdData.value(1) = smf.GRID_UNCHECKED
   Call removeCurrCodeFromTmp
BEFORE_EXIT:
   Exit Sub
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "unChkCurrRow")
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

   isChkAllRowClickEvent = False
   If eqItemCount And Not isChecked Then
      chkAllRow.value = checked
   ElseIf Not eqItemCount And isChecked Then
      chkAllRow.value = Unchecked
   End If
   isChkAllRowClickEvent = True

BEFORE_EXIT:
   Exit Sub
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "handleChkAllRow")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

