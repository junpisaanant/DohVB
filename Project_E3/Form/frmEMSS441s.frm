VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS441s 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ค้นหารายงานความก้าวหน้าของการซ่อมฯ"
   ClientHeight    =   4935
   ClientLeft      =   1185
   ClientTop       =   2385
   ClientWidth     =   8310
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4935
   ScaleWidth      =   8310
   Begin VB.CommandButton cmdClose 
      Caption         =   "ปิด"
      Height          =   300
      Left            =   7140
      TabIndex        =   11
      Top             =   4560
      Width           =   1100
   End
   Begin VB.CommandButton cmdSelect 
      Caption         =   "เลือก"
      Height          =   300
      Left            =   120
      TabIndex        =   10
      Top             =   4560
      Width           =   1100
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "ค้นหา"
      Height          =   975
      Left            =   120
      TabIndex        =   12
      Top             =   120
      Width           =   8055
      Begin VB.CommandButton cmdMachineID 
         Caption         =   "..."
         Height          =   300
         Left            =   2640
         TabIndex        =   1
         Top             =   240
         Width           =   300
      End
      Begin VB.CommandButton cmdDate_to 
         Height          =   300
         Left            =   5190
         Style           =   1  'Graphical
         TabIndex        =   6
         Top             =   600
         Width           =   300
      End
      Begin VB.CommandButton cmdDate_from 
         Height          =   300
         Left            =   3120
         Style           =   1  'Graphical
         TabIndex        =   4
         Top             =   600
         Width           =   300
      End
      Begin VB.CommandButton cmdClear 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   300
         Left            =   6240
         TabIndex        =   8
         Top             =   600
         Width           =   1245
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   300
         Left            =   6240
         TabIndex        =   7
         Top             =   240
         Width           =   1245
      End
      Begin MSMask.MaskEdBox mskDate_from 
         Height          =   300
         Left            =   1800
         TabIndex        =   3
         Top             =   600
         Width           =   1275
         _ExtentX        =   2249
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDate_to 
         Height          =   300
         Left            =   3870
         TabIndex        =   5
         Top             =   600
         Width           =   1275
         _ExtentX        =   2249
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtOrg_name 
         Height          =   315
         Left            =   3000
         TabIndex        =   2
         Top             =   240
         Width           =   2505
         _ExtentX        =   4419
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   0
         Enabled         =   0   'False
         MaxValue        =   0
         MaxLength       =   0
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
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
      Begin MSMask.MaskEdBox mskOrgCode 
         Height          =   315
         Left            =   1800
         TabIndex        =   0
         Top             =   240
         Width           =   795
         _ExtentX        =   1402
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin VB.Label lblMachineID 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ศูนย์เครื่องจักรกล"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   495
         TabIndex        =   15
         Top             =   240
         Width           =   1260
      End
      Begin VB.Label lblDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         Height          =   195
         Index           =   1
         Left            =   3555
         TabIndex        =   14
         Top             =   600
         Width           =   180
      End
      Begin VB.Label lblDate 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่ พ.6-03"
         Height          =   255
         Index           =   0
         Left            =   420
         TabIndex        =   13
         Top             =   600
         Width           =   1335
      End
   End
   Begin GridEX20.GridEX grdData 
      Height          =   3315
      Left            =   120
      TabIndex        =   9
      Top             =   1140
      Width           =   8085
      _ExtentX        =   14261
      _ExtentY        =   5847
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      MethodHoldFields=   -1  'True
      AllowColumnDrag =   0   'False
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   3
      Column(1)       =   "frmEMSS441s.frx":0000
      Column(2)       =   "frmEMSS441s.frx":0144
      Column(3)       =   "frmEMSS441s.frx":026C
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS441s.frx":0394
      FormatStyle(2)  =   "frmEMSS441s.frx":04F0
      FormatStyle(3)  =   "frmEMSS441s.frx":05A0
      FormatStyle(4)  =   "frmEMSS441s.frx":0654
      FormatStyle(5)  =   "frmEMSS441s.frx":072C
      FormatStyle(6)  =   "frmEMSS441s.frx":07E4
      ImageCount      =   0
      PrinterProperties=   "frmEMSS441s.frx":08C4
   End
End
Attribute VB_Name = "frmEMSS441s"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME = "frmEMSS441s"
Private mLock As New clsLockUI
Private Const TITLE_NAME = "ค้นหารายงานความก้าวหน้าของการซ่อมฯ"
Private Const SCREEN_ID = "EMSS441s"

Private Const CONST_COL_COUNT = 9
Private Const CONST_ORG_CODE_SCODE = 0
Private Const CONST_ORG_NAME = 1
Private Const CONST_REPORT_DATE = 2
Private Const CONST_PROG_REPORT_ID = 3
Private Const CONST_ORG_ID = 4
Private Const CONST_CREATE_USER = 5
Private Const CONST_CREATE_DATETIME = 6
Private Const CONST_UPDATE_USER = 7
Private Const CONST_UPDATE_DATETIME = 8

Private mCArray As CgrdArray
Private mCGridEx As CGridEX

Private mSelect As Boolean
Private mOrg_ID As String
Private mPROG_REPORT_ID As String
Private mREPORT_DATE As String

Public Property Get Event_Select() As Boolean
On Error GoTo ErrHandle

   Event_Select = mSelect

BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_Event_Select")
   err.Raise gErrhandler.LastErrNo, "PropGet_Event_Select", gErrhandler.LastErrMsg
End Property

Public Property Get PROG_REPORT_ID() As String
On Error GoTo ErrHandle

   PROG_REPORT_ID = mPROG_REPORT_ID
   
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_PROG_REPORT_ID")
   err.Raise gErrhandler.LastErrNo, "PropGet_PROG_REPORT_ID", gErrhandler.LastErrMsg
End Property

Public Property Get REPORT_DATE() As String
On Error GoTo ErrHandle

   REPORT_DATE = mREPORT_DATE
   
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_REPORT_DATE")
   err.Raise gErrhandler.LastErrNo, "PropGet_REPORT_DATE", gErrhandler.LastErrMsg
End Property

Private Sub cmdClear_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClearField
   Call ClearGrid
   cmdSelect.enabled = False

   Me.enabled = True
   If mskOrgCode.enabled And mskOrgCode.Visible Then
      mskOrgCode.SetFocus
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdClear_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ClearGrid()
On Error GoTo ErrHandle

   If mCArray Is Nothing Then
      GoTo BEFORE_EXIT
   End If
   If mCGridEx Is Nothing Then
      GoTo BEFORE_EXIT
   End If
   If mCArray.ItemCount = 0 Then
      GoTo BEFORE_EXIT
   End If

   mCArray.Clear
   mCGridEx.Rebind
   cmdSelect.enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Sub

Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control
            
   mskOrgCode.Text = gConstOrgFormat
   txtOrg_name.Text = ""
   mskDate_from.Text = gConstMskDate
   mskDate_to.Text = gConstMskDate

Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub cmdClose_Click()
On Error GoTo ErrHandle

   mSelect = False
   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdClose_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDate_from_Click()
On Error GoTo ErrHandle

   Call ClickCalendar(mskDate_from)
   With mskDate_from
      If .enabled And .Visible Then
         .SetFocus
      End If
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDate_from_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDate_to_Click()
On Error GoTo ErrHandle

   Call ClickCalendar(mskDate_to)
   With mskDate_to
      If .enabled And .Visible Then
         .SetFocus
      End If
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDate_to_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdMachineID_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim strOrgCode As String
   Dim Frm As frmEMSS815
   Set Frm = New frmEMSS815

   Frm.gAMPHUR_LEVEL = "N" 'ไม่แสดงหมวด
   Frm.gService_Type = gOrgLevel.Region
   Frm.gSCREEN_ID = "frmEMSS815"
   Frm.gTITLE_NAME = "ค้นหาหน่วยงาน"
   Frm.show vbModal
   If Not Frm.SelectCancel Then
      mOrg_ID = Frm.gOrg_ID
      mskOrgCode.Text = Frm.gOrg_Code & "-" & Frm.gORG_SUBCODE
      txtOrg_name.Text = Frm.gOrg_Name
   End If
   Unload Frm

   mLock.UnlockUI
   If mskOrgCode.enabled Then mskOrgCode.SetFocus

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdMachineID_Click")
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
   
   If Not ValidateData Then
      mCArray.Clear
      mCGridEx.Rebind
      GoTo BEFORE_EXIT:
   End If

   If Not MySearchClick Then
      cmdSelect.enabled = False
      mCArray.Clear
      mCGridEx.Rebind
      mskOrgCode.SetFocus
   Else
      If grdData.ItemCount > 0 Then
         cmdSelect.enabled = True
      Else
         cmdSelect.enabled = False
      End If
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSearch_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
Dim temp_code As String
Dim temp_sub As String

   ValidateData = False
   
   If Trim$(mskOrgCode.Text) = gConstOrgAddressFormat Then
      MsgBox GetMsg(Missing_Data, "หน่วยงาน"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.enabled = True
      If mskOrgCode.enabled Then
         mskOrgCode.SetFocus
      End If
      GoTo BEFORE_EXIT:
   Else
      temp_code = Left$(mskOrgCode.Text, 3)
      temp_sub = Right$(mskOrgCode.Text, 2)
      If Len(Trim$(Replace$(temp_sub, "_", ""))) = 0 Then
         temp_sub = "00"
      End If
      mskOrgCode.Text = temp_code & "-" & temp_sub
      If Not GetOrgID(temp_code, temp_sub) Then
         GoTo BEFORE_EXIT
      End If
      ValidateData = True
   End If
   
   If mskDate_from.Text = gConstMskDate And mskDate_to.Text <> gConstMskDate Then
      ValidateData = False
      MsgBox GetMsg(Missing_Data, "วันที่เริ่มงาน"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.enabled = True
      If mskDate_from.enabled And mskDate_from.Visible Then
         mskDate_from.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(mskDate_from.Text) <> gConstMskDate Then
      If Not Validate_Date(mskDate_from.Text, True, , "วันที่เริ่มงาน", , False) Then
         ValidateData = False
         Me.enabled = True
         If mskDate_from.enabled And mskDate_from.Visible Then
            mskDate_from.SetFocus
         End If
         GoTo BEFORE_EXIT
      Else
         ValidateData = True
      End If
   End If
   
   If Trim$(mskDate_to.Text) <> gConstMskDate Then
      If Not Validate_Date(mskDate_to.Text, True, , "ถึงวันที่", , False) Then
         ValidateData = False
         Me.enabled = True
         If mskDate_to.enabled And mskDate_to.Visible Then
            mskDate_to.SetFocus
         End If
         GoTo BEFORE_EXIT
      Else
         ValidateData = True
      End If
   End If
   
   If ValidateData = False Then
      Call GetResMsg(0, GetMsg(Require_Condition), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      mskOrgCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub cmdSelect_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If mCArray.ItemCount > 0 Then
      If Not FillData Then GoTo BEFORE_EXIT
      mSelect = True
      Me.Hide
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSelect_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function FillData() As Boolean
On Error GoTo ErrHandle

   FillData = False

   mPROG_REPORT_ID = mCArray.Data(grdData.RowIndex(grdData.row), CONST_PROG_REPORT_ID)
   mREPORT_DATE = mCArray.Data(grdData.RowIndex(grdData.row), CONST_REPORT_DATE)

   FillData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillData")
   err.Raise gErrhandler.LastErrNo, "FillData", gErrhandler.LastErrMsg
End Function

Private Sub Form_Activate()
On Error GoTo ErrHandle

'   frmMain.cStatusBar1.FormNo = MODULE_NAME
   frmMain.lblScreenName.Caption = TITLE_NAME
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Activate")
   err.Raise gErrhandler.LastErrNo, "Form_Activate", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call InitForm_Style(Me, True, True, True)
   Call CenterForm(Me)
   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray
   Call InitGrid
   mSelect = False
   
   mskOrgCode.Mask = gConstOrgAddressMask
   mskOrgCode.Text = gUser.Org_Code & "-" & gUser.Org_SubCode
   txtOrg_name.Text = gUser.ORG_NAME
   Me.Caption = TITLE_NAME & space(1) & "[" & SCREEN_ID & "]"
   
   cmdDate_from.Picture = LoadResPicture("CALENDAR", 0)
   cmdDate_to.Picture = LoadResPicture("CALENDAR", 0)
   cmdSelect.enabled = False
   Screen.MousePointer = vbDefault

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

Private Sub InitGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

   Call Grid_Init_Default(grdData, False, True, True)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ศูนย์เครื่องจักรกล", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อศูนย์เครื่องจักรกล", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ พ.6-03", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignRight, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignRight, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignRight, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignRight, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignRight, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignRight, , , False)

   m_TotalWidth = 6

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 480)

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   Call mCArray.init(CONST_COL_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)

   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = False
   grdData.ColumnAutoResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Function GetOrgID(code As String, codeSub As String) As Boolean
On Error GoTo ErrHandle
Dim lngSin As Long
Dim lngSout As Long
Dim strServiceName As String

   GetOrgID = False
   
   strServiceName = "E1_GetOrg"

   lngSin = gSASc.SASDAlloc

   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDAddVar(gSASc, lngSin, "ORG_INT_TYPE", gOrgIntType.Internal) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "ORG_CODE", code) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "ORG_SUBCODE", codeSub) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "STATUS", "Y") Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_Get(gSASc, lngSout, , , , "หน่วยงาน") Then
      GoTo BEFORE_EXIT
   End If

   mOrg_ID = gSASc.SASDGetValue(lngSout, "ORG_ID")
   txtOrg_name.Text = gSASc.SASDGetValue(lngSout, "ORG_NAME")
   
   GetOrgID = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetOrgID")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Private Function MySearchClick() As Boolean
On Error GoTo ErrHandle
   
   Dim i As Long
   Dim lngRecordCount As Long
   Dim lngRow As Long
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   Dim pData() As String
   Dim strLike As String

   MySearchClick = False
   
   strServiceName = "E4_SrhProgReport"
   
   mCArray.Clear
   mCGridEx.Rebind
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   If mskOrgCode.Text <> gConstOrgFormat Then
      If Not SASDAddVar(gSASc, lngSin, "ORG_ID", mOrg_ID) Then
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then
      GoTo BEFORE_EXIT
   End If

   If Trim$(mskDate_from.Text) <> gConstMskDate Then
      If Not SASDAddVar(gSASc, lngSin, "START_REPORT_DATE", DateDMY2YMD(Trim$(mskDate_from.Text))) Then
         GoTo BEFORE_EXIT
      End If
   End If

   If Trim$(mskDate_to.Text) <> gConstMskDate Then
      If Not SASDAddVar(gSASc, lngSin, "END_REPORT_DATE", DateDMY2YMD(Trim$(mskDate_to.Text))) Then
         GoTo BEFORE_EXIT
      End If
   End If

   If Not CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_List(gSASc, lngSout, lngRetCode, strRetMsg, True) Then
      GoTo BEFORE_EXIT
   End If

   lngRecordCount = val(gSASc.SASDGetValue(lngSout, "ROW_COUNT"))
   If lngRecordCount <= 0 Then
      GoTo BEFORE_EXIT:
   End If
   
   ReDim pData(CONST_COL_COUNT - 1) As String

   For i = 1 To lngRecordCount

      lngRow = i - 1

      pData(CONST_ORG_CODE_SCODE) = FormatMask(SASDGetValue_Array(gSASc, lngSout, "ORG_CODE_SCODE", lngRow), gConstOrg)
      pData(CONST_ORG_NAME) = SASDGetValue_Array(gSASc, lngSout, "ORG_NAME", lngRow)
      pData(CONST_REPORT_DATE) = UserDateToThai(SASDGetValue_Array(gSASc, lngSout, "REPORT_DATE", lngRow))
      pData(CONST_PROG_REPORT_ID) = SASDGetValue_Array(gSASc, lngSout, "PROG_REPORT_ID", lngRow)
      pData(CONST_ORG_ID) = SASDGetValue_Array(gSASc, lngSout, "ORG_ID", lngRow)
      pData(CONST_CREATE_USER) = SASDGetValue_Array(gSASc, lngSout, "CREATE_USER", lngRow)
      pData(CONST_CREATE_DATETIME) = UserDateToThai(SASDGetValue_Array(gSASc, lngSout, "CREATE_DATETIME", lngRow))
      pData(CONST_UPDATE_USER) = SASDGetValue_Array(gSASc, lngSout, "UPDATE_USER", lngRow)
      pData(CONST_UPDATE_DATETIME) = UserDateToThai(SASDGetValue_Array(gSASc, lngSout, "UPDATE_DATETIME", lngRow))
      If Not mCArray.Add(pData) Then
         GoTo BEFORE_EXIT
      End If

   Next i

   mCGridEx.Rebind

   MySearchClick = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "MySearchClick")
   err.Raise gErrhandler.LastErrNo, "MySearchClick", gErrhandler.LastErrMsg
End Function

Private Sub grdData_DblClick()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If mCArray.ItemCount > 0 Then
      If Not FillData Then GoTo BEFORE_EXIT
      mSelect = True
      Me.Hide
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdData_DblClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyCode <> 13 Then
      GoTo BEFORE_EXIT
   End If
   If mCArray.ItemCount > 0 Then
      If Not FillData Then GoTo BEFORE_EXIT
      mSelect = True
      Me.Hide
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdData_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_from_Change()
On Error GoTo ErrHandle

   Call ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_from_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_from_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskDate_from)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_from_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_to_Change()
On Error GoTo ErrHandle

   Call ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_to_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_to_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskDate_to)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_to_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode_Change()
On Error GoTo ErrHandle

      Call ClearGrid
      txtOrg_name.Text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode_GotFocus()
On Error GoTo ErrHandle

 Call SetHighLightMaskEdBox(mskOrgCode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Dim temp_code As String
Dim temp_sub As String

   If KeyCode = vbKeyReturn Then
      temp_code = Left$(mskOrgCode.Text, 3)
      temp_sub = Right$(mskOrgCode.Text, 2)

      If Len(Trim$(Replace$(temp_sub, "_", ""))) = 0 Then
         temp_sub = "00"
      End If
      
      mskOrgCode.Text = temp_code & "-" & temp_sub
      If Not GetOrgID(temp_code, temp_sub) Then
         GoTo BEFORE_EXIT
      End If
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
