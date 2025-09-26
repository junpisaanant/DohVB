VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMask32.ocx"
Begin VB.Form frmEMSS478 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   6510
   ClientLeft      =   105
   ClientTop       =   675
   ClientWidth     =   10500
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6510
   ScaleWidth      =   10500
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   1155
      Left            =   45
      TabIndex        =   9
      Top             =   0
      Width           =   10335
      Begin VB.CommandButton cmdOrg_id 
         Caption         =   "..."
         Height          =   300
         Left            =   2325
         Style           =   1  'Graphical
         TabIndex        =   2
         TabStop         =   0   'False
         Top             =   675
         Width           =   315
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   345
         Left            =   8775
         TabIndex        =   5
         Top             =   660
         Width           =   1335
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   345
         Left            =   8775
         TabIndex        =   4
         Top             =   255
         Width           =   1335
      End
      Begin EMS.SmartTextBox txtYear 
         Height          =   315
         Left            =   1545
         TabIndex        =   0
         Top             =   300
         Width           =   765
         _ExtentX        =   1349
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         InputStyle      =   1
         MaxValue        =   0
         MaxLength       =   4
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
      Begin MSMask.MaskEdBox mskOrg_code 
         Height          =   300
         Left            =   1545
         TabIndex        =   1
         Top             =   675
         Width           =   765
         _ExtentX        =   1349
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtOrg_name 
         Height          =   315
         Left            =   2670
         TabIndex        =   3
         TabStop         =   0   'False
         Top             =   675
         Width           =   3585
         _ExtentX        =   6324
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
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
      Begin VB.Label lblOrgId 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ศูนย์เครื่องจักรกล"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   210
         TabIndex        =   11
         Top             =   705
         Width           =   1260
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ปีงบประมาณ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   480
         TabIndex        =   10
         Top             =   345
         Width           =   990
      End
   End
   Begin VB.CommandButton cmdChoose 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   45
      TabIndex        =   7
      Top             =   6060
      Width           =   1230
   End
   Begin VB.CommandButton cmdEnd 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   9105
      TabIndex        =   8
      Top             =   6060
      Width           =   1275
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   4725
      Left            =   45
      TabIndex        =   6
      Top             =   1200
      Width           =   10335
      _ExtentX        =   18230
      _ExtentY        =   8334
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
      ColumnsCount    =   4
      Column(1)       =   "frmEMSS478.frx":0000
      Column(2)       =   "frmEMSS478.frx":013C
      Column(3)       =   "frmEMSS478.frx":0280
      Column(4)       =   "frmEMSS478.frx":0394
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS478.frx":04B0
      FormatStyle(2)  =   "frmEMSS478.frx":060C
      FormatStyle(3)  =   "frmEMSS478.frx":06BC
      FormatStyle(4)  =   "frmEMSS478.frx":0770
      FormatStyle(5)  =   "frmEMSS478.frx":0848
      FormatStyle(6)  =   "frmEMSS478.frx":0900
      ImageCount      =   0
      PrinterProperties=   "frmEMSS478.frx":09E0
   End
End
Attribute VB_Name = "frmEMSS478"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS478"
Private Const SCREEN_ID = "EMSS478"
Private Const TITLE_NAME = "ค้นหาปีงบประมาณที่ทำการสรุปค่าใช้จ่ายการซ่อมเรียบร้อยแล้ว"
Private mGridEX As CGridEX
Private mArray As CGrdArray
Private BUDGET_EQUIP_TYPE As String

Private Const CONST_COL_COUNT = 11
Private Const CONST_SEQ = 0
Private Const CONST_BUDGET_YEAR = 1
Private Const CONST_COMPUTE_YEAR = 2
Private Const CONST_COMPUTE_MONTH = 3
Private Const CONST_COMPUTE_DATE = 4
Private Const CONST_COMPUTE_DESC = 5
Private Const CONST_ORG_FULL_NAME = 6
Private Const CONST_COMPUTE_STATUS = 7
Private Const CONST_ORG_NAME = 8
Private Const CONST_ORG_ID = 9
Private Const CONST_ORG_CODE = 10


Private mORG_ID As String
Private mSelected As Boolean
Private mBUDGET_YEAR As String
Private mMonth As String
Private mYear As String
Private mOrgID As String
Private mOrgName As String
Private mOrgCode As String

Public Property Get gBUDGET_YEAR() As String
   gBUDGET_YEAR = mBUDGET_YEAR
End Property
Public Property Get gMONTH() As String
   gMONTH = mMonth
End Property
Public Property Get gYEAR() As String
   gYEAR = mYear
End Property

Public Property Get gORG_CODE() As String
   gORG_CODE = mOrgCode
End Property
Public Property Get gORG_ID() As String
   gORG_ID = mOrgID
End Property
Public Property Get gORG_NAME() As String
   gORG_NAME = mOrgName
End Property
Public Property Get Selected() As Boolean
   Selected = mSelected
End Property

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClearField

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub cmdChoose_Click()
On Error GoTo ErrHandle

   If Not MyChooseClick Then GoTo BEFORE_EXIT

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdChoose_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub cmdEnd_Click()
On Error GoTo ErrHandle

   Unload Me
   mSelected = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdEnd_Click")
   err.Raise gErrhandler.LastErrNo, "cmdEnd_Click", gErrhandler.LastErrMsg
End Sub

Private Sub cmdOrg_id_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim frm As frmEMSS815
   
   Set frm = New frmEMSS815
   frm.show vbModal
   
   If Not frm.SelectCancel Then
      mskOrg_code.Text = Format_Org(frm.gORG_CODE & frm.gORG_SUBCODE)
      txtOrg_name.Text = frm.gORG_NAME
      mORG_ID = frm.gORG_ID
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrg_id_Click")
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

   If Not VAlidateData Then GoTo BEFORE_EXIT
   If Not LoadData Then
      mLock.UnlockUI
      txtYear.SetFocus
      GoTo BEFORE_EXIT
   End If
   cmdChoose.Enabled = True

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

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Call InitForm_Style(Me, True, True, True)

   Me.Caption = TITLE_NAME & space(1) & "[" & SCREEN_ID & "]"
   Set mGridEX = New CGridEX
   Set mArray = New CGrdArray
   Call initGrid
   mSelected = False
   cmdChoose.Enabled = False
   BUDGET_EQUIP_TYPE = gCurrBudgetEquipType
   
   If gUser.Org_Center <> "Y" Then
      mskOrg_code.Text = Format_Org(gUser.Org_Code & gUser.Org_SubCode)
      txtOrg_name.Text = gUser.ORG_NAME
      mORG_ID = gUser.ORG_ID
      
      mskOrg_code.Enabled = False
      cmdOrg_id.Enabled = False
   End If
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

Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control

   txtYear.Text = ""
   
   If gUser.Org_Center = "Y" Then
      mskOrg_code.Text = gConstOrgFormat
      txtOrg_name.Text = ""
      mORG_ID = ""
   End If

   mArray.Clear
   mGridEX.Rebind
   
   cmdChoose.Enabled = False

Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub
Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
   Set mLock = Nothing
   Set mGridEX = Nothing
   Set mArray = Nothing
   Set frmEMSS478 = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub
Private Sub GridEX1_DblClick()
On Error GoTo ErrHandle

   If Not MyChooseClick Then GoTo BEFORE_EXIT

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GridEX1_DblClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub GridEX1_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle


   If KeyCode = 13 Then
      If Not MyChooseClick Then GoTo BEFORE_EXIT
   End If


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GridEX1_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

Call Grid_Init_Default(GridEX1, False, True, True)

Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับ", 1, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ปีงบประมาณ", 2, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ปี พ.ศ. ที่คำนวณ", 2, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เดือนที่คำนวณ", 2, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วัน เวลาที่สรุป", 2, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อสถานะการสรุปข้อมูล", 4, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อศูนย์เครื่องจักรกลที่คำนวณ", 4, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "STATUS", 1, jgexAlignLeft, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ORG_NAME", 0, jgexAlignCenter, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ORG_ID", 4, jgexAlignLeft, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ORG_CODE", 0, jgexAlignCenter, , , False)


m_TotalWidth = 12

Call CrateGrid(GridEX1, m_GXColumns, m_TotalWidth, 800)

Call mArray.init(CONST_COL_COUNT)
Call mGridEX.InitObject(GridEX1, mArray, , False)

GridEX1.Columns(CONST_SEQ + 1).Width = 795
GridEX1.Columns(CONST_BUDGET_YEAR + 1).Width = 1170
GridEX1.Columns(CONST_COMPUTE_YEAR + 1).Width = 1560
GridEX1.Columns(CONST_COMPUTE_MONTH + 1).Width = 1320
GridEX1.Columns(CONST_COMPUTE_DATE + 1).Width = 1650
GridEX1.Columns(CONST_COMPUTE_DESC + 1).Width = 2085
GridEX1.Columns(CONST_ORG_FULL_NAME + 1).Width = 3180
GridEX1.Columns(CONST_COMPUTE_STATUS + 1).Width = 795



mGridEX.AutoSortColumn = False
mGridEX.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub
Private Function LoadData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim pData() As String
Dim pDataReturn() As String
Dim lngRowCount As Long
Dim cls As clsPipeData
Dim sBUDGET_YEAR As String
Dim sCAL_ORG_CODE As String
Dim i As Long
Dim lngRetCode As Long
Dim strRetMsg As String

   LoadData = False

   mArray.Clear
   pSASD = gSASc.SASDAlloc

   sCAL_ORG_CODE = Format_Org(Trim$(mskOrg_code.Text), False)
   sBUDGET_YEAR = Trim$(txtYear.Text)
   
   'input Data
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", mORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "YEAR", sBUDGET_YEAR) Then GoTo BEFORE_EXIT

   If Not CallService(gSASc, "E4_LstSumExp", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
    If Not SASDShow_Return_List(gSASc, rcode, lngRetCode, strRetMsg, True) Then
      GoTo BEFORE_EXIT
   End If
   
   If lngRetCode <> RET_OK Then
      GoTo BEFORE_EXIT
   End If

   'Output Data
   lngRowCount = SASDGetValue(gSASc, rcode, ROW_COUNT)
   If lngRowCount < 1 Then GoTo BEFORE_EXIT
   ReDim pData(CONST_COL_COUNT - 1) As String
   Set cls = New clsPipeData
   
   If Not cls.init(gSASc, ColumnPipe, lngRowCount, CONST_COL_COUNT, rcode) Then GoTo BEFORE_EXIT
   Call cls.SetValue(CONST_BUDGET_YEAR, "BUDGET_YEAR")
   Call cls.SetValue(CONST_COMPUTE_YEAR, "COMPUTE_YEAR")
   Call cls.SetValue(CONST_COMPUTE_MONTH, "COMPUTE_MONTH")
   Call cls.SetValue(CONST_COMPUTE_DATE, "COMPUTE_DATE")
   Call cls.SetValue(CONST_COMPUTE_DESC, "COMPUTE_DESC")
   Call cls.SetValue(CONST_COMPUTE_STATUS, "COMPUTE_STATUS")
   Call cls.SetValue(CONST_ORG_NAME, "ORG_NAME")
   Call cls.SetValue(CONST_ORG_ID, "ORG_ID")
   Call cls.SetValue(CONST_ORG_CODE, "ORG_CODE")

   For i = 0 To lngRowCount - 1
      pData(CONST_SEQ) = i + 1
      pData(CONST_BUDGET_YEAR) = cls.GetValue(CONST_BUDGET_YEAR)
      pData(CONST_COMPUTE_YEAR) = cls.GetValue(CONST_COMPUTE_YEAR)
      pData(CONST_COMPUTE_MONTH) = LongMonthTH(val(cls.GetValue(CONST_COMPUTE_MONTH)))
      pData(CONST_COMPUTE_DATE) = UserDateToThai(cls.GetValue(CONST_COMPUTE_DATE))
      pData(CONST_COMPUTE_DESC) = cls.GetValue(CONST_COMPUTE_DESC)
      pData(CONST_COMPUTE_STATUS) = cls.GetValue(CONST_COMPUTE_STATUS)
      pData(CONST_ORG_NAME) = cls.GetValue(CONST_ORG_NAME)
      pData(CONST_ORG_ID) = cls.GetValue(CONST_ORG_ID)
      pData(CONST_ORG_CODE) = Format_Org(cls.GetValue(CONST_ORG_CODE))
      pData(CONST_ORG_FULL_NAME) = pData(CONST_ORG_CODE) & " " & _
                                 pData(CONST_ORG_NAME)
      
      mArray.Add pData
   Next i

   mGridEX.Rebind
   LoadData = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function VAlidateData() As Boolean
On Error GoTo ErrHandle
Dim sORG_ID As String
Dim sOrg_Code As String
Dim sOrg_SubCode As String
Dim sOrg_name As String
Dim i As Long

   VAlidateData = False
   
   If Trim$(txtYear.Text) = "" Then 'ปี
      Call GetResMsg(0, GetMsg(Missing_Data, Label1.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtYear.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not IsNumeric(txtYear.Text) Or Len(txtYear.Text) <> 4 Or val(txtYear.Text) < 2500 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, Label1.Caption, " [YYYY]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtYear.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Trim$(mskOrg_code.Text) = gConstOrgFormat Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblOrgId.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      mskOrg_code.SetFocus
      GoTo BEFORE_EXIT
   Else
      If Not Validate_Org(mskOrg_code, , lblOrgId.Caption) Then
         mLock.UnlockUI
         If mskOrg_code.Enabled Then
            mskOrg_code.SetFocus
            GoTo BEFORE_EXIT
         End If
      End If
      
      If Not GetOrg(sOrg_Code, sOrg_SubCode, sORG_ID, sOrg_name, Format_Org(mskOrg_code.Text, False)) Then
         GoTo BEFORE_EXIT
      End If
      
      txtOrg_name.Text = sOrg_name
      mORG_ID = sORG_ID
   End If
   
   VAlidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function
Private Function MyChooseClick() As Boolean
On Error GoTo ErrHandle

   MyChooseClick = False

   If mArray.ItemCount <> 0 Then
      mBUDGET_YEAR = mArray.data(GridEX1.row, CONST_BUDGET_YEAR)
      mYear = mArray.data(GridEX1.row, CONST_COMPUTE_YEAR)
      mMonth = mArray.data(GridEX1.row, CONST_COMPUTE_MONTH)
      mOrgID = mArray.data(GridEX1.row, CONST_ORG_ID)
      mOrgName = mArray.data(GridEX1.row, CONST_ORG_NAME)
      mOrgCode = mArray.data(GridEX1.row, CONST_ORG_CODE)
      mSelected = True
   End If
   
   MyChooseClick = True
   
   Unload Me
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MyChooseClick")
   err.Raise gErrhandler.LastErrNo, "MyChooseClick", gErrhandler.LastErrMsg
End Function

Private Sub mskOrg_code_Change()
On Error GoTo ErrHandle

   txtOrg_name.Text = ""
   mORG_ID = ""
   
   If mArray.ItemCount > 0 Then
      mArray.Clear
      mGridEX.Rebind
   End If
   
   cmdChoose.Enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_code_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub mskOrg_code_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightMaskEdBox(mskOrg_code)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_code_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub mskOrg_code_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim sOrgCode As String
   Dim sOrgSubCode As String
   Dim sOrgName As String
   Dim sOrgID As String
   
   If mskOrg_code.Text = gConstOrgFormat Then GoTo BEFORE_EXIT
   If KeyCode = 13 Then
      If Not Validate_Org(mskOrg_code, , lblOrgId.Caption) Then mLock.UnlockUI: If mskOrg_code.Enabled Then mskOrg_code.SetFocus: GoTo BEFORE_EXIT
         
      If Not GetOrg(sOrgCode, sOrgSubCode, sOrgID, sOrgName, Format_Org(mskOrg_code.Text, False)) Then
         GoTo BEFORE_EXIT
      End If
      
      txtOrg_name.Text = sOrgName
      mORG_ID = sOrgID
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_code_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYear_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If mArray.ItemCount > 0 Then
      mArray.Clear
      mGridEX.Rebind
      
   End If
   cmdChoose.Enabled = False
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYear_Click()
On Error GoTo ErrHandle

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYear_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtYear)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
