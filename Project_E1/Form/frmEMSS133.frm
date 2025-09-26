VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS133 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   6285
   ClientLeft      =   105
   ClientTop       =   675
   ClientWidth     =   10710
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6285
   ScaleWidth      =   10710
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   1155
      Left            =   120
      TabIndex        =   11
      Top             =   120
      Width           =   10500
      Begin VB.CommandButton cmdDoh_no 
         Caption         =   "..."
         Height          =   300
         Left            =   7680
         Style           =   1  'Graphical
         TabIndex        =   16
         TabStop         =   0   'False
         Top             =   300
         Width           =   330
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   0
         Left            =   3285
         Style           =   1  'Graphical
         TabIndex        =   3
         TabStop         =   0   'False
         Top             =   675
         Width           =   375
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   1
         Left            =   7260
         Style           =   1  'Graphical
         TabIndex        =   5
         TabStop         =   0   'False
         Top             =   660
         Width           =   375
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   300
         Left            =   8880
         TabIndex        =   7
         Top             =   660
         Width           =   1335
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   300
         Left            =   8880
         TabIndex        =   6
         Top             =   300
         Width           =   1335
      End
      Begin EMS.SmartTextBox txtDoc_no 
         Height          =   315
         Left            =   1845
         TabIndex        =   0
         Top             =   300
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   40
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
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   0
         Left            =   1845
         TabIndex        =   2
         Top             =   675
         Width           =   1395
         _ExtentX        =   2461
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   1
         Left            =   5820
         TabIndex        =   4
         Top             =   675
         Width           =   1395
         _ExtentX        =   2461
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox MskDoh_no 
         Height          =   315
         Left            =   5820
         TabIndex        =   1
         Top             =   300
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   18
         Mask            =   "##-#####-####-##-#"
         PromptChar      =   "_"
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่จัดทำ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   1065
         TabIndex        =   15
         Top             =   690
         Width           =   690
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   5580
         TabIndex        =   14
         Top             =   720
         Width           =   180
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "หมายเลขรหัสเครื่องจักรกล"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   3915
         TabIndex        =   13
         Top             =   315
         Width           =   1845
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "เลขที่หนังสืออนุมัติ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   525
         TabIndex        =   12
         Top             =   300
         Width           =   1260
      End
   End
   Begin VB.CommandButton cmdEnd 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   9375
      TabIndex        =   10
      Top             =   5850
      Width           =   1230
   End
   Begin VB.CommandButton cmdChoose 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   120
      TabIndex        =   9
      Top             =   5850
      Width           =   1230
   End
   Begin GridEX20.GridEX GridPolice 
      Height          =   4440
      Left            =   120
      TabIndex        =   8
      Top             =   1320
      Width           =   10485
      _ExtentX        =   18494
      _ExtentY        =   7832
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
      RowHeaders      =   -1  'True
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   8
      Column(1)       =   "frmEMSS133.frx":0000
      Column(2)       =   "frmEMSS133.frx":015C
      Column(3)       =   "frmEMSS133.frx":02AC
      Column(4)       =   "frmEMSS133.frx":03F0
      Column(5)       =   "frmEMSS133.frx":0518
      Column(6)       =   "frmEMSS133.frx":0630
      Column(7)       =   "frmEMSS133.frx":0720
      Column(8)       =   "frmEMSS133.frx":0810
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS133.frx":0908
      FormatStyle(2)  =   "frmEMSS133.frx":0A64
      FormatStyle(3)  =   "frmEMSS133.frx":0B14
      FormatStyle(4)  =   "frmEMSS133.frx":0BC8
      FormatStyle(5)  =   "frmEMSS133.frx":0CA0
      FormatStyle(6)  =   "frmEMSS133.frx":0D58
      ImageCount      =   0
      PrinterProperties=   "frmEMSS133.frx":0E38
   End
End
Attribute VB_Name = "frmEMSS133"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS133"
Private Const SCREEN_ID = "EMSS133"
Private Const TITLE_NAME = "ค้นหาการ Lock / ยกเลิกการ Lock เครื่องจักรกล"
Private mGridEX As CGridEX
Private mArray As CgrdArray
Private BUDGET_EQUIP_TYPE As String
Private Const CONST_COL_COUNT = 11
Private Const CONST_DOC_NO = 0            'เลขที่หนังสืออนุมัติ
Private Const CONST_DOH_NO = 1            'หมายเลขรหัสกรม
Private Const CONST_DOC_DATE = 2          'วันที่จัดทำ
Private Const CONST_Org_Name = 3          'ชื่อหน่วยงานผู้บันทึก
Private Const CONST_CREATE_USER = 4       'ผู้สร้าง
Private Const CONST_CREATE_DATETIME = 5   'วันที่สร้าง
Private Const CONST_UPDATE_USER = 6       'ผู้ปรับปรุง
Private Const CONST_UPDATE_DATETIME = 7   'วันที่ปรับปรุง
Private Const CONST_LOCK_ID = 8          'รหัสอ้างอิงเลขที่หนังสืออนุมัติ
Private Const CONST_DOH_ID = 9           'รหัสอ้างอิงหมายเลขรหัสกรม
Private Const CONST_ORG_ID = 10        'หน่วยงานผู้บันทึก
Private m_Cancel As Boolean
Private mDoc_id As String
Public Property Get SelectCancel() As Boolean
   SelectCancel = m_Cancel
End Property
Public Property Get gDoc_id() As String
   gDoc_id = mDoc_id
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
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not MyChooseClick Then GoTo BEFORE_EXIT
   Unload Me
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdChoose_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDoh_no_Click()
On Error GoTo ErrHandle
   Dim frm As frmEMSS128

   Screen.MousePointer = vbHourglass
   
   Set frm = New frmEMSS128
   Load frm
   frm.Show vbModal
   If Not frm.SelectCancel Then
      If Trim$(frm.DOH_NO) = "" Then
         Unload frm
         GoTo BEFORE_EXIT
      End If
      MskDoh_no.Text = frm.DOH_NO
   End If
   Unload frm
   
BEFORE_EXIT:
   Screen.MousePointer = vbDefault
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDoh_no_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEnd_Click()
On Error GoTo ErrHandle

   Unload Me
   m_Cancel = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdEnd_Click")
   Err.Raise gErrhandler.LastErrNo, "cmdEnd_Click", gErrhandler.LastErrMsg
End Sub

Private Sub cmdDate_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskDate(Index))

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

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
Dim Errcode As Long
   If Not mLock.LockUI Then
      Exit Sub
   End If
   mArray.Clear
   mGridEX.DataClear
   If Not ValidateData Then GoTo BEFORE_EXIT
   If Not LoadData(Errcode) Then
      If Errcode <> RET_DATA_NOT_FOUND Then Call ClearField: GoTo BEFORE_EXIT
      cmdChoose.enabled = False: GoTo BEFORE_EXIT
   End If
   cmdChoose.enabled = True
    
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

   Me.Caption = TITLE_NAME & Space(1) & "[" & SCREEN_ID & "]"
   Set mGridEX = New CGridEX
   Set mArray = New CgrdArray
   Call initGrid
   If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
      MskDoh_no.Mask = gConstMachineMask9
   Else ' นอกเงินทุน
      MskDoh_no.Mask = gConstMachineMask8
   End If
   cmdChoose.enabled = False
   BUDGET_EQUIP_TYPE = gSelectBudget
   With cmdDate
      .Item(0).Picture = LoadResPicture("CALENDAR", 0)
      .Item(1).Picture = LoadResPicture("CALENDAR", 0)
   End With
   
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
            
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.Text = ""
      End If
      If TypeOf obj Is MaskEdBox Then
         If obj.Name = mskDate(0).Name Or obj.Name = mskDate(1).Name Then
            obj.Text = gConstMskDate
         ElseIf obj.Name = MskDoh_no.Name Then
            If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
               obj.Text = gConstMachineFormat9
            Else ' นอกเงินทุน
               obj.Text = gConstMachineFormat8
            End If
         End If
      End If
   Next
   
   mArray.Clear
   mGridEX.Rebind
   cmdChoose.enabled = False
   
Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
   Set mLock = Nothing
   Set mGridEX = Nothing
   Set mArray = Nothing
   Set frmEMSS133 = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub

Private Sub GridPolice_DblClick()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not MyChooseClick Then GoTo BEFORE_EXIT
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "GridPolice_DblClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub GridPolice_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If KeyCode = 13 Then
      If Not MyChooseClick Then GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "GridPolice_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_Change(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

      mArray.Clear
      mGridEX.Rebind
      cmdChoose.enabled = False
      
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_GotFocus(Index As Integer)
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskDate(Index))
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "mskDate_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub MskDoh_no_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

      mArray.Clear
      cmdChoose.enabled = False
      mGridEX.Rebind
      
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "MskDoh_no_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskDoh_no_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightMaskEdBox(MskDoh_no)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskDoh_no_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "MskDoh_no_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub txtDoc_NO_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   mArray.Clear
   mGridEX.Rebind
   cmdChoose.enabled = False
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtDoc_no_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDoc_no_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtDoc_no)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDoc_no_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "txtDoc_no_GotFocus", gErrhandler.LastErrMsg
End Sub
Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
   
   Call Grid_Init_Default(GridPolice, False, True, True)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่หนังสืออนุมัติ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขเครื่องจักรกล", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่จัดทำ", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ศูนย์เครื่องจักรกลผู้บันทึก", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้สร้าง", 1, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่สร้าง", 1, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้ปรับปรุง", 1, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ปรับปรุง", 1, jgexAlignLeft)
   
   m_TotalWidth = 13
      
   Call CrateGrid(GridPolice, m_GXColumns, m_TotalWidth, 0)
   
   Call mArray.init(CONST_COL_COUNT)
   Call mGridEX.InitObject(GridPolice, mArray, , False)
   
   mGridEX.ColumnFormat(CONST_DOC_NO + 1) = cfNone
   mGridEX.ColumnFormat(CONST_DOH_NO + 1) = cfNone
   mGridEX.ColumnFormat(CONST_DOC_DATE + 1) = cfNone
   mGridEX.ColumnFormat(CONST_Org_Name + 1) = cfNone
   mGridEX.ColumnFormat(CONST_CREATE_USER + 1) = cfNone
   mGridEX.ColumnFormat(CONST_CREATE_DATETIME + 1) = cfNone
   mGridEX.ColumnFormat(CONST_UPDATE_USER + 1) = cfNone
   mGridEX.ColumnFormat(CONST_UPDATE_DATETIME + 1) = cfNone
   
   mGridEX.AutoSortColumn = False
   mGridEX.NotColumnResize = True


   GridPolice.Columns(CONST_DOC_NO + 1).Width = 2800
   GridPolice.Columns(CONST_DOH_NO + 1).Width = 1935
   GridPolice.Columns(CONST_DOC_DATE + 1).Width = 1245
   GridPolice.Columns(CONST_Org_Name + 1).Width = 3135
   GridPolice.Columns(CONST_CREATE_USER + 1).Width = 1320
   GridPolice.Columns(CONST_CREATE_DATETIME + 1).Width = 1980
   GridPolice.Columns(CONST_UPDATE_USER + 1).Width = 1320
   GridPolice.Columns(CONST_UPDATE_DATETIME + 1).Width = 1980
 
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub
Private Function LoadData(ByRef Errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim pData() As String
Dim sDOC_NO As String, sDoc_no_like As String
Dim sDoh_No As String
Dim sDateFrom As String
Dim sDateTo As String
Dim sFormat As String
Dim i As Long
Dim blnFlagOverLimitRows As Boolean

   LoadData = False

   If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then  'ในเงินทุน
      sFormat = gConstMachineFormat9
   Else 'นอกเงินทุน
      sFormat = gConstMachineFormat8
   End If
   
   mArray.Clear
   pSASD = gSaSc.SASDAlloc

   'input Data
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_LEVEL", gUser.Org_Level) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CENTER", gUser.Org_Center) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", BUDGET_EQUIP_TYPE) Then GoTo BEFORE_EXIT
   
   sDOC_NO = ReplaceStarWithPercent(Trim$(txtDoc_no.Text), sDoc_no_like)
   If Not SASDAddVar(gSaSc, pSASD, "DOC_NO_LIKE", sDoc_no_like) Then GoTo BEFORE_EXIT
   If sDOC_NO <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "DOC_NO", sDOC_NO) Then GoTo BEFORE_EXIT
   End If
  
   If MskDoh_no.Text <> sFormat Then
      sDoh_No = Format_Machine(MskDoh_no, False)
      If Not SASDAddVar(gSaSc, pSASD, "DOH_NO", sDoh_No) Then GoTo BEFORE_EXIT
   End If
   If mskDate(0).Text <> gConstMskDate Then
      sDateFrom = DateDMY2YMD(Trim$(mskDate(0).Text))
      If Not SASDAddVar(gSaSc, pSASD, "S_DOC_DATE", sDateFrom) Then GoTo BEFORE_EXIT
   End If
   If mskDate(1).Text <> gConstMskDate Then
      sDateTo = DateDMY2YMD(Trim$(mskDate(1).Text))
      If Not SASDAddVar(gSaSc, pSASD, "E_DOC_DATE", sDateTo) Then GoTo BEFORE_EXIT
   ElseIf mskDate(1).Text = gConstMskDate And mskDate(0).Text <> gConstMskDate Then
      sDateTo = DateDMY2YMD(Trim$(mskDate(0).Text))
      If Not SASDAddVar(gSaSc, pSASD, "E_DOC_DATE", sDateTo) Then GoTo BEFORE_EXIT
   End If
   ' ' If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   rcode = gSASc.CallService("E1_LstLockNum", pSASD, 60)
'
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , "E1_LstLockNum" & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSaSc, "E1_LstLockNum", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   sData = gSaSc.SASDGetValue(rcode, "RET_CODE")
   If Not SASDShow_Return_Get(gSaSc, rcode, Errcode) Then
      GoTo BEFORE_EXIT
   End If

   'Output Data
   sData = gSaSc.SASDGetValue(rcode, "ROWS")
   Rowcount = val(sData)

   ReDim pData(CONST_COL_COUNT - 1) As String

   For i = 0 To Rowcount - 1
      pData(CONST_DOC_NO) = SASDGetValue_Array(gSaSc, rcode, "DOC_NO", i)
      pData(CONST_DOH_NO) = Format_Machine(SASDGetValue_Array(gSaSc, rcode, "DOH_NO", i))
      pData(CONST_DOC_DATE) = UserDateToThai(SASDGetValue_Array(gSaSc, rcode, "DOC_DATE", i))
      pData(CONST_Org_Name) = SASDGetValue_Array(gSaSc, rcode, "ORG_NAME", i)
      pData(CONST_CREATE_USER) = SASDGetValue_Array(gSaSc, rcode, "CREATE_USER", i)
      pData(CONST_CREATE_DATETIME) = UserDateToThai(SASDGetValue_Array(gSaSc, rcode, "CREATE_DATETIME", i))
      pData(CONST_UPDATE_USER) = SASDGetValue_Array(gSaSc, rcode, "UPDATE_USER", i)
      pData(CONST_UPDATE_DATETIME) = UserDateToThai(SASDGetValue_Array(gSaSc, rcode, "UPDATE_DATETIME", i))
      pData(CONST_LOCK_ID) = SASDGetValue_Array(gSaSc, rcode, "LOCK_ID", i)
      pData(CONST_DOH_ID) = SASDGetValue_Array(gSaSc, rcode, "DOH_ID", i)
      pData(CONST_ORG_ID) = SASDGetValue_Array(gSaSc, rcode, "ORG_ID", i)
      mArray.Add pData
   Next i

   mGridEX.Rebind
   

   
   LoadData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function
Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
Dim sFormat As String

   ValidateData = False

   If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then  'ในเงินทุน
      sFormat = gConstMachineFormat9
   Else 'นอกเงินทุน
      sFormat = gConstMachineFormat8
   End If
   
   If Trim$(txtDoc_no.Text) = "" And mskDate(0).Text = gConstMskDate _
      And mskDate(1).Text = gConstMskDate And MskDoh_no.Text = sFormat Then
      Call GetResMsg(0, GetMsg(Require_Condition), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtDoc_no.SetFocus
      GoTo BEFORE_EXIT
   End If

   If mskDate(0).Text <> gConstMskDate Then
      If Not Validate_Date_MaskEd(mskDate(0), "วันที่จัดทำ", True) Then
         mLock.UnlockUI
         mskDate(0).SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   If mskDate(1).Text <> gConstMskDate Then
      If Not Validate_Date_MaskEd(mskDate(1), "วันที่ถึง", True) Then
         mLock.UnlockUI
         mskDate(1).SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not CheckDateFromTo(mskDate(0).Text, mskDate(1), "วันที่จัดทำ", "วันที่ถึง") Then
      mLock.UnlockUI
      If mskDate(0).enabled Then
         mskDate(0).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If MskDoh_no.Text <> sFormat Then
      If Not Validate_MskMachine(MskDoh_no, True, Label2.Caption) Then
         mLock.UnlockUI
         If MskDoh_no.enabled Then MskDoh_no.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If

   ValidateData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function
Private Function MyChooseClick() As Boolean
On Error GoTo ErrHandle

   MyChooseClick = False
   
   If mArray.ItemCount <> 0 Then
      mDoc_id = mArray.data(GridPolice.RowIndex(GridPolice.row), CONST_DOC_NO)
      m_Cancel = False
      Unload Me
   Else
'      Call GetResMsg(ERR_CODE_NO_DATA, , , vbExclamation, MSG_TITLE_EXCLAMATION)
'      mLock.UnlockUI
'      cmdSearch.SetFocus
'      GoTo BEFORE_EXIT
   End If

   MyChooseClick = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MyChooseClick")
   Err.Raise gErrhandler.LastErrNo, "MyChooseClick", gErrhandler.LastErrMsg
End Function
