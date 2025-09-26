VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS137 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   6285
   ClientLeft      =   105
   ClientTop       =   675
   ClientWidth     =   10710
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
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
      Left            =   60
      TabIndex        =   10
      Top             =   60
      Width           =   10620
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   300
         Left            =   9000
         TabIndex        =   5
         Top             =   300
         Width           =   1335
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   300
         Left            =   9000
         TabIndex        =   6
         Top             =   660
         Width           =   1335
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   1
         Left            =   6840
         Style           =   1  'Graphical
         TabIndex        =   4
         TabStop         =   0   'False
         Top             =   660
         Width           =   375
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   0
         Left            =   3660
         Style           =   1  'Graphical
         TabIndex        =   2
         TabStop         =   0   'False
         Top             =   660
         Width           =   375
      End
      Begin EMS.SmartTextBox txtDoc_no 
         Height          =   315
         Left            =   2220
         TabIndex        =   0
         Top             =   300
         Width           =   1800
         _ExtentX        =   3175
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   20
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
         Left            =   2220
         TabIndex        =   1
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
         Left            =   5400
         TabIndex        =   3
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
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "เลขที่หนังสืออนุมัติ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   900
         TabIndex        =   13
         Top             =   300
         Width           =   1260
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   5100
         TabIndex        =   12
         Top             =   720
         Width           =   180
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่จัดทำ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   1395
         TabIndex        =   11
         Top             =   690
         Width           =   690
      End
   End
   Begin VB.CommandButton cmdChoose 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   60
      TabIndex        =   8
      Top             =   5820
      Width           =   1230
   End
   Begin VB.CommandButton cmdEnd 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   9360
      TabIndex        =   9
      Top             =   5820
      Width           =   1230
   End
   Begin GridEX20.GridEX GridData 
      Height          =   4515
      Left            =   60
      TabIndex        =   7
      Top             =   1260
      Width           =   10605
      _ExtentX        =   18706
      _ExtentY        =   7964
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
      Column(1)       =   "frmEMSS137.frx":0000
      Column(2)       =   "frmEMSS137.frx":015C
      Column(3)       =   "frmEMSS137.frx":02A0
      Column(4)       =   "frmEMSS137.frx":03C0
      Column(5)       =   "frmEMSS137.frx":04DC
      Column(6)       =   "frmEMSS137.frx":05F4
      Column(7)       =   "frmEMSS137.frx":0710
      Column(8)       =   "frmEMSS137.frx":082C
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS137.frx":0950
      FormatStyle(2)  =   "frmEMSS137.frx":0AAC
      FormatStyle(3)  =   "frmEMSS137.frx":0B5C
      FormatStyle(4)  =   "frmEMSS137.frx":0C10
      FormatStyle(5)  =   "frmEMSS137.frx":0CE8
      FormatStyle(6)  =   "frmEMSS137.frx":0DA0
      ImageCount      =   0
      PrinterProperties=   "frmEMSS137.frx":0E80
   End
End
Attribute VB_Name = "frmEMSS137"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS137"
Private Const SCREEN_ID = "EMSS137"
Private Const TITLE_NAME = "ค้นหาการโอนย้ายสังกัดเครื่องจักร"
Private mGridEX As CGridEX
Private mArray As CgrdArray
Private BUDGET_EQUIP_TYPE As String
Private Const CONST_COL_COUNT = 9
Private Const CONST_DOC_NO = 0
Private Const CONST_DOC_DATE = 1
Private Const CONST_APPR_DATE = 2
Private Const CONST_APPR_FLAG = 3
Private Const CONST_CREATE_USER = 4
Private Const CONST_CREATE_DATETIME = 5
Private Const CONST_UPDATE_USER = 6
Private Const CONST_UPDATE_DATETIME = 7
Private Const CONST_TRANS_ID = 8
Private m_Cancel As Boolean
Private mDOC_NO As String

Private Const mAPPR_FLAG_NO As String = "N"
Private Const mAPPR_FLAG_YES As String = "Y"
Private Const mAPPR_NO As String = "ยังไม่อนุมัติ"
Private Const mAPPR_YES As String = "อนุมัติแล้ว"
Public Property Get SelectCancel() As Boolean
   SelectCancel = m_Cancel
End Property
Public Property Get gDOC_NO() As String
   gDOC_NO = mDOC_NO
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
   If Not mLock.LockUI Then
      Exit Sub
   End If
   mArray.Clear
   mGridEX.DataClear
   If Not ValidateData Then GoTo BEFORE_EXIT
   If Not LoadData Then Call ClearField: GoTo BEFORE_EXIT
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
            obj.Text = "__/__/____"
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
   Set frmEMSS137 = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub

Private Sub GridData_DblClick()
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
   Call gErrhandler.LogError(MODULE_NAME, "GridData_DblClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub GridData_KeyDown(KeyCode As Integer, Shift As Integer)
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
   Call gErrhandler.LogError(MODULE_NAME, "GridData_KeyDown")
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


Private Sub txtDoc_no_Change()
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

Call Grid_Init_Default(GridData, False, True, True)

Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่หนังสืออนุมัติ", 2, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่จัดทำ", 1, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่อนุมัติ", 1, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "อนุมัติโอน", 1, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้สร้าง", 1, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่สร้าง", 1, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้ปรับปรุง", 1, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ปรับปรุง", 1, jgexAlignCenter)

m_TotalWidth = 9

Call CrateGrid(GridData, m_GXColumns, m_TotalWidth, 480)

Call mArray.init(CONST_COL_COUNT)
Call mGridEX.InitObject(GridData, mArray, , False)

mGridEX.ColumnFormat(CONST_DOC_NO + 1) = cfNone
mGridEX.ColumnFormat(CONST_DOC_DATE + 1) = cfNone
mGridEX.ColumnFormat(CONST_APPR_DATE + 1) = cfNone
mGridEX.ColumnFormat(CONST_APPR_FLAG + 1) = cfNone
mGridEX.ColumnFormat(CONST_CREATE_USER + 1) = cfNone
mGridEX.ColumnFormat(CONST_CREATE_DATETIME + 1) = cfNone
mGridEX.ColumnFormat(CONST_UPDATE_USER + 1) = cfNone
mGridEX.ColumnFormat(CONST_UPDATE_DATETIME + 1) = cfNone

mGridEX.AutoSortColumn = False
mGridEX.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub
Private Function LoadData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim sData As String
Dim pData() As String
Dim sDoc_No As String
Dim sDoc_No_like As String
Dim sDoh_No As String
Dim sDateFrom As String
Dim sDateTo As String
Dim sFormat As String
Dim sAPPR_FLAG As String
Dim i As Long

   LoadData = False

   mArray.Clear
   pSASD = gSaSc.SASDAlloc

   'input Data
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", BUDGET_EQUIP_TYPE) Then GoTo BEFORE_EXIT
   sDoc_No = ReplaceStarWithPercent(Trim$(txtDoc_no.Text), sDoc_No_like)
   If Not SASDAddVar(gSaSc, pSASD, "DOC_NO_LIKE", sDoc_No_like) Then GoTo BEFORE_EXIT
   If Trim$(txtDoc_no.Text) <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "DOC_NO", sDoc_No) Then GoTo BEFORE_EXIT
   End If
   
   If mskDate(0).Text <> "__/__/____" Then
      sDateFrom = DateDMY2YMD(Trim$(mskDate(0).Text))
      If Not SASDAddVar(gSaSc, pSASD, "S_DOC_DATE", sDateFrom) Then GoTo BEFORE_EXIT
   End If
   If mskDate(1).Text <> "__/__/____" Then
      sDateTo = DateDMY2YMD(Trim$(mskDate(1).Text))
      If Not SASDAddVar(gSaSc, pSASD, "E_DOC_DATE", sDateTo) Then GoTo BEFORE_EXIT
   ElseIf mskDate(1).Text = "__/__/____" And mskDate(0).Text <> "__/__/____" Then
      sDateTo = DateDMY2YMD(Trim$(mskDate(0).Text))
      If Not SASDAddVar(gSaSc, pSASD, "E_DOC_DATE", sDateTo) Then GoTo BEFORE_EXIT
   End If
   ' ' If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   rcode = gSASc.CallService("E1_LstTransEquipNum", pSASD, 60)
'
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , "E1_LstTransEquipNum" & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSaSc, "E1_LstTransEquipNum", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
    If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   'Output Data
   sData = gSaSc.SASDGetValue(rcode, "ROWS")
   RowCount = val(sData)

   ReDim pData(CONST_COL_COUNT - 1) As String

   For i = 0 To RowCount - 1
      pData(CONST_DOC_NO) = gSaSc.SASDGetValue(rcode, "DOC_NO" & "[" & i & "]")
      pData(CONST_DOC_DATE) = UserDate(gSaSc.SASDGetValue(rcode, "DOC_DATE" & "[" & i & "]"))
      pData(CONST_APPR_DATE) = UserDate(gSaSc.SASDGetValue(rcode, "APPR_DATE" & "[" & i & "]"))
'      sAPPR_FLAG = gSASc.SASDGetValue(rcode, "APPR_FLAG" & "[" & i & "]")
'      If Trim$(sAPPR_FLAG) = mAPPR_FLAG_NO Then
'         pData(CONST_APPR_FLAG) = mAPPR_NO
'      ElseIf Trim$(sAPPR_FLAG) = mAPPR_FLAG_YES Then
'         pData(CONST_APPR_FLAG) = mAPPR_YES
'      End If
      pData(CONST_APPR_FLAG) = gSaSc.SASDGetValue(rcode, "APPR_FLAG" & "[" & i & "]")

      pData(CONST_CREATE_USER) = gSaSc.SASDGetValue(rcode, "CREATE_USER" & "[" & i & "]")
      pData(CONST_CREATE_DATETIME) = UserDate(gSaSc.SASDGetValue(rcode, "CREATE_DATETIME" & "[" & i & "]"))
      pData(CONST_UPDATE_USER) = gSaSc.SASDGetValue(rcode, "UPDATE_USER" & "[" & i & "]")
      pData(CONST_UPDATE_DATETIME) = UserDate(gSaSc.SASDGetValue(rcode, "UPDATE_DATETIME" & "[" & i & "]"))
      pData(CONST_TRANS_ID) = gSaSc.SASDGetValue(rcode, "TRANS_ID" & "[" & i & "]")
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
   
   If Trim$(txtDoc_no.Text) = "" And mskDate(0).Text = gConstMskDate _
      And mskDate(1).Text = gConstMskDate Then
      Call GetResMsg(0, GetMsg(Require_Condition), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtDoc_no.SetFocus
      GoTo BEFORE_EXIT
   End If

   If mskDate(0).Text <> "__/__/____" Then
      If Not Validate_Date_MaskEd(mskDate(0), "วันที่จัดทำ", True) Then
         mLock.UnlockUI
         mskDate(0).SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   If mskDate(1).Text <> "__/__/____" Then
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
      mDOC_NO = mArray.data(GridData.RowIndex(GridData.row), CONST_DOC_NO)
      m_Cancel = False
      Unload Me
'   Else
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


