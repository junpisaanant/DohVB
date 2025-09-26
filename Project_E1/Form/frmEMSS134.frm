VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS134 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   5640
   ClientLeft      =   105
   ClientTop       =   675
   ClientWidth     =   10695
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5640
   ScaleWidth      =   10695
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdEnd 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   9255
      TabIndex        =   2
      Top             =   5220
      Width           =   1230
   End
   Begin VB.CommandButton cmdChoose 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   120
      TabIndex        =   1
      Top             =   5220
      Visible         =   0   'False
      Width           =   1230
   End
   Begin GridEX20.GridEX GridData 
      Height          =   4665
      Left            =   120
      TabIndex        =   0
      Top             =   420
      Width           =   10365
      _ExtentX        =   18283
      _ExtentY        =   8229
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
      ColumnsCount    =   3
      Column(1)       =   "frmEMSS134.frx":0000
      Column(2)       =   "frmEMSS134.frx":0148
      Column(3)       =   "frmEMSS134.frx":02A4
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS134.frx":03CC
      FormatStyle(2)  =   "frmEMSS134.frx":0528
      FormatStyle(3)  =   "frmEMSS134.frx":05D8
      FormatStyle(4)  =   "frmEMSS134.frx":068C
      FormatStyle(5)  =   "frmEMSS134.frx":0764
      FormatStyle(6)  =   "frmEMSS134.frx":081C
      ImageCount      =   0
      PrinterProperties=   "frmEMSS134.frx":08FC
   End
   Begin EMS.SmartTextBox txtOrg_id 
      Height          =   315
      Left            =   1320
      TabIndex        =   3
      TabStop         =   0   'False
      Top             =   60
      Width           =   915
      _ExtentX        =   1614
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
   Begin EMS.SmartTextBox txtOrg_Name 
      Height          =   315
      Left            =   2280
      TabIndex        =   5
      TabStop         =   0   'False
      Top             =   60
      Width           =   4215
      _ExtentX        =   7435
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
   Begin VB.Label Label2 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "หน่วยงาน"
      ForeColor       =   &H00000000&
      Height          =   195
      Left            =   420
      TabIndex        =   4
      Top             =   60
      Width           =   795
   End
End
Attribute VB_Name = "frmEMSS134"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS134"
Private Const SCREEN_ID = "EMSS134"
Private Const TITLE_NAME = "ค้นหาการตรวจสอบครุภัณฑ์เครื่องจักรกล"

Private mGridEX As CGridEX
Private mArray As CgrdArray
Private m_Cancel As Boolean
Private m_FRMCancel As Boolean
Private mFromLoad As Boolean
Private mBUDGET_YEAR As String
Private BUDGET_EQUIP_TYPE As String
Private Const FLAG_EQ_IND_Y As String = "ปรับสภาพแล้ว"
Private Const FLAG_EQ_IND_N As String = "ยังไม่ปรับสภาพ"

Private Const CONST_COL_COUNT = 3
Private Const CONST_BUDGET_YEAR = 0
Private Const CONST_UPDATE_DATETIME = 1
Private Const CONST_FLAG_EQ_IND = 2

Private Org_ID As String
Public Property Get LoadFormCancel() As Boolean
      LoadFormCancel = m_FRMCancel
End Property
Public Property Get SelectCancel() As Boolean
      SelectCancel = m_Cancel
End Property
Public Property Get BUDGET_YEAR() As String
      BUDGET_YEAR = mBUDGET_YEAR
End Property
Private Sub cmdChoose_Click()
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
   Call gErrhandler.LogError(MODULE_NAME, "cmdChoose_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Function MyChooseClick() As Boolean
On Error GoTo ErrHandle

   MyChooseClick = False

   If mArray.ItemCount <> 0 Then
      mBUDGET_YEAR = mArray.data(GridData.RowIndex(GridData.row), CONST_BUDGET_YEAR)
      m_Cancel = False
      Unload Me
   Else
      Call GetResMsg(ERR_CODE_NO_DATA, , , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      GoTo BEFORE_EXIT
   End If

   MyChooseClick = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MyChooseClick")
   Err.Raise gErrhandler.LastErrNo, "MyChooseClick", gErrhandler.LastErrMsg
End Function
Private Sub Form_Load()
On Error GoTo ErrHandle
Dim errcode As Long
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Me.Caption = TITLE_NAME & Space(1) & "[" & SCREEN_ID & "]"
   Call InitForm_Style(Me, True, True, True)
   mFromLoad = True
   m_Cancel = True
   Set mGridEX = New CGridEX
   Set mArray = New CgrdArray
   'BUDGET_EQUIP_TYPE = gBudgetEquipType.NonGov_Code
   BUDGET_EQUIP_TYPE = gCurrBudgetEquipType
   Org_ID = gUser.Org_ID
   Call SetText
   Call initGrid
   If mFromLoad Then
      If Not LoadData(errcode) Then
         mArray.Clear
         mGridEX.Rebind
         m_FRMCancel = True
         GoTo BEFORE_EXIT
      Else
         m_FRMCancel = False
         mFromLoad = False
         If mArray.ItemCount > 0 Then
            cmdChoose.Visible = True
            cmdChoose.enabled = True
         Else
            cmdChoose.Visible = True
            cmdChoose.enabled = False
         End If
      End If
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
Private Sub SetText()
On Error GoTo ErrHandle
   
   txtOrg_id.Text = Format_Org(gUser.Org_Code & gUser.Org_SubCode)
   txtOrg_Name.Text = gUser.Org_FullName
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetText")
   Err.Raise gErrhandler.LastErrNo, "SetText", gErrhandler.LastErrMsg
End Sub
Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

   Call Grid_Init_Default(GridData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ปีงบประมาณ", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ตรวจสอบครุภัณฑ์", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ข้อมูลปรับสภาพ", 1, jgexAlignLeft)

   m_TotalWidth = 3

   Call CrateGrid(GridData, m_GXColumns, m_TotalWidth, 450)

   Call mArray.init(CONST_COL_COUNT)
   Call mGridEX.InitObject(GridData, mArray, , False)

   mGridEX.ColumnFormat(CONST_BUDGET_YEAR + 1) = cfNone
   mGridEX.ColumnFormat(CONST_UPDATE_DATETIME + 1) = cfNone
   mGridEX.ColumnFormat(CONST_FLAG_EQ_IND + 1) = cfNone

   mGridEX.AutoSortColumn = False
   mGridEX.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
   Set mLock = Nothing
   Set mGridEX = Nothing
   Set mArray = Nothing
   Set frmEMSS134 = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub
Private Sub cmdEnd_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   m_Cancel = True
   Unload Me ' ค้นหาสัญญา
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdEnd_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Activate()
On Error GoTo ErrHandle

   mLock.UnlockUI
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Activate")
   Err.Raise gErrhandler.LastErrNo, "Form_Activate", gErrhandler.LastErrMsg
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

Private Sub txtRemark_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
Dim lCol As Long
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If KeyCode = 13 Then
      If mArray.ItemCount = 0 Then KeyCode = 0: GoTo BEFORE_EXIT
      SendKeys "{TAB}"
      KeyCode = 0
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtRemark_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Function LoadData(ByRef errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim pData() As String
Dim sEQ_TYPE_CODE As String
Dim sSERVICE_OPTION As String
Dim sFlag As String
Dim i As Long
 
   LoadData = False
   

   pSASD = gSaSc.SASDAlloc
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", BUDGET_EQUIP_TYPE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", Org_ID) Then GoTo BEFORE_EXIT
   ' ' If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   rcode = gSASc.CallService("E1_LstAuditNum", pSASD, 60)
'
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , "E1_LstAuditNum" & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSaSc, "E1_LstAuditNum", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   sData = gSaSc.SASDGetValue(rcode, "ROWS")
   Rowcount = val(sData)
   mArray.Clear
   ReDim pData(CONST_COL_COUNT - 1) As String

   For i = 0 To Rowcount - 1
      pData(CONST_BUDGET_YEAR) = SASDGetValue_Array(gSaSc, rcode, "BUDGET_YEAR", i)
      pData(CONST_UPDATE_DATETIME) = UserDateToThai(SASDGetValue_Array(gSaSc, rcode, "DOC_DATE", i))
'      sFlag = SASDGetValue_Array(gSaSc, rcode, "FLAG_EQ_IND", i)
'      If sFlag = gSTATUS_OK Then
'         pData(CONST_FLAG_EQ_IND) = FLAG_EQ_IND_Y
'      Else
'         pData(CONST_FLAG_EQ_IND) = FLAG_EQ_IND_N
'      End If
      pData(CONST_FLAG_EQ_IND) = SASDGetValue_Array(gSaSc, rcode, "UPD_EQUIP_STATUS_DESC", i)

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


