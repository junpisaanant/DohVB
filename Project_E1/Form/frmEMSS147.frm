VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS147 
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
      Height          =   5025
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   10365
      _ExtentX        =   18283
      _ExtentY        =   8864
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
      Column(1)       =   "frmEMSS147.frx":0000
      Column(2)       =   "frmEMSS147.frx":0148
      Column(3)       =   "frmEMSS147.frx":02A4
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS147.frx":03CC
      FormatStyle(2)  =   "frmEMSS147.frx":0528
      FormatStyle(3)  =   "frmEMSS147.frx":05D8
      FormatStyle(4)  =   "frmEMSS147.frx":068C
      FormatStyle(5)  =   "frmEMSS147.frx":0764
      FormatStyle(6)  =   "frmEMSS147.frx":081C
      ImageCount      =   0
      PrinterProperties=   "frmEMSS147.frx":08FC
   End
End
Attribute VB_Name = "frmEMSS147"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS147"
Private Const SCREEN_ID = "EMSS147"
Private Const TITLE_NAME = "ค้นหาการกำหนดช่วงเวลาการตรวจสอบครุภัณฑ์ประจำปี"

Private mGridEX As CGridEX
Private mArray As CgrdArray
Private m_Cancel As Boolean
Private m_FRMCancel As Boolean
Private mFromLoad As Boolean
Private mBUDGET_YEAR As String
Private mAUDIT_PERIOD_ID As String
Private BUDGET_EQUIP_TYPE As String
Private Const FLAG_EQ_IND_Y As String = "ปรับสภาพแล้ว"
Private Const FLAG_EQ_IND_N As String = "ยังไม่ปรับสภาพ"

Private Const CONST_COL_COUNT = 9
Private Const CONST_COL_SEQ = 0
Private Const CONST_COL_BUDGET_YEAR = 1
Private Const CONST_COL_AUDIT_FROM_DATE = 2
Private Const CONST_COL_AUDIT_TO_DATE = 3
Private Const CONST_COL_CREATE_USER = 4
Private Const CONST_COL_CREATE_DATETIME = 5
Private Const CONST_COL_UPDATE_USER = 6
Private Const CONST_COL_UPDATE_DATETIME = 7
Private Const CONST_COL_AUDIT_PERIOD_ID = 8

Private Org_ID As String
Private mBudgetEquipType As String

Public Property Get AUDIT_PERIOD_ID() As String
   AUDIT_PERIOD_ID = mAUDIT_PERIOD_ID
End Property

Public Property Get LoadFormCancel() As Boolean
   LoadFormCancel = m_FRMCancel
End Property

Public Property Get SelectCancel() As Boolean
   SelectCancel = m_Cancel
End Property

Public Property Get BUDGET_YEAR() As String
   BUDGET_YEAR = mBUDGET_YEAR
End Property

Public Property Let LET_BUDGET_EQUIP_TYPE(value As String)
   mBudgetEquipType = value
End Property

Private Sub cmdChoose_Click()
   On Error GoTo ErrHandle

   If Not mLock.lockUI Then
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
      mBUDGET_YEAR = mArray.data(GridData.RowIndex(GridData.row), CONST_COL_BUDGET_YEAR)
      mAUDIT_PERIOD_ID = mArray.data(GridData.RowIndex(GridData.row), CONST_COL_AUDIT_PERIOD_ID)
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

   Dim errCode As Long
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Me.Caption = TITLE_NAME & Space(1) & "[" & SCREEN_ID & "]"
   Call InitForm_Style(Me, True, True, True)
   mFromLoad = True
   m_Cancel = True
   Set mGridEX = New CGridEX
   Set mArray = New CgrdArray
   'BUDGET_EQUIP_TYPE = gBudgetEquipType.NonGov_Code
   BUDGET_EQUIP_TYPE = gSelectBudget
   Org_ID = gUser.Org_ID
   Call SetText
   Call initGrid
   If mFromLoad Then
      If Not LoadData(errCode) Then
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

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ปีงบประมาณ", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่เริ่มต้นการตรวจสอบ", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่สิ้นสุดการตรวจสอบ", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้สร้าง", 1, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่สร้าง", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้ปรับปรุง", 1, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ปรับปรุง", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 1, jgexAlignCenter, , , False)

   m_TotalWidth = 3

   Call CrateGrid(GridData, m_GXColumns, m_TotalWidth, 450)

   Call mArray.init(CONST_COL_COUNT)
   Call mGridEX.InitObject(GridData, mArray, , False)

   mGridEX.AutoSortColumn = False
   mGridEX.NotColumnResize = True
   
   GridData.Columns(CONST_COL_SEQ + 1).Width = 615
   GridData.Columns(CONST_COL_BUDGET_YEAR + 1).Width = 1005
   GridData.Columns(CONST_COL_AUDIT_FROM_DATE + 1).Width = 2025
   GridData.Columns(CONST_COL_AUDIT_TO_DATE + 1).Width = 1950
   GridData.Columns(CONST_COL_CREATE_USER + 1).Width = 1050
   GridData.Columns(CONST_COL_CREATE_DATETIME + 1).Width = 1260
   GridData.Columns(CONST_COL_UPDATE_USER + 1).Width = 900
   GridData.Columns(CONST_COL_UPDATE_DATETIME + 1).Width = 1260
   GridData.Columns(CONST_COL_AUDIT_PERIOD_ID + 1).Width = 3300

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

   If Not mLock.lockUI Then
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

   If Not mLock.lockUI Then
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

   If Not mLock.lockUI Then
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
   If Not mLock.lockUI Then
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

Private Function LoadData(ByRef errCode As Long) As Boolean
   On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   Dim ColCount As Long
   Dim sData As String
   Dim pData() As String
   Dim sEQ_TYPE_CODE As String
   Dim sSERVICE_OPTION As String
   Dim sFlag As String
   Dim i As Long
   Dim cls As clsPipeData
 
   LoadData = False

   pSASD = gSaSc.SASDAlloc
   
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", mBudgetEquipType) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, "E1_LstAuditPeriod", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
     
   RowCount = val(SASDGetValue(gSaSc, rcode, "ROW_COUNT"))
   ColCount = val(SASDGetValue(gSaSc, rcode, "COL_COUNT"))
   
   If RowCount < 1 Then LoadData = True: GoTo BEFORE_EXIT
   
   ReDim pData(CONST_COL_COUNT - 1) As String
   Set cls = New clsPipeData
   
   If Not cls.init(gSaSc, ColumnPipe, RowCount, CONST_COL_COUNT, rcode) Then GoTo BEFORE_EXIT
 
   Call cls.SetValue(CONST_COL_BUDGET_YEAR, "BUDGET_YEAR")
   Call cls.SetValue(CONST_COL_AUDIT_FROM_DATE, "AUDIT_FROM_DATE")
   Call cls.SetValue(CONST_COL_AUDIT_TO_DATE, "AUDIT_TO_DATE")
   Call cls.SetValue(CONST_COL_CREATE_USER, "CREATE_USER")
   Call cls.SetValue(CONST_COL_CREATE_DATETIME, "CREATE_DATETIME")
   Call cls.SetValue(CONST_COL_UPDATE_USER, "UPDATE_USER")
   Call cls.SetValue(CONST_COL_UPDATE_DATETIME, "UPDATE_DATETIME")
   Call cls.SetValue(CONST_COL_AUDIT_PERIOD_ID, "AUDIT_PERIOD_ID")
   
   mArray.Clear
   For i = 0 To RowCount - 1
      pData(CONST_COL_SEQ) = i + 1
      
      pData(CONST_COL_BUDGET_YEAR) = cls.GetValue(CONST_COL_BUDGET_YEAR)
      pData(CONST_COL_AUDIT_FROM_DATE) = ThaiDate(cls.GetValue(CONST_COL_AUDIT_FROM_DATE))
      pData(CONST_COL_AUDIT_TO_DATE) = ThaiDate(cls.GetValue(CONST_COL_AUDIT_TO_DATE))
      pData(CONST_COL_CREATE_USER) = cls.GetValue(CONST_COL_CREATE_USER)
      pData(CONST_COL_CREATE_DATETIME) = ThaiDate(cls.GetValue(CONST_COL_CREATE_DATETIME))
      pData(CONST_COL_UPDATE_USER) = cls.GetValue(CONST_COL_UPDATE_USER)
      pData(CONST_COL_UPDATE_DATETIME) = ThaiDate(cls.GetValue(CONST_COL_UPDATE_DATETIME))
      pData(CONST_COL_AUDIT_PERIOD_ID) = cls.GetValue(CONST_COL_AUDIT_PERIOD_ID)
      
      If Not mArray.Add(pData) Then GoTo BEFORE_EXIT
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

