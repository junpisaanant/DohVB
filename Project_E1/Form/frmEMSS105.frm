VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS105 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7125
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11775
   LinkTopic       =   "Form1"
   ScaleHeight     =   7125
   ScaleWidth      =   11775
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   1530
      TabIndex        =   4
      Top             =   6650
      Width           =   1455
   End
   Begin VB.CommandButton cmdCompute 
      Caption         =   "คำนวณค่าเสื่อม"
      Height          =   375
      Left            =   0
      TabIndex        =   3
      Top             =   6650
      Width           =   1455
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10380
      TabIndex        =   5
      Top             =   6650
      Width           =   1335
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6675
      Left            =   0
      TabIndex        =   6
      Top             =   -90
      Width           =   11715
      Begin VB.ComboBox cboMonth 
         Height          =   315
         Left            =   5280
         Style           =   2  'Dropdown List
         TabIndex        =   1
         Top             =   300
         Width           =   1935
      End
      Begin EMS.SmartTextBox txtYear 
         Height          =   315
         Left            =   2820
         TabIndex        =   0
         Top             =   300
         Width           =   1035
         _ExtentX        =   1826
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
      Begin GridEX20.GridEX GridData 
         Height          =   5805
         Left            =   1305
         TabIndex        =   2
         Top             =   720
         Width           =   8505
         _ExtentX        =   15002
         _ExtentY        =   10239
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         PreviewRowLines =   3
         HeaderStyle     =   2
         MethodHoldFields=   -1  'True
         AllowEdit       =   0   'False
         GroupByBoxVisible=   0   'False
         DataMode        =   99
         ColumnHeaderHeight=   285
         IntProp1        =   0
         ColumnsCount    =   3
         Column(1)       =   "frmEMSS105.frx":0000
         Column(2)       =   "frmEMSS105.frx":0144
         Column(3)       =   "frmEMSS105.frx":0264
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmEMSS105.frx":03A8
         FormatStyle(2)  =   "frmEMSS105.frx":0488
         FormatStyle(3)  =   "frmEMSS105.frx":05E4
         FormatStyle(4)  =   "frmEMSS105.frx":0694
         FormatStyle(5)  =   "frmEMSS105.frx":0748
         FormatStyle(6)  =   "frmEMSS105.frx":0820
         ImageCount      =   0
         PrinterProperties=   "frmEMSS105.frx":08D8
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "เดือน"
         ForeColor       =   &H000000FF&
         Height          =   255
         Left            =   4440
         TabIndex        =   9
         Top             =   330
         Width           =   705
      End
      Begin VB.Label Label41 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "ปีงบประมาณ"
         ForeColor       =   &H000000FF&
         Height          =   255
         Left            =   1755
         TabIndex        =   7
         Top             =   360
         Width           =   1005
      End
   End
   Begin GridEX20.GridEX GridDetail 
      Height          =   1035
      Left            =   120
      TabIndex        =   8
      Top             =   7140
      Visible         =   0   'False
      Width           =   11355
      _ExtentX        =   20029
      _ExtentY        =   1826
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      PreviewRowLines =   3
      HeaderStyle     =   2
      MethodHoldFields=   -1  'True
      GroupByBoxVisible=   0   'False
      ColumnHeaderHeight=   285
      IntProp1        =   0
      ColumnsCount    =   13
      Column(1)       =   "frmEMSS105.frx":0AB0
      Column(2)       =   "frmEMSS105.frx":0C00
      Column(3)       =   "frmEMSS105.frx":0D00
      Column(4)       =   "frmEMSS105.frx":0DE0
      Column(5)       =   "frmEMSS105.frx":0ECC
      Column(6)       =   "frmEMSS105.frx":0FC0
      Column(7)       =   "frmEMSS105.frx":10B4
      Column(8)       =   "frmEMSS105.frx":11C4
      Column(9)       =   "frmEMSS105.frx":12B8
      Column(10)      =   "frmEMSS105.frx":13B4
      Column(11)      =   "frmEMSS105.frx":14C4
      Column(12)      =   "frmEMSS105.frx":15C4
      Column(13)      =   "frmEMSS105.frx":16C0
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS105.frx":17C4
      FormatStyle(2)  =   "frmEMSS105.frx":18A4
      FormatStyle(3)  =   "frmEMSS105.frx":1A00
      FormatStyle(4)  =   "frmEMSS105.frx":1AB0
      FormatStyle(5)  =   "frmEMSS105.frx":1B64
      FormatStyle(6)  =   "frmEMSS105.frx":1C3C
      ImageCount      =   0
      PrinterProperties=   "frmEMSS105.frx":1CF4
   End
End
Attribute VB_Name = "frmEMSS105"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS105"
Private Const SCREEN_ID = "EMSS105"
Private Const TITLE_NAME = "สรุปค่าเสื่อมราคาประจำเดือน"
Private mGridEX As CGridEX
Private mArray As CgrdArray
Private BUDGET_EQUIP_TYPE As String
Private org_center As String
Private mSCREEN_NO As String

Private Const CONST_COL_COUNT = 5
Private Const CONST_BUDGET_YEAR = 0
Private Const CONST_MONTH = 1
Private Const CONST_UPDATE_USER = 2
Private Const CONST_POST_ACC_DATE = 3
Private Const CONST_POST_ACC_MONTHLY_ID = 4


Private Const STATUS_YES As String = "ครบถ้วน"
Private Const STATUS_NO As String = "ไม่ครบถ้วน"
Private Const mCal_First As String = "N"
Private Const mCal_Again As String = "O"
Private Const mCal_Repeated As String = "R"

Private Sub cmdCompute_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim ErrCode As Long
   
   If Not MycmdCompute_Click Then GoTo BEFORE_EXIT
   
   If Not LoadData(ErrCode) Then GoTo BEFORE_EXIT
   
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCompute_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDelete_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim ErrCode As Long
   
   If GridData.ItemCount > 0 Then
      If MsgBox("ลบข้อมูล ค่าเสื่อมประจำเดือนหรือไม่", vbYesNo + vbQuestion, MSG_TITLE_QUESTION) = vbNo Then
         mLock.UnlockUI: If txtYear.enabled Then txtYear.SetFocus
         GoTo BEFORE_EXIT
      End If
      
      If Not DeleteData Then GoTo BEFORE_EXIT
   End If
   
   If Not LoadData(ErrCode) Then
      mGridEX.Rebind
      If GridData.ItemCount > 0 Then
         cmdDelete.enabled = cBoolTag(cmdDelete.tag)
      Else
         cmdDelete.enabled = False
      End If
      GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDelete_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle

   Unload Me
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub Form_Activate()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   frmMain.lblScreenName.Caption = TITLE_NAME
   frmMain.cStatusBar1.FormNo = SCREEN_ID
   If GridData.ItemCount > 0 Then
      cmdDelete.enabled = cBoolTag(cmdDelete.tag)
   Else
      cmdDelete.enabled = False
   End If
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Form_Activate")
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

   mSCREEN_NO = SCREEN_ID & "-" & gCurrBudgetEquipType
   Me.tag = mSCREEN_NO
   cmdCompute.tag = "COMPUTE"
   cmdDelete.tag = "DELETE"

   Set mGridEX = New CGridEX
   Set mArray = New CgrdArray

   Call InitForm_Style(Me, True, True, True)
   
   cmdCompute.enabled = cBoolTag(cmdCompute.tag)
   BUDGET_EQUIP_TYPE = gSelectBudget
   org_center = gUser.org_center

   Call LoadComboBudgetMonth(cboMonth)
   Call initGrid
   Call Check_LoadData
   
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

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set mGridEX = Nothing
   Set mArray = Nothing
   Set frmEMSS105 = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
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
   
   Call Grid_Init_Default(GridData, False, True, True)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ปีงบประมาณ", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เดือน", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้คำนวณ", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่คำนวณ", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "POST_ACC_MONTHLY_ID", 0, jgexAlignCenter, , , False)
   
   m_TotalWidth = 8

   Call CrateGrid(GridData, m_GXColumns, m_TotalWidth)
   
   Call mArray.init(CONST_COL_COUNT)
   Call mGridEX.InitObject(GridData, mArray, , False)

   mGridEX.ColumnFormat(CONST_BUDGET_YEAR + 1) = cfNone
   mGridEX.ColumnFormat(CONST_UPDATE_USER + 1) = cfNone
   mGridEX.ColumnFormat(CONST_POST_ACC_DATE + 1) = cfNone
   mGridEX.ColumnFormat(CONST_MONTH + 1) = cfNone

   mGridEX.AutoSortColumn = False
   mGridEX.NotColumnResize = True


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub
Private Function LoadData(ByRef ErrCode As Long) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim pData() As String
Dim sStatus As String
Dim cls As clsPipeData
Dim i As Long
   LoadData = False

   mGridEX.DataClear
   mArray.Clear
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", BUDGET_EQUIP_TYPE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CENTER", org_center) Then GoTo BEFORE_EXIT '   If Not SASDAddVar(gSASc, pSASD, "EQ_MODEL_CODE_LIKE", aCode_Like) Then Call MsgBox("SASD AddVar Fail [EQ_MODEL_CODE]", vbCritical, "Error"): GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "E1_LstSumMonthlyEqDeprec", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_Get(gSaSc, rcode, ErrCode, , False) Then GoTo BEFORE_EXIT

   sData = gSaSc.SASDGetValue(rcode, "ROW_COUNT")
   Rowcount = val(sData)
   Set cls = New clsPipeData
   If Not cls.init(gSaSc, ColumnPipe, Rowcount, CONST_COL_COUNT, rcode) Then GoTo BEFORE_EXIT
   Call cls.SetValue(CONST_BUDGET_YEAR, "BUDGET_YEAR")
   Call cls.SetValue(CONST_MONTH, "MONTH")
   Call cls.SetValue(CONST_UPDATE_USER, "UPDATE_USER")
   Call cls.SetValue(CONST_POST_ACC_DATE, "POST_ACC_DATE")
   Call cls.SetValue(CONST_POST_ACC_MONTHLY_ID, "POST_ACC_MONTHLY_ID")

   ReDim pData(CONST_COL_COUNT - 1) As String

   For i = 0 To Rowcount - 1
      pData(CONST_BUDGET_YEAR) = cls.GetValue(CONST_BUDGET_YEAR)
      pData(CONST_UPDATE_USER) = cls.GetValue(CONST_UPDATE_USER)
      pData(CONST_POST_ACC_DATE) = ThaiDate(cls.GetValue(CONST_POST_ACC_DATE))
      pData(CONST_MONTH) = LongMonthTH(val(cls.GetValue(CONST_MONTH)))
      pData(CONST_POST_ACC_MONTHLY_ID) = cls.GetValue(CONST_POST_ACC_MONTHLY_ID)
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
Private Sub GridData_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle

   
   If Not mArray Is Nothing Then
      If mArray.ItemCount > 0 Then
         txtYear.Text = mArray(GridData.RowIndex(GridData.row), CONST_BUDGET_YEAR)
      End If
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "GridData_RowColChange")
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
Private Function Validate_Data() As Boolean
On Error GoTo ErrHandle

   Validate_Data = False

    If Trim$(txtYear.Text) = "" Then 'ปี
      Call GetResMsg(0, GetMsg(Missing_Data, Label41.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtYear.enabled Then txtYear.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not IsNumeric(txtYear.Text) Or Len(txtYear.Text) <> 4 Or val(txtYear.Text) < 2400 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, Label41.Caption, " [YYYY]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtYear.enabled Then txtYear.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If cboMonth.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "เดือน", "โปรดระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboMonth.enabled Then cboMonth.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   Validate_Data = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Data")
   Err.Raise gErrhandler.LastErrNo, "Validate_Data", gErrhandler.LastErrMsg
End Function

Private Sub txtYear_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
Dim lRow As Long
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If KeyCode = 13 Then
      If mArray.ItemCount = 0 Then KeyCode = 0: GoTo BEFORE_EXIT
      lRow = mArray.FindPattern(0, txtYear.Text)
      If lRow = 0 Then
         mLock.UnlockUI: If txtYear.enabled Then txtYear.SetFocus
      Else
         GridData.row = lRow
         SendKeys "{TAB}"
      End If
      KeyCode = 0
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Function MyDeleteClick() As Boolean
On Error GoTo ErrHandle

   If MsgBox("ยืนยันการลบคำนวณค่าเสื่อมประจำเดือนหรือไม่", vbYesNo + vbQuestion, MSG_TITLE_QUESTION) = vbNo Then
      mLock.UnlockUI: If txtYear.enabled Then txtYear.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Not DeleteData Then GoTo BEFORE_EXIT
   Call Check_LoadData
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MyDeleteClick")
   Err.Raise gErrhandler.LastErrNo, "MyDeleteClick", gErrhandler.LastErrMsg
End Function
Private Function MycmdCompute_Click() As Boolean
On Error GoTo ErrHandle
Dim sDetail As String

   MycmdCompute_Click = False
   
   If Not Validate_Data Then GoTo BEFORE_EXIT

   If MsgBox("ยืนยันการคำนวณค่าเสื่อมประจำเดือนหรือไม่", vbYesNo + vbQuestion, MSG_TITLE_QUESTION) = vbNo Then
      mLock.UnlockUI: If txtYear.enabled Then txtYear.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Not Data_Compute Then GoTo BEFORE_EXIT
   Call Check_LoadData

   MycmdCompute_Click = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MycmdCompute_Click")
   Err.Raise gErrhandler.LastErrNo, "MycmdCompute_Click", gErrhandler.LastErrMsg
End Function
Private Function Data_Compute() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim pMsgDetail  As String
Dim pMsg As String
Dim pCode As String
Dim sBUDGET_YEAR As String
Dim sMonth As String
Dim sYear As String
   Data_Compute = False
   
   
   sBUDGET_YEAR = Trim$(txtYear.Text)
   Call GetIndexOfCboBudgetMonth(cboMonth, sMonth)
   sYear = GetBDYearOfBudgetYear(sMonth, sBUDGET_YEAR)
   
   pSASD = gSaSc.SASDAlloc

   'Input Data
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sBUDGET_YEAR) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "MONTH", sMonth) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "YEAR", sYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "E1_SumMonthlyEqDeprec", pSASD, rcode, 1200, Run_Data_Fail) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_Update(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
Data_Compute = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "Data_Compute")
   Err.Raise gErrhandler.LastErrNo, "Data_Compute", gErrhandler.LastErrMsg
End Function
'
'Private Function DeleteData() As Boolean
'On Error GoTo ErrHandle
'Dim pSASD As Long
'Dim rcode As Long
'Dim sData As String
'Dim pMsg As String
'Dim pCode As String
'Dim lRow As Long
'Dim sMonthlyId As String
'   DeleteData = False
'
'
'   sMonthlyId = mArray(GridData.row, CONST_POST_ACC_MONTHLY_ID)
'
'   pSASD = gSaSc.SASDAlloc
'
'   'Input Data
'   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
'   If Not SASDAddVar(gSaSc, pSASD, "POST_ACC_MONTHLY_ID", sMonthlyId) Then GoTo BEFORE_EXIT
'   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
'
'   If Not CallService(gSaSc, "E1_DelSumMonthlyEqDeprec", pSASD, rcode, 1200, Run_Data_Fail) Then GoTo BEFORE_EXIT
'
'   If Not SASDShow_Return_Update(gSaSc, rcode) Then GoTo BEFORE_EXIT
'
'DeleteData = True
'
'BEFORE_EXIT:
'   Call CallSASDFree(gSaSc, pSASD, rcode)
'   Exit Function
'ErrHandle:
'   Call CallSASDFree(gSaSc, pSASD, rcode)
'   Call gErrhandler.LogError(MODULE_NAME, "DeleteData")
'   Err.Raise gErrhandler.LastErrNo, "DeleteData", gErrhandler.LastErrMsg
'End Function

Private Function DeleteData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim pMsg As String
Dim pCode As String
Dim lRow As Long
Dim sPostAccMonthlyId As String
Dim sBudgetYear As String
Dim sPostAccDate As String

   DeleteData = False
   
   sPostAccMonthlyId = mArray(GridData.row, CONST_POST_ACC_MONTHLY_ID)
   sBudgetYear = mArray(GridData.row, CONST_BUDGET_YEAR)
   sPostAccDate = DateDMY2YMD(mArray(GridData.row, CONST_POST_ACC_DATE))

   pSASD = gSaSc.SASDAlloc

   'Input Data
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", "1") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "POST_ACC_DATE", sPostAccDate) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "POST_ACC_MONTHLY_ID", sPostAccMonthlyId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "INTANGIBLE_FLAG", "N") Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSaSc, "A4_DelPostAccMonthly", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Delete(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
DeleteData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "DeleteData")
   Err.Raise gErrhandler.LastErrNo, "DeleteData", gErrhandler.LastErrMsg
End Function

Private Sub Check_LoadData()
On Error GoTo ErrHandle
Dim ErrCode As Long

   If Not LoadData(ErrCode) Then
      cmdDelete.enabled = False
      GoTo BEFORE_EXIT
   End If
   cmdDelete.enabled = cBoolTag(cmdDelete.tag)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Check_LoadData")
   Err.Raise gErrhandler.LastErrNo, "Check_LoadData", gErrhandler.LastErrMsg
End Sub
