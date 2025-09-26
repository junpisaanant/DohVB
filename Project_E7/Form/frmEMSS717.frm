VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS717 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ค้นหาสรุปวัสดุประจำงวด"
   ClientHeight    =   4665
   ClientLeft      =   4725
   ClientTop       =   3015
   ClientWidth     =   6150
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4665
   ScaleWidth      =   6150
   StartUpPosition =   2  'CenterScreen
   Begin VB.ComboBox cboSort 
      Height          =   315
      Left            =   555
      Style           =   2  'Dropdown List
      TabIndex        =   3
      Top             =   90
      Width           =   1815
   End
   Begin VB.CommandButton cmdChoose 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   60
      TabIndex        =   1
      Top             =   4220
      Width           =   1230
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   4855
      TabIndex        =   0
      Top             =   4220
      Width           =   1230
   End
   Begin GridEX20.GridEX GridPolice 
      Height          =   3750
      Left            =   75
      TabIndex        =   4
      Top             =   450
      Width           =   6030
      _ExtentX        =   10636
      _ExtentY        =   6615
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
      ColumnsCount    =   3
      Column(1)       =   "frmEMSS717.frx":0000
      Column(2)       =   "frmEMSS717.frx":014C
      Column(3)       =   "frmEMSS717.frx":0290
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS717.frx":03B4
      FormatStyle(2)  =   "frmEMSS717.frx":0510
      FormatStyle(3)  =   "frmEMSS717.frx":05C0
      FormatStyle(4)  =   "frmEMSS717.frx":0674
      FormatStyle(5)  =   "frmEMSS717.frx":074C
      FormatStyle(6)  =   "frmEMSS717.frx":0804
      ImageCount      =   0
      PrinterProperties=   "frmEMSS717.frx":08E4
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "เรียง"
      Height          =   195
      Left            =   135
      TabIndex        =   2
      Top             =   135
      Width           =   345
   End
End
Attribute VB_Name = "frmEMSS717"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public mLogin As Boolean

Private mLock As clsLockUI
Private mAgrd As CgrdArray
Private mGrdEx As CGridEX

Private Const MODULE_NAME = "frmEMSS717"
Private Const FORM_TITLE = "ค้นหาสรุปวัสดุประจำงวดทั้งหมด"

Private Const C_Column = 10
Private Const C_BUDGET_YEAR = 0
Private Const C_PAYMENT_PERIOD = 1
Private Const C_REMARK = 2
Private Const C_PART_SUM_ID = 3
Private Const C_ORG_ID = 4
Private Const C_BUDGET_TYPE = 5
Private Const C_CREATE_USER = 6
Private Const C_CREATE_DATETIME = 7
Private Const C_UPDATE_USER = 8
Private Const C_UPDATE_DATETIME = 9

Private Const CS_PART_SUM_ID = 0
Private Const CS_ORG_ID = 1
Private Const CS_BUDGET_TYPE = 2
Private Const CS_BUDGET_YEAR = 3
Private Const CS_PAYMENT_PERIOD = 4
Private Const CS_CREATE_USER = 5
Private Const CS_CREATE_DATETIME = 6
Private Const CS_UPDATE_USER = 7
Private Const CS_UPDATE_DATETIME = 8

Private Const SCREEN_ID = "EMSS717"
Private mSelect As Boolean
Private mBudgetYear As String
Private mPaymentPeriod As String
Private mSERVICE_OPTION As String

Public Property Get BUDGET_YEAR() As String
   BUDGET_YEAR = mBudgetYear
End Property

Public Property Get PAYMENT_PERIOD() As String
   PAYMENT_PERIOD = mPaymentPeriod
End Property

Public Property Get Selected() As Boolean
   Selected = mSelect
End Property
Public Property Get LoadSuccess() As Boolean
   Dim pErrCode As Long
   LoadSuccess = E7_LstSummary(pErrCode)
End Property

Private Function E7_LstSummary(ByRef Errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim pData(0 To C_Column - 1) As String
Dim pData2() As String
Dim i As Long
Dim blnCondition As Boolean
Dim lngRowCount As Long, lngColCount As Long
Dim pServiceName As String
E7_LstSummary = False
blnCondition = False
pSASD = gSASc.SASDAlloc
If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
If mSERVICE_OPTION = "1" Then
   If Not SASDAddVar(gSASc, pSASD, "SERVICE_OPTION", mSERVICE_OPTION) Then GoTo BEFORE_EXIT
Else
   If Not SASDAddVar(gSASc, pSASD, "SERVICE_OPTION", "0") Then GoTo BEFORE_EXIT
End If
If Not SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", gCurrBudgetType) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
pServiceName = "E7_LstSummary"

'rcode = gSASc.CallService(pServiceName, pSASD, 60)
'If rcode <= 0 Then
'   Call GetResMsg(ERR_CODE_LOAD_FAIL, , pServiceName & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'   GoTo BEFORE_EXIT
'End If
If Not CallService(gSASc, "E7_LstSummary", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

If Not SASDShow_Return_Get(gSASc, rcode) Then GoTo BEFORE_EXIT

'Output Data
lngRowCount = SASDGetValue(gSASc, rcode, ROW_COUNT)
lngColCount = SASDGetValue(gSASc, rcode, COL_COUNT)

mAgrd.Clear
For i = 0 To lngRowCount - 1
   pData2() = Split(SASDGetValue_Array(gSASc, rcode, "RECORD", i), "|")
   pData(C_BUDGET_YEAR) = pData2(CS_BUDGET_YEAR)
   pData(C_PAYMENT_PERIOD) = pData2(CS_PAYMENT_PERIOD)
   pData(C_REMARK) = ""
   pData(C_PART_SUM_ID) = pData2(CS_PART_SUM_ID)
   pData(C_ORG_ID) = pData2(CS_ORG_ID)
   pData(C_BUDGET_TYPE) = pData2(CS_BUDGET_TYPE)
   pData(C_CREATE_USER) = pData2(CS_CREATE_USER)
   pData(C_CREATE_DATETIME) = pData2(CS_CREATE_DATETIME)
   pData(C_UPDATE_USER) = pData2(CS_UPDATE_USER)
   pData(C_UPDATE_DATETIME) = pData2(CS_UPDATE_DATETIME)
   mAgrd.Add pData
Next i

mGrdEx.Rebind
E7_LstSummary = True

If mAgrd.ItemCount <= 0 Then
   cmdChoose.Enabled = False
   GridPolice.Enabled = False
End If

Call gSASc.SASDFree(pSASD)

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "E7_LstSummary")
   Err.Raise gErrhandler.LastErrNo, "E7_LstSummary", gErrhandler.LastErrMsg
End Function

Private Sub cboSort_Click()
On Error GoTo ErrHandle
Dim pErrCode As Long
   mSERVICE_OPTION = CStr(cboSort.ListIndex)
   Call E7_LstSummary(pErrCode)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboSort_click")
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
   mSelect = True
   mBudgetYear = mAgrd.data(GridPolice.Row, C_BUDGET_YEAR)
   mPaymentPeriod = mAgrd.data(GridPolice.Row, C_PAYMENT_PERIOD)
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

Private Sub cmdClose_Click()
   
   Unload Me
   
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle

   mSelect = False
   Set mLock = New clsLockUI
'   Set mAgrd = New CgrdArray
'   Set mGrdEx = New CGridEX
   Call InitForm_Style(Me, True, True)
   
'   Call mAgrd.Init(C_Column)
'   Call mGrdEx.InitObject(GridPolice, mAgrd)
   Call InitGrid
   
   Me.Caption = FORM_TITLE & " [" & SCREEN_ID & "]"
   Call AddItem
   cboSort.ListIndex = 0
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub AddItem()
   
   cboSort.AddItem ("ตามปีงบประมาณ")
   cboSort.AddItem ("ตามประจำงวด")
   
End Sub

Private Sub Form_Unload(Cancel As Integer)
   Set mLock = Nothing
   Set mAgrd = Nothing
   Set mGrdEx = Nothing
   Set frmEMSS717 = Nothing
End Sub

Private Sub GridPolice_DblClick()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   mSelect = True
   mBudgetYear = mAgrd.data(GridPolice.Row, C_BUDGET_YEAR)
   mPaymentPeriod = mAgrd.data(GridPolice.Row, C_PAYMENT_PERIOD)
   Unload Me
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



Private Sub InitGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mGrdEx = New CGridEX
Set mAgrd = New CgrdArray

   Call Grid_Init_Default(GridPolice, True, True, True)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ปีงบประมาณ", 5, jgexAlignLeft) 'C_BUDGET_YEAR
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประจำงวด", 3, jgexAlignRight) 'C_PAYMENT_PERIOD
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False) 'C_REMARK
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False) 'C_PART_SUM_ID
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False) 'C_ORG_ID
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False) 'C_BUDGET_TYPE
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้ปรับปรุง", 6, jgexAlignLeft) 'C_CREATE_USER
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False) 'C_CREATE_DATETIME
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้สร้าง", 6, jgexAlignLeft) 'C_UPDATE_USER
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False) 'C_UPDATE_DATETIME
      
   m_TotalWidth = 20

   Call CrateGrid(GridPolice, m_GXColumns, m_TotalWidth)

   Call mAgrd.Init(C_Column)
   Call mGrdEx.InitObject(GridPolice, mAgrd, , False)
   Call mGrdEx.Rebind

   mGrdEx.AutoSortColumn = False
   mGrdEx.NotColumnResize = True

   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
