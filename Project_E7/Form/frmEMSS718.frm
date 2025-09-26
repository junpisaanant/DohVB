VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS718 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ค้นหาการตรวจสอบพัสดุคงคลังประจำปี"
   ClientHeight    =   4095
   ClientLeft      =   5670
   ClientTop       =   3045
   ClientWidth     =   4830
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4095
   ScaleWidth      =   4830
   StartUpPosition =   2  'CenterScreen
   Begin VB.ComboBox cboSort 
      Height          =   315
      Left            =   495
      TabIndex        =   4
      Top             =   90
      Width           =   1815
   End
   Begin VB.CommandButton cmdChoose 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   60
      TabIndex        =   1
      Top             =   3675
      Width           =   1230
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   3555
      TabIndex        =   0
      Top             =   3675
      Width           =   1230
   End
   Begin GridEX20.GridEX GridPolice 
      Height          =   3175
      Left            =   75
      TabIndex        =   3
      Top             =   480
      Width           =   4725
      _ExtentX        =   8334
      _ExtentY        =   5609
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
      ColumnsCount    =   2
      Column(1)       =   "frmEMSS718.frx":0000
      Column(2)       =   "frmEMSS718.frx":014C
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS718.frx":0270
      FormatStyle(2)  =   "frmEMSS718.frx":03CC
      FormatStyle(3)  =   "frmEMSS718.frx":047C
      FormatStyle(4)  =   "frmEMSS718.frx":0530
      FormatStyle(5)  =   "frmEMSS718.frx":0608
      FormatStyle(6)  =   "frmEMSS718.frx":06C0
      ImageCount      =   0
      PrinterProperties=   "frmEMSS718.frx":07A0
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "เรียง"
      Height          =   195
      Left            =   75
      TabIndex        =   2
      Top             =   135
      Width           =   345
   End
End
Attribute VB_Name = "frmEMSS718"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public mLogin As Boolean

Private mLock As clsLockUI
Private mAgrd As CgrdArray
Private mGrdEx As CGridEX

Private Const MODULE_NAME = "frmEMSS718"
Private Const FORM_TITLE = "ค้นหาการตรวจสอบพัสดุคงคลังประจำปี"
Private Const SCREEN_ID = "EMSS718"

Private Const C_Column = 9
Private Const C_BUDGET_YEAR = 0
Private Const C_REMARK = 1
Private Const C_PART_AUDIT_ID = 2
Private Const C_ORG_ID = 3
Private Const C_BUDGET_TYPE = 4
Private Const C_CREATE_USER = 5
Private Const C_CREATE_DATETIME = 6
Private Const C_UPDATE_USER = 7
Private Const C_UPDATE_DATETIME = 8

Private Const CS_PART_AUDIT_ID = 0
Private Const CS_ORG_ID = 1
Private Const CS_BUDGET_TYPE = 2
Private Const CS_BUDGET_YEAR = 3
Private Const CS_CREATE_USER = 4
Private Const CS_CREATE_DATETIME = 5
Private Const CS_UPDATE_USER = 6
Private Const CS_UPDATE_DATETIME = 7
Private mSelect As Boolean
Private mBudgetYear As String
Public Property Get BUDGET_YEAR() As String
   BUDGET_YEAR = mBudgetYear
End Property

Public Property Get PART_AUDIT_ID() As String
   PART_AUDIT_ID = mAgrd.data(GridPolice.Row, C_PART_AUDIT_ID)
End Property

Public Property Get Selected() As Boolean
   Selected = mSelect
End Property
Public Property Get LoadSuccess() As Boolean
   Dim pErrCode As Long
   LoadSuccess = E7_LstYearEnd(pErrCode)
End Property

Private Function E7_LstYearEnd(ByRef Errcode As Long) As Boolean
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
E7_LstYearEnd = False
blnCondition = False
pSASD = gSASc.SASDAlloc
If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

If Not SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", gCurrBudgetType) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
pServiceName = "E7_LstYearEnd"

'rcode = gSASc.CallService(pServiceName, pSASD, 60)
'If rcode <= 0 Then
'   Call GetResMsg(ERR_CODE_LOAD_FAIL, , pServiceName & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'   GoTo BEFORE_EXIT
'End If
If Not CallService(gSASc, "E7_LstYearEnd", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

If Not SASDShow_Return_Get(gSASc, rcode) Then GoTo BEFORE_EXIT

'Output Data
lngRowCount = SASDGetValue(gSASc, rcode, ROW_COUNT)
lngColCount = SASDGetValue(gSASc, rcode, COL_COUNT)

mAgrd.Clear
For i = 0 To lngRowCount - 1
   pData2() = Split(SASDGetValue_Array(gSASc, rcode, "RECORD", i), "|")
   pData(C_BUDGET_YEAR) = pData2(CS_BUDGET_YEAR)
   pData(C_REMARK) = ""
   pData(C_ORG_ID) = pData2(CS_ORG_ID)
   pData(C_PART_AUDIT_ID) = pData2(CS_PART_AUDIT_ID)
   pData(C_BUDGET_TYPE) = pData2(CS_BUDGET_TYPE)
   pData(C_CREATE_USER) = pData2(CS_CREATE_USER)
   pData(C_CREATE_DATETIME) = pData2(CS_CREATE_DATETIME)
   pData(C_UPDATE_USER) = pData2(CS_UPDATE_USER)
   pData(C_UPDATE_DATETIME) = pData2(CS_UPDATE_DATETIME)
   Call mAgrd.Add(pData())
Next i

mGrdEx.Rebind
E7_LstYearEnd = True

If mAgrd.ItemCount <= 0 Then
   cmdChoose.Enabled = False
   GridPolice.Enabled = False
End If

Call gSASc.SASDFree(pSASD)



BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "E7_LstYearEnd")
   Err.Raise gErrhandler.LastErrNo, "E7_LstYearEnd", gErrhandler.LastErrMsg
End Function

Private Sub cmdChoose_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If GridPolice.ItemCount = 0 Then
      GoTo BEFORE_EXIT
   End If
   
   
   mSelect = True
   mBudgetYear = mAgrd.data(GridPolice.Row, C_BUDGET_YEAR)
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
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   
   Unload Me
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdClose_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
   mSelect = False
   Set mLock = New clsLockUI
'   Set mAgrd = New CgrdArray
'   Set mGrdEx = New CGridEX
   Call InitForm_Style(Me, True, True)
   Call InitGrid
'   Call mAgrd.Init(C_Column)
'   Call mGrdEx.InitObject(GridPolice, mAgrd)
   
   Me.Caption = FORM_TITLE & " [" & SCREEN_ID & "]"
   Call AddItem
   cboSort.ListIndex = 0
   mAgrd.Clear
   mGrdEx.Rebind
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
On Error GoTo ErrHandle
   
   cboSort.AddItem ("ตามปีงบประมาณ")
   'cboSort.AddItem ("ตามประจำงวด")
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddItem")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Unload(Cancel As Integer)
   Set mLock = Nothing
   Set mAgrd = Nothing
   Set mGrdEx = Nothing
   Set frmEMSS718 = Nothing
End Sub

Private Sub GridPolice_DblClick()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   mBudgetYear = mAgrd.data(GridPolice.Row, C_BUDGET_YEAR)
   mSelect = True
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
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ปีงบประมาณ", 4, jgexAlignLeft) 'C_BUDGET_YEAR
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False) 'C_REMARK
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False) 'C_PART_SUM_ID
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False) 'C_ORG_ID
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False) 'C_BUDGET_TYPE
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้ปรับปรุง", 6, jgexAlignLeft) 'C_CREATE_USER
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False) 'C_CREATE_DATETIME
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้สร้าง", 6, jgexAlignLeft) 'C_UPDATE_USER
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False) 'C_UPDATE_DATETIME
      
   m_TotalWidth = 16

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

