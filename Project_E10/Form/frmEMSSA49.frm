VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSSA49 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ค้นหาการตรวจสอบพัสดุคงคลังประจำปี"
   ClientHeight    =   4245
   ClientLeft      =   5670
   ClientTop       =   3045
   ClientWidth     =   5820
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4245
   ScaleWidth      =   5820
   StartUpPosition =   2  'CenterScreen
   Begin VB.ComboBox cboOrderBy 
      Height          =   315
      Left            =   495
      Style           =   2  'Dropdown List
      TabIndex        =   4
      Top             =   90
      Width           =   1815
   End
   Begin VB.CommandButton cmdSelect 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   75
      TabIndex        =   1
      Top             =   3735
      Width           =   1230
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   4530
      TabIndex        =   0
      Top             =   3720
      Width           =   1230
   End
   Begin GridEX20.GridEX grdData 
      Height          =   3180
      Left            =   75
      TabIndex        =   3
      Top             =   480
      Width           =   5685
      _ExtentX        =   10028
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
      FormatStylesCount=   7
      FormatStyle(1)  =   "frmEMSSA49.frx":0000
      FormatStyle(2)  =   "frmEMSSA49.frx":015C
      FormatStyle(3)  =   "frmEMSSA49.frx":020C
      FormatStyle(4)  =   "frmEMSSA49.frx":02C0
      FormatStyle(5)  =   "frmEMSSA49.frx":0398
      FormatStyle(6)  =   "frmEMSSA49.frx":0450
      FormatStyle(7)  =   "frmEMSSA49.frx":0530
      ImageCount      =   0
      PrinterProperties=   "frmEMSSA49.frx":0550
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
Attribute VB_Name = "frmEMSSA49"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI

Private Const MODULE_NAME = "frmEMSSA49"
Private Const TITLE_NAME = "ค้นหาการตรวจสอบวัสดุสำนักงานประจำปี"
Private Const SCREEN_ID = "EMSSA49"

Private iMode As Enum_ScrMode

Private Enum GCOL
   C_BUDGET_YEAR = 0
   
   C_AUDIT_START_DATE
   C_AUDIT_END_DATE
   C_CREATE_USER
   C_CREATE_DATETIME
   C_UPDATE_USER
   C_UPDATE_DATETIME
   
   C_OFFICE_MAT_AUDIT_ID
   C_ORG_ID
   
   C_COUNT
End Enum

Private mSelected As Boolean
Private mBudgetYear As String
Private mMatAuditID As String

Private mCArray As CgrdArray
Private mCGridEx As CGridEX

Public Property Get P_SELECTED() As Boolean
   P_SELECTED = mSelected
End Property

Public Property Get P_BUDGET_YEAR() As String
   P_BUDGET_YEAR = mBudgetYear
End Property

Public Property Get P_OFFICE_MAT_AUDIT_ID() As String
   P_OFFICE_MAT_AUDIT_ID = mMatAuditID
End Property

Public Property Get P_MARRAY() As CgrdArray
   Set P_MARRAY = mCArray
End Property

Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEx = New CGridEX
Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, True, True, True)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ปีงบประมาณ", 4, jgexAlignCenter)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่เริ่มทำการตรวจสอบ", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่สิ้นสุดการตรวจสอบ", 3, jgexAlignCenter)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้สร้าง", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่สร้าง", 3, jgexAlignCenter, , , False)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้ปรับปรุง", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ปรับปรุง", 3, jgexAlignCenter, , , False)
      
   m_TotalWidth = 22

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, GRID_ROW_HEADER_WIDTH)

   Call mCArray.init(GCOL.C_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)
   Call mCGridEx.Rebind

   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub InitCtrlProperty()
On Error GoTo ErrHandle
Dim i As Integer

   Call SetCtrlProperty(cboOrderBy, i)
   Call SetCtrlProperty(grdData, i)
   
   Call SetCtrlProperty(cmdSelect, i)
   Call SetCtrlProperty(cmdExit, i)
   
   cboOrderBy.Clear
   cboOrderBy.AddItem "ตามปีงบประมาณ"
   cboOrderBy.listindex = 0

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitCtrlProperty")
   Err.Raise gErrhandler.LastErrNo, "InitCtrlProperty", gErrhandler.LastErrMsg
End Sub

Private Function LoadData() As Boolean
On Error GoTo ErrHandle
Dim lngSout As Long
Dim lngSin As Long
Dim sServiceName As String

Dim RowCount As Long
Dim i As Long
Dim pData() As String
Dim cls As clsPipeData

Dim sOrderOption As String

LoadData = False

   sServiceName = "E10_LstYearAudit"

   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, lngSout, , , False) Then GoTo BEFORE_EXIT
   
   RowCount = val(SASDGetValue(gSaSc, lngSout, ROW_COUNT))
   
   ReDim pData(GCOL.C_COUNT) As String
   Set cls = New clsPipeData
   
   With cls
   
      Call .init(gSaSc, ColumnPipe, RowCount, GCOL.C_COUNT, lngSout)
      
      Call .SetValue(GCOL.C_BUDGET_YEAR, "BUDGET_YEAR")
      Call .SetValue(GCOL.C_AUDIT_START_DATE, "AUDIT_START_DATE")
      Call .SetValue(GCOL.C_AUDIT_END_DATE, "AUDIT_END_DATE")
      Call .SetValue(GCOL.C_CREATE_USER, "CREATE_USER")
      Call .SetValue(GCOL.C_CREATE_DATETIME, "CREATE_DATETIME")
      Call .SetValue(GCOL.C_UPDATE_USER, "UPDATE_USER")
      Call .SetValue(GCOL.C_UPDATE_DATETIME, "UPDATE_DATETIME")
      Call .SetValue(GCOL.C_OFFICE_MAT_AUDIT_ID, "OFFICE_MAT_AUDIT_ID")
      Call .SetValue(GCOL.C_ORG_ID, "ORG_ID")
      
      For i = 0 To RowCount - 1
         pData(GCOL.C_BUDGET_YEAR) = .GetValue(GCOL.C_BUDGET_YEAR)
         pData(GCOL.C_AUDIT_START_DATE) = ThaiDate(.GetValue(GCOL.C_AUDIT_START_DATE))
         pData(GCOL.C_AUDIT_END_DATE) = ThaiDate(.GetValue(GCOL.C_AUDIT_END_DATE))
         pData(GCOL.C_CREATE_USER) = .GetValue(GCOL.C_CREATE_USER)
         pData(GCOL.C_CREATE_DATETIME) = ThaiDate(.GetValue(GCOL.C_CREATE_DATETIME))
         pData(GCOL.C_UPDATE_USER) = .GetValue(GCOL.C_UPDATE_USER)
         pData(GCOL.C_UPDATE_DATETIME) = ThaiDate(.GetValue(GCOL.C_UPDATE_DATETIME))
         pData(GCOL.C_OFFICE_MAT_AUDIT_ID) = .GetValue(GCOL.C_OFFICE_MAT_AUDIT_ID)
         pData(GCOL.C_ORG_ID) = .GetValue(GCOL.C_ORG_ID)

         mCArray.Add pData
      Next i

   mCGridEx.Rebind
   
   End With
   
   Set cls = Nothing
   
LoadData = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub SetLocalMode(ScrMode As Enum_ScrMode)
On Error GoTo ErrHandle

   Select Case ScrMode
      Case Initial
         grdData.Enabled = False
         cmdSelect.Enabled = False
      Case Ready
         grdData.Enabled = True
         cmdSelect.Enabled = True
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   Err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle

   DoExit

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   mLock.init Me
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call InitForm_Style(Me, True, True, True)
   Call initGrid
   Call InitCtrlProperty
   
   Me.tag = SCREEN_ID
   Me.Caption = SetFormCaption(TITLE_NAME, SCREEN_ID)
   
   Call CenterForm(Me)
   
   mSelected = False
   
   iMode = Initial
   Call SetLocalMode(iMode)
   
   If Not LoadData Then GoTo BEFORE_EXIT

   iMode = Ready
   Call SetLocalMode(iMode)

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

   Set mCGridEx = Nothing
   Set mCArray = Nothing

   Set mLock = Nothing
   Set frmEMSSA49 = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub DoExit()
On Error GoTo ErrHandle

   Me.Hide

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   Err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Sub SelectData()
On Error GoTo ErrHandle

   If grdData.Row = 0 Then GoTo BEFORE_EXIT

   mMatAuditID = mCArray(grdData.Row, GCOL.C_OFFICE_MAT_AUDIT_ID)
   mBudgetYear = mCArray(grdData.Row, GCOL.C_BUDGET_YEAR)
   mSelected = True
   
   DoExit

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectData")
   Err.Raise gErrhandler.LastErrNo, "SelectData", gErrhandler.LastErrMsg
End Sub

Private Sub grdData_DblClick()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   SelectData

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

Private Sub cmdSelect_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   SelectData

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
