VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSSA48 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   5865
   ClientLeft      =   2985
   ClientTop       =   2220
   ClientWidth     =   8520
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5865
   ScaleWidth      =   8520
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   795
      Left            =   90
      TabIndex        =   3
      Top             =   90
      Width           =   8340
      Begin VB.ComboBox cboSortBy 
         Height          =   315
         Left            =   960
         Style           =   2  'Dropdown List
         TabIndex        =   5
         Top             =   300
         Width           =   2415
      End
      Begin VB.Label lblOrderOptioin 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000009&
         BackStyle       =   0  'Transparent
         Caption         =   "เรียงตาม"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   255
         TabIndex        =   4
         Top             =   360
         Width           =   630
      End
   End
   Begin VB.CommandButton cmdSelect 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   90
      TabIndex        =   1
      Top             =   5415
      Width           =   1230
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   7200
      TabIndex        =   2
      Top             =   5415
      Width           =   1230
   End
   Begin GridEX20.GridEX grdData 
      Height          =   4380
      Left            =   90
      TabIndex        =   0
      Top             =   945
      Width           =   8340
      _ExtentX        =   14711
      _ExtentY        =   7726
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      HideSelection   =   2
      HeaderStyle     =   3
      MethodHoldFields=   -1  'True
      AllowColumnDrag =   0   'False
      AllowEdit       =   0   'False
      BorderStyle     =   2
      GroupByBoxVisible=   0   'False
      RowHeaders      =   -1  'True
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      FormatStylesCount=   7
      FormatStyle(1)  =   "frmEMSSA48.frx":0000
      FormatStyle(2)  =   "frmEMSSA48.frx":015C
      FormatStyle(3)  =   "frmEMSSA48.frx":020C
      FormatStyle(4)  =   "frmEMSSA48.frx":02C0
      FormatStyle(5)  =   "frmEMSSA48.frx":0398
      FormatStyle(6)  =   "frmEMSSA48.frx":0450
      FormatStyle(7)  =   "frmEMSSA48.frx":0530
      ImageCount      =   0
      PrinterProperties=   "frmEMSSA48.frx":0550
   End
End
Attribute VB_Name = "frmEMSSA48"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME As String = "frmEMSSA48"
Private Const TITLE_NAME As String = "ค้นหาสรุปวัสดุสำนักงานประจำงวด"
Private Const SCREEN_ID As String = "EMSSA48"

Private iMode As Enum_ScrMode

Private Enum GCOL
   C_BUDGET_YEAR = 0
   C_PAYMENT_PERIOD
   C_CREATE_USER
   C_UPDATE_USER
   
   C_CREATE_DATETIME
   C_UPDATE_DATETIME
   
   C_OFFICE_MAT_SUM_ID
   C_ORG_ID
   
   C_COUNT
End Enum

Private mSelected As Boolean
Private mOfficeMatSumID As String

Private mBudgetYear As String
Private mPaymentPeriod As String

Private mCArray As CgrdArray
Private mCGridEx As CGridEX

Public Property Get P_SELECTED() As Boolean
   P_SELECTED = mSelected
End Property

Public Property Get P_BUDGET_YEAR() As String
   P_BUDGET_YEAR = mBudgetYear
End Property

Public Property Get P_PAYMENT_PERIOD() As String
   P_PAYMENT_PERIOD = mPaymentPeriod
End Property

Public Property Get P_OFFICE_MAT_SUM_ID() As String
   P_OFFICE_MAT_SUM_ID = mOfficeMatSumID
End Property

Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEx = New CGridEX
Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, True, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ปีงบประมาณ", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประจำงวด", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้ปรับปรุง", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้สร้าง", 3, jgexAlignLeft)

   m_TotalWidth = 11

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   Call mCArray.init(GCOL.C_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)

   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True

BEFORE_EXIT:
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
    Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub InitCtrlProperty()
On Error GoTo ErrHandle
Dim i As Integer

   Call SetCtrlProperty(cboSortBy, i)
   
   Call SetCtrlProperty(grdData, i)
   
   Call SetCtrlProperty(cmdSelect, i)
   Call SetCtrlProperty(cmdExit, i)
   
   cboSortBy.Clear
   cboSortBy.AddItem "ปีงบประมาณ"
   cboSortBy.AddItem "งวด"
   cboSortBy.listindex = 0

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitCtrlProperty")
   Err.Raise gErrhandler.LastErrNo, "InitCtrlProperty", gErrhandler.LastErrMsg
End Sub

Private Sub SetLocalMode(ScrMode As Enum_ScrMode)
On Error GoTo ErrHandle

   Select Case ScrMode
      Case Initial
         grdData.Enabled = False
         cmdSelect.Enabled = False
      Case Ready
         grdData.Enabled = True
         cmdSelect.Enabled = True
         
         mLock.UnlockUI
         If grdData.Visible And grdData.Enabled Then
            grdData.SetFocus
         End If
   End Select
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   Err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Function LoadData(Optional bShowMsg As Boolean = True) As Boolean
On Error GoTo ErrHandle
Dim lngSin As Long
Dim lngSout As Long
Dim sServiceName As String

Dim i As Integer
Dim RowCount As Long
Dim cls As clsPipeData
Dim pData() As String

Dim sOrderOption As String

LoadData = False

   mCArray.Clear
   
   sServiceName = "E10_LstSummary"
   sOrderOption = cboSortBy.listindex + 1

   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "ORDER_OPTION", sOrderOption) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, lngSout, , , bShowMsg) Then GoTo BEFORE_EXIT
   
   RowCount = SASDGetValue(gSaSc, lngSout, ROW_COUNT)
   ReDim pData(GCOL.C_COUNT) As String
   Set cls = New clsPipeData
   
   With cls
   
      Call .init(gSaSc, ColumnPipe, RowCount, GCOL.C_COUNT, lngSout)
      
      Call .SetValue(GCOL.C_BUDGET_YEAR, "BUDGET_YEAR")
      Call .SetValue(GCOL.C_PAYMENT_PERIOD, "PAYMENT_PERIOD")
      Call .SetValue(GCOL.C_CREATE_USER, "CREATE_USER")
      Call .SetValue(GCOL.C_UPDATE_USER, "UPDATE_USER")
      
      Call .SetValue(GCOL.C_CREATE_DATETIME, "CREATE_DATETIME")
      Call .SetValue(GCOL.C_UPDATE_DATETIME, "UPDATE_DATETIME")
      
      Call .SetValue(GCOL.C_OFFICE_MAT_SUM_ID, "OFFICE_MAT_SUM_ID")
      Call .SetValue(GCOL.C_ORG_ID, "ORG_ID")
      
      For i = 0 To RowCount - 1
         
         pData(GCOL.C_BUDGET_YEAR) = .GetValue(GCOL.C_BUDGET_YEAR)
         pData(GCOL.C_PAYMENT_PERIOD) = .GetValue(GCOL.C_PAYMENT_PERIOD)
         pData(GCOL.C_CREATE_USER) = .GetValue(GCOL.C_CREATE_USER)
         pData(GCOL.C_CREATE_DATETIME) = .GetValue(GCOL.C_CREATE_DATETIME)
         pData(GCOL.C_UPDATE_USER) = .GetValue(GCOL.C_UPDATE_USER)
         pData(GCOL.C_UPDATE_DATETIME) = .GetValue(GCOL.C_UPDATE_DATETIME)
         
         pData(GCOL.C_OFFICE_MAT_SUM_ID) = .GetValue(GCOL.C_OFFICE_MAT_SUM_ID)
         pData(GCOL.C_ORG_ID) = .GetValue(GCOL.C_ORG_ID)
         
         mCArray.Add pData
      Next i
   End With
   
LoadData = True

BEFORE_EXIT:
   mCGridEx.Rebind
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub ClearGrid()
On Error GoTo ErrHandle

   If mCArray.ItemCount = 0 Then GoTo BEFORE_EXIT
   
   mCArray.Clear
   mCGridEx.Rebind
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   Err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Sub

Private Sub OnCboSortBy()
On Error GoTo ErrHandle

'   Call ClearGrid
   
   iMode = Initial
   Call SetLocalMode(iMode)
   
   If Not LoadData(False) Then GoTo BEFORE_EXIT
   
   iMode = Ready
   Call SetLocalMode(iMode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OnCboSortBy")
   Err.Raise gErrhandler.LastErrNo, "OnCboSortBy", gErrhandler.LastErrMsg
End Sub

Private Sub cboSortBy_Change()
On Error GoTo ErrHandle

   OnCboSortBy

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboSortBy_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboSortBy_Click()
On Error GoTo ErrHandle

   OnCboSortBy
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboSortBy_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdClearCon_Click()
On Error GoTo ErrHandle

   ClearGrid
   
   cboSortBy.listindex = 0
   
   iMode = Initial
   Call SetLocalMode(iMode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdClearCon_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle

   Call DoExit

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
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
   
   Call ClearGrid
   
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
   Call gErrhandler.LogError(MODULE_NAME, "cmdSearch_Click")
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
   Set mCArray = New CgrdArray
   Set mCGridEx = New CGridEX
   
   Me.tag = SCREEN_ID
   Me.Caption = SetFormCaption(TITLE_NAME, SCREEN_ID)
   
   Call InitForm_Style(Me, True, True, True)
   Call initGrid
   Call InitCtrlProperty
   
   Call CenterForm(Me)
   
   iMode = Initial
   Call SetLocalMode(iMode)
   
   If Not LoadData(False) Then GoTo BEFORE_EXIT
   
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

   Set mCArray = Nothing
   Set mCGridEx = Nothing
   Set mLock = Nothing
   Set frmEMSSA48 = Nothing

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

   mOfficeMatSumID = mCArray(grdData.Row, GCOL.C_OFFICE_MAT_SUM_ID)
   mBudgetYear = mCArray(grdData.Row, GCOL.C_BUDGET_YEAR)
   mPaymentPeriod = mCArray(grdData.Row, GCOL.C_PAYMENT_PERIOD)
   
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

   SelectData

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_BeforeUpdate")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSelect_Click()
On Error GoTo ErrHandle

   SelectData

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdSelect_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
