VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS175s 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   6420
   ClientLeft      =   105
   ClientTop       =   675
   ClientWidth     =   10485
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6420
   ScaleWidth      =   10485
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   1155
      Left            =   60
      TabIndex        =   8
      Top             =   0
      Width           =   10335
      Begin VB.CheckBox chkFlagCurrent 
         BackColor       =   &H00FFFFFF&
         Caption         =   "กรอบอัตรากำลังล่าสุด"
         Height          =   255
         Left            =   2040
         TabIndex        =   3
         Top             =   720
         Width           =   1935
      End
      Begin EMS.SmartTextBox txtOrderNo 
         Height          =   315
         Left            =   3960
         TabIndex        =   2
         Top             =   300
         Width           =   615
         _extentx        =   1085
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         inputstyle      =   1
         maxlength       =   0
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0
         text            =   ""
         fixlength       =   0
         textfont        =   "frmEMSS175s.frx":0000
         textfont        =   "frmEMSS175s.frx":002C
         alignment       =   1
         alignment       =   1
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   300
         Left            =   8760
         TabIndex        =   5
         Top             =   660
         Width           =   1335
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   300
         Left            =   8760
         TabIndex        =   4
         Top             =   300
         Width           =   1335
      End
      Begin EMS.SmartTextBox txtBudgetYear 
         Height          =   315
         Left            =   2040
         TabIndex        =   1
         Top             =   300
         Width           =   735
         _extentx        =   1296
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         inputstyle      =   1
         maxlength       =   4
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0
         text            =   ""
         fixlength       =   0
         textfont        =   "frmEMSS175s.frx":0058
         textfont        =   "frmEMSS175s.frx":0084
         alignment       =   2
         alignment       =   2
      End
      Begin VB.Label lblOrderNo 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "ครั้งที่"
         Height          =   255
         Left            =   3360
         TabIndex        =   10
         Top             =   350
         Width           =   495
      End
      Begin VB.Label lblBudgetYear 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "อัตรากำลังประจำปี"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   720
         TabIndex        =   9
         Top             =   350
         Width           =   1245
      End
   End
   Begin VB.CommandButton cmdEnd 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   9120
      TabIndex        =   7
      Top             =   6000
      Width           =   1230
   End
   Begin VB.CommandButton cmdChoose 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   60
      TabIndex        =   6
      Top             =   6000
      Width           =   1230
   End
   Begin GridEX20.GridEX GridRent1 
      Height          =   4725
      Left            =   60
      TabIndex        =   0
      Top             =   1170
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
      ColumnsCount    =   3
      Column(1)       =   "frmEMSS175s.frx":00B0
      Column(2)       =   "frmEMSS175s.frx":022C
      Column(3)       =   "frmEMSS175s.frx":0348
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS175s.frx":046C
      FormatStyle(2)  =   "frmEMSS175s.frx":05C8
      FormatStyle(3)  =   "frmEMSS175s.frx":0678
      FormatStyle(4)  =   "frmEMSS175s.frx":072C
      FormatStyle(5)  =   "frmEMSS175s.frx":0804
      FormatStyle(6)  =   "frmEMSS175s.frx":08BC
      ImageCount      =   0
      PrinterProperties=   "frmEMSS175s.frx":099C
   End
End
Attribute VB_Name = "frmEMSS175s"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS175s"
Private Const SCREEN_ID = "EMSS175s"
Private Const TITLE_NAME = "ค้นหากรอบอัตรากำลังเครื่องจักรกล"
Private mGridEX As CGridEX
Private mArray As CgrdArray
Private BUDGET_EQUIP_TYPE As String

Private Const CONST_COL_COUNT = 9

Private Const CONST_EQ_FRAME_ID = 3
Private Const CONST_BUDGET_YEAR = 0
Private Const CONST_ORDER_NO = 1
Private Const CONST_FLAG_CURRENT = 2
Private Const CONST_CREATE_USER = 4
Private Const CONST_CREATE_DATETIME = 5
Private Const CONST_UPDATE_USER = 6
Private Const CONST_UPDATE_DATETIME = 7
Private Const CONST_FLAG_CURRENT_CODE = 8


Private m_Cancel As Boolean
Private mEqFrameID As String
Private mBudgetYear As String
Private mOrderNo As String
Private mFlagCurrent As String
Private mCreateUser As String
Private mCreateDatetime As String
Private mUpdateUser As String
Private mUpdateDatetime As String

Public Property Get SelectCancel() As Boolean
   SelectCancel = m_Cancel
End Property
Public Property Get gEQ_FRAME_ID() As String
   gEQ_FRAME_ID = mEqFrameID
End Property
Public Property Get gBUDGET_YEAR() As String
   gBUDGET_YEAR = mBudgetYear
End Property
Public Property Get gORDER_NO() As String
   gORDER_NO = mOrderNo
End Property
Public Property Get gFLAG_CURRENT() As String
   gFLAG_CURRENT = mFlagCurrent
End Property
Public Property Get gCREATE_USER() As String
   gCREATE_USER = mCreateUser
End Property
Public Property Get gCREATE_DATETIME() As String
   gCREATE_DATETIME = mCreateDatetime
End Property
Public Property Get gUPDATE_USER() As String
   gUPDATE_USER = mUpdateUser
End Property
Public Property Get gUPDATE_DATETIME() As String
   gUPDATE_DATETIME = mUpdateDatetime
End Property



Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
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
   Unload Me
   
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
   m_Cancel = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdEnd_Click")
   Err.Raise gErrhandler.LastErrNo, "cmdEnd_Click", gErrhandler.LastErrMsg
End Sub


Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   'If Not ValidateData Then GoTo BEFORE_EXIT
   If Not LoadData Then mArray.Clear: mGridEX.DataClear: mLock.UnlockUI: txtBudgetYear.SetFocus: GoTo BEFORE_EXIT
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
   If Not mLock.lockUI Then
      Exit Sub
   End If
   Call InitForm_Style(Me, True, True, True)

   Me.Caption = TITLE_NAME & Space(1) & "[" & SCREEN_ID & "]"
   Set mGridEX = New CGridEX
   Set mArray = New CgrdArray
   Call initGrid
   m_Cancel = True
   cmdChoose.enabled = False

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
   Set frmEMSS175s = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub


Private Sub GridRent1_DblClick()
On Error GoTo ErrHandle

   If Not MyChooseClick Then GoTo BEFORE_EXIT
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GridRent1_DblClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub GridRent1_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle

   If KeyCode = 13 Then
      If Not MyChooseClick Then GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GridRent1_KeyDown")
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

Call Grid_Init_Default(GridRent1, False, True, True)

Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "อัตรากำลังประจำปี", 2, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ครั้งที่", 2, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "กรอบอัตรากำลังล่าสุด", 2, jgexAlignCenter)

m_TotalWidth = 12
   
Call CrateGrid(GridRent1, m_GXColumns, m_TotalWidth)

Call mArray.init(CONST_COL_COUNT)
Call mGridEX.InitObject(GridRent1, mArray, , False)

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
Dim sData As String
Dim pCode As String
Dim pData() As String
Dim sDOC_NO As String, sDoc_no_like As String
Dim sDOH_ID As String
Dim sDateFrom As String
Dim sDateTo As String
Dim sFormat As String
Dim sFlagCurrent As String
Dim sFlagCurrentTmp As String
Dim pDataReturn() As String
Dim lngRowCount As Long, lngColCount As Long

Dim RowCount As Long

Dim cls As clsPipeData
Dim i As Long

   LoadData = False

   mArray.Clear
   pSASD = gSaSc.SASDAlloc

   'input Data
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", Trim$(txtBudgetYear.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORDER_NO", Trim$(txtOrderNo.Text)) Then GoTo BEFORE_EXIT
   
   If chkFlagCurrent.value = checked Then
      sFlagCurrent = ACTIVE_CODE
   Else
      sFlagCurrent = ""
   End If
   If Not SASDAddVar(gSaSc, pSASD, "FLAG_CURRENT", Trim$(sFlagCurrent)) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, "E1_LstEquipFrame", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION + 100, Load_Data_Fail) Then GoTo BEFORE_EXIT


   pCode = SASDGetValue(gSaSc, rcode, "RET_CODE")

   If Not SASDShow_Return_Get(gSaSc, rcode, , , , "กรอบอัตรากำลังเครื่องจักรกล") Then GoTo BEFORE_EXIT
   

   sData = SASDGetValue(gSaSc, rcode, "ROW_COUNT")
   
   RowCount = val(sData)
   
   Set cls = New clsPipeData
   If Not cls.init(gSaSc, ColumnPipe, RowCount, CONST_COL_COUNT, rcode) Then GoTo BEFORE_EXIT
   
   Call cls.SetValue(CONST_EQ_FRAME_ID, "EQ_FRAME_ID")
   
   Call cls.SetValue(CONST_BUDGET_YEAR, "BUDGET_YEAR")
   Call cls.SetValue(CONST_ORDER_NO, "ORDER_NO")
   Call cls.SetValue(CONST_FLAG_CURRENT, "FLAG_CURRENT")
   Call cls.SetValue(CONST_CREATE_USER, "CREATE_USER")
   Call cls.SetValue(CONST_CREATE_DATETIME, "CREATE_DATETIME")
   Call cls.SetValue(CONST_UPDATE_USER, "UPDATE_USER")
   Call cls.SetValue(CONST_UPDATE_DATETIME, "UPDATE_DATETIME")
   
   If RowCount < 1 Then GoTo BEFORE_EXIT
   

   ReDim pData(CONST_COL_COUNT - 1) As String
 
   For i = 1 To RowCount
      sFlagCurrent = ""
   
      pData(CONST_BUDGET_YEAR) = cls.GetValue(CONST_BUDGET_YEAR)
      pData(CONST_ORDER_NO) = cls.GetValue(CONST_ORDER_NO)
      sFlagCurrent = cls.GetValue(CONST_FLAG_CURRENT)
      pData(CONST_FLAG_CURRENT_CODE) = sFlagCurrent
      If sFlagCurrent = ACTIVE_CODE Then
         sFlagCurrent = "ใช่"
      Else
         sFlagCurrent = "ไม่ใช่"
      End If
      pData(CONST_FLAG_CURRENT) = sFlagCurrent
      pData(CONST_EQ_FRAME_ID) = cls.GetValue(CONST_EQ_FRAME_ID)
      pData(CONST_CREATE_USER) = cls.GetValue(CONST_CREATE_USER)
      pData(CONST_CREATE_DATETIME) = cls.GetValue(CONST_CREATE_DATETIME)
      pData(CONST_UPDATE_USER) = cls.GetValue(CONST_UPDATE_USER)
      pData(CONST_UPDATE_DATETIME) = cls.GetValue(CONST_UPDATE_DATETIME)
      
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


Private Function MyChooseClick() As Boolean
On Error GoTo ErrHandle

   MyChooseClick = False
   
   If mArray.ItemCount <> 0 Then
      mEqFrameID = mArray.data(GridRent1.RowIndex(GridRent1.row), CONST_EQ_FRAME_ID)
      mBudgetYear = mArray.data(GridRent1.RowIndex(GridRent1.row), CONST_BUDGET_YEAR)
      mOrderNo = mArray.data(GridRent1.RowIndex(GridRent1.row), CONST_ORDER_NO)
      mFlagCurrent = mArray.data(GridRent1.RowIndex(GridRent1.row), CONST_FLAG_CURRENT_CODE)
      mCreateUser = mArray.data(GridRent1.RowIndex(GridRent1.row), CONST_CREATE_USER)
      mCreateDatetime = mArray.data(GridRent1.RowIndex(GridRent1.row), CONST_CREATE_DATETIME)
      mUpdateUser = mArray.data(GridRent1.RowIndex(GridRent1.row), CONST_UPDATE_USER)
      mUpdateDatetime = mArray.data(GridRent1.RowIndex(GridRent1.row), CONST_UPDATE_DATETIME)
      
      m_Cancel = False
      Unload Me
   End If

   MyChooseClick = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MyChooseClick")
   Err.Raise gErrhandler.LastErrNo, "MyChooseClick", gErrhandler.LastErrMsg
End Function


