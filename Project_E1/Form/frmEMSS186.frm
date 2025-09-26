VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS186 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Form1"
   ClientHeight    =   6705
   ClientLeft      =   615
   ClientTop       =   3375
   ClientWidth     =   9960
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6705
   ScaleWidth      =   9960
   StartUpPosition =   1  'CenterOwner
   Begin GridEX20.GridEX GridDetail 
      Height          =   6135
      Left            =   90
      TabIndex        =   2
      Top             =   75
      Width           =   9780
      _ExtentX        =   17251
      _ExtentY        =   10821
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      MethodHoldFields=   -1  'True
      GroupByBoxVisible=   0   'False
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      FormatStylesCount=   7
      FormatStyle(1)  =   "frmEMSS186.frx":0000
      FormatStyle(2)  =   "frmEMSS186.frx":015C
      FormatStyle(3)  =   "frmEMSS186.frx":020C
      FormatStyle(4)  =   "frmEMSS186.frx":02C0
      FormatStyle(5)  =   "frmEMSS186.frx":0398
      FormatStyle(6)  =   "frmEMSS186.frx":0450
      FormatStyle(7)  =   "frmEMSS186.frx":0530
      ImageCount      =   0
      PrinterProperties=   "frmEMSS186.frx":0550
   End
   Begin VB.CommandButton cmdChoose 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   90
      TabIndex        =   0
      Top             =   6240
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   8535
      TabIndex        =   1
      Top             =   6240
      Width           =   1335
   End
End
Attribute VB_Name = "frmEMSS186"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS186"
Private Const SCREEN_ID = "EMSS186"
Private Const TITLE_NAME = "ค้นหารูปแบบอัตรากำลัง"

Private mGridEX As CGridEX
Private mArray As CgrdArray
Private mClsReport As clsReport
Private mErrCode As Long
Private Const FilterPic = "CSV (*.csv)|*.csv|Text (*.txt)|*.txt"

Private mEQ_FRAME_ID As String

Private mConstMachineFormat As String

Private BUDGET_EQUIP_TYPE As String
Private ENG_ID_FROM As String
Private ENG_ID_TO As String
Private ORG_ID_FROM As String
Private ORG_ID_TO As String

Private Const CONST_COL_COUNT = 9

Private Const CONST_SEQ_NUMBER = 0
Private Const CONST_PATTERN_NAME = 1
Private Const CONST_REMARK = 2

Private Const CONST_PATTERN_ID = 3
Private Const CONST_PROJECT_QTY = 4
Private Const CONST_CREATE_USER = 5
Private Const CONST_CREATE_DATETIME = 6
Private Const CONST_UPDATE_USER = 7
Private Const CONST_UPDATE_DATETIME = 8

Private mPatternID As String
Private mPatternName As String
Private mProjectQty As String
Private mRemark As String
Private mCreateUser As String
Private mCreateDatetime As String
Private mUpdateUser As String
Private mUpdateDatetime As String
Private m_LoadComplete As Boolean
Private m_Cancel As Boolean

Public Property Let gEQ_FRAME_ID(pdata As String)
   mEQ_FRAME_ID = pdata
End Property
Public Property Get LoadComplete() As Boolean
   LoadComplete = m_LoadComplete
End Property
Public Property Get SelectCancel() As Boolean
   SelectCancel = m_Cancel
End Property

Public Property Get gPATTERN_ID() As String
   gPATTERN_ID = mPatternID
End Property
Public Property Get gPATTERN_NAME() As String
   gPATTERN_NAME = mPatternName
End Property
Public Property Get gPROJECT_QTY() As String
   gPROJECT_QTY = mProjectQty
End Property
Public Property Get gREMARK() As String
   gREMARK = mRemark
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

Private Sub Form_Activate()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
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
   Dim i As Integer
   Dim monthName As String

   m_Cancel = True
   
   Call InitForm_Style(Me, True, True, True)
   Me.Caption = TITLE_NAME & Space(1) & "[" & SCREEN_ID & "]"
   Set mGridEX = New CGridEX
   Set mArray = New CgrdArray
   
   Call initGrid
   cmdChoose.enabled = True
   If LoadData Then
      m_Cancel = False
      m_LoadComplete = True
   Else
      m_LoadComplete = False
      m_Cancel = True
      cmdChoose.enabled = False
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

Private Sub cmdExit_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set mLock = Nothing
   Set mGridEX = Nothing
   Set mArray = Nothing
   'Set frmEMSS120 = Nothing
   m_Cancel = True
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

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
   Set mLock = Nothing
   Set frmEMSS120 = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Function LoadData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim sData As String
Dim pCode As String
Dim pdata() As String
Dim i As Long
Dim cls As clsPipeData
   LoadData = False

   mArray.Clear
   pSASD = gSaSc.SASDAlloc

   'input Data
   If Not SASDAddVar(gSaSc, pSASD, "EQ_FRAME_ID", mEQ_FRAME_ID) Then GoTo BEFORE_EXIT
   
   'If Not CallService(gSaSc, "E1_LstEquipFrame", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "E1_LstFramePattern", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION + 100, Load_Data_Fail) Then GoTo BEFORE_EXIT

   pCode = SASDGetValue(gSaSc, rcode, "RET_CODE")

   If Not SASDShow_Return_Get(gSaSc, rcode, , , , "รูปแบบอัตรากำลัง") Then
      GoTo BEFORE_EXIT
   End If

   sData = SASDGetValue(gSaSc, rcode, "ROW_COUNT")
   
   RowCount = val(sData)
   
   Set cls = New clsPipeData
   If Not cls.init(gSaSc, ColumnPipe, RowCount, CONST_COL_COUNT, rcode) Then GoTo BEFORE_EXIT
   
   Call cls.SetValue(CONST_PATTERN_ID, "PATTERN_ID")
   Call cls.SetValue(CONST_PATTERN_NAME, "PATTERN_NAME")
   Call cls.SetValue(CONST_PROJECT_QTY, "PROJECT_QTY")
   Call cls.SetValue(CONST_REMARK, "REMARK")
   Call cls.SetValue(CONST_CREATE_USER, "CREATE_USER")
   Call cls.SetValue(CONST_CREATE_DATETIME, "CREATE_DATETIME")
   Call cls.SetValue(CONST_UPDATE_USER, "UPDATE_USER")
   Call cls.SetValue(CONST_UPDATE_DATETIME, "UPDATE_DATETIME")
   
   If RowCount < 1 Then GoTo BEFORE_EXIT
   

   ReDim pdata(CONST_COL_COUNT - 1) As String
 
   For i = 0 To RowCount - 1
      pdata(CONST_SEQ_NUMBER) = i + 1
      pdata(CONST_PATTERN_NAME) = cls.GetValue(CONST_PATTERN_NAME)
      pdata(CONST_REMARK) = cls.GetValue(CONST_REMARK)
      
      pdata(CONST_PATTERN_ID) = cls.GetValue(CONST_PATTERN_ID)
      pdata(CONST_PROJECT_QTY) = cls.GetValue(CONST_PROJECT_QTY)
      pdata(CONST_CREATE_USER) = cls.GetValue(CONST_CREATE_USER)
      pdata(CONST_CREATE_DATETIME) = cls.GetValue(CONST_CREATE_DATETIME)
      pdata(CONST_UPDATE_USER) = cls.GetValue(CONST_UPDATE_USER)
      pdata(CONST_UPDATE_DATETIME) = cls.GetValue(CONST_UPDATE_DATETIME)
      
      mArray.Add pdata
   Next i

    mGridEX.Rebind
    
    LoadData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

Call Grid_Init_Default(GridDetail, False, True, True)

Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 1, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อรูปแบบอัตรากำลัง", 1, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเหตุ", 1, jgexAlignLeft)


m_TotalWidth = 9

Call CrateGrid(GridDetail, m_GXColumns, m_TotalWidth, 350)
Call mArray.init(CONST_COL_COUNT)
Call mGridEX.InitObject(GridDetail, mArray, , False)

GridDetail.Columns(1).Width = 780
GridDetail.Columns(2).Width = 4935
GridDetail.Columns(3).Width = 3765

mGridEX.AutoSortColumn = False
mGridEX.NotColumnResize = False
GridDetail.AllowEdit = False


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub GridDetail_DblClick()
On Error GoTo ErrHandle

   If Not MyChooseClick Then GoTo BEFORE_EXIT
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GridDetail_DblClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub GridDetail_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle

   If KeyCode = 13 Then
      If Not MyChooseClick Then GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GridDetail_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Function MyChooseClick() As Boolean
On Error GoTo ErrHandle

   MyChooseClick = False
   
   If mArray.ItemCount <> 0 Then
      mPatternID = mArray.data(GridDetail.RowIndex(GridDetail.row), CONST_PATTERN_ID)
      mPatternName = mArray.data(GridDetail.RowIndex(GridDetail.row), CONST_PATTERN_NAME)
      mProjectQty = mArray.data(GridDetail.RowIndex(GridDetail.row), CONST_PROJECT_QTY)
      mRemark = mArray.data(GridDetail.RowIndex(GridDetail.row), CONST_REMARK)
      mCreateUser = mArray.data(GridDetail.RowIndex(GridDetail.row), CONST_CREATE_USER)
      mCreateDatetime = mArray.data(GridDetail.RowIndex(GridDetail.row), CONST_CREATE_DATETIME)
      mUpdateUser = mArray.data(GridDetail.RowIndex(GridDetail.row), CONST_UPDATE_USER)
      mUpdateDatetime = mArray.data(GridDetail.RowIndex(GridDetail.row), CONST_UPDATE_DATETIME)
      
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




