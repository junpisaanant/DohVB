VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCL007 
   BackColor       =   &H80000014&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ค้นหาประเภทครุภัณฑ์"
   ClientHeight    =   3945
   ClientLeft      =   4830
   ClientTop       =   3165
   ClientWidth     =   6060
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3945
   ScaleWidth      =   6060
   ShowInTaskbar   =   0   'False
   Begin EMS.SmartTextBox txtSearch 
      Height          =   315
      Left            =   3120
      TabIndex        =   5
      Top             =   90
      Width           =   2820
      _ExtentX        =   4974
      _ExtentY        =   556
      BorderStyle     =   0
      BorderColor     =   0
      DisableForeColor=   16777215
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
   Begin VB.ComboBox cboOrderBy 
      Height          =   315
      ItemData        =   "frmACCL007.frx":0000
      Left            =   700
      List            =   "frmACCL007.frx":000A
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   90
      Width           =   2310
   End
   Begin VB.CommandButton cmdChoose 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   135
      TabIndex        =   1
      Top             =   3465
      Width           =   1230
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   4710
      TabIndex        =   2
      Top             =   3465
      Width           =   1230
   End
   Begin GridEX20.GridEX grdData 
      Height          =   2910
      Left            =   120
      TabIndex        =   4
      Top             =   480
      Width           =   5820
      _ExtentX        =   10266
      _ExtentY        =   5133
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      HeaderStyle     =   3
      MethodHoldFields=   -1  'True
      AllowEdit       =   0   'False
      BorderStyle     =   3
      GroupByBoxVisible=   0   'False
      RowHeaders      =   -1  'True
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmACCL007.frx":0036
      FormatStyle(2)  =   "frmACCL007.frx":0192
      FormatStyle(3)  =   "frmACCL007.frx":0242
      FormatStyle(4)  =   "frmACCL007.frx":02F6
      FormatStyle(5)  =   "frmACCL007.frx":03CE
      FormatStyle(6)  =   "frmACCL007.frx":0486
      ImageCount      =   0
      PrinterProperties=   "frmACCL007.frx":0566
   End
   Begin VB.Label lblOrderBy 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "เรียง"
      Height          =   195
      Left            =   270
      TabIndex        =   3
      Top             =   120
      Width           =   345
   End
End
Attribute VB_Name = "frmACCL007"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCL007"
Private Const SCREEN_ID = "ACCL007"
Private Const TITLE_NAME = "ค้นหาประเภทครุภัณฑ์"

Private Const cORDER_BY_CODE = "ตามรหัสประเภทครุภัณฑ์"
Private Const cORDER_BY_NAME = "ตามชื่อประเภทครุภัณฑ์"

Private Enum GCOL
   C_EQ_TYPE_CODE
   C_EQ_TYPE_NAME
   
   C_EQ_TYPE_ID
   C_REMARK
   C_USE_FLAG
   C_CREATE_USER
   C_CREATE_DATETIME
   C_UPDATE_USER
   C_UPDATE_DATETIME
   
   C_COUNT
End Enum

Private mCGridEx As CGridEX
Private mCArray As CgrdArray

Private mProductType As Enum_EqProductType
Private mUseFlag As String
Private mIsSelected As Boolean
Private mCls As clsEqType

Public Property Let P_PRODUCT_TYPE(pData As Enum_EqProductType)
   mProductType = pData
End Property

Public Property Let P_USE_FLAG(pData As String)
   mUseFlag = pData
End Property

Public Property Get P_IS_SELECTED() As Boolean
   P_IS_SELECTED = mIsSelected
End Property

Public Property Get P_CLS() As clsEqType
   Set P_CLS = mCls
End Property

Private Sub cboOrderBy_Click()
On Error GoTo errHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If Not LoadData Then GoTo BEFORE_EXIT

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
errHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboOrderBy_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Load()
On Error GoTo errHandle
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Me.tag = SCREEN_ID
   Me.Caption = SetFormCaption(TITLE_NAME, SCREEN_ID)
   
   Call InitForm_Style(Me, True, True)
   Call CenterForm(Me)
   Call InitGrid
   Call InitCtrlProperty
   Call InitData

   If Not LoadData Then GoTo BEFORE_EXIT
   grdData.ColumnAutoResize = True

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
errHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub InitGrid()
On Error GoTo errHandle

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long
   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, True, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสประเภทครุภัณฑ์", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อประเภทครุภัณฑ์", 6, jgexAlignLeft)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "EQ_TYPE_ID", 0, jgexAlignCenter, , , False)
   
   m_TotalWidth = 9
   
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, GRID_ROW_HEADER_WIDTH)
   Call mCArray.init(GCOL.C_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)

   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
   
BEFORE_EXIT:
   Exit Sub
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub InitCtrlProperty()
On Error GoTo errHandle
   Dim tabIndex As Integer
   
   Call SetCtrlProperty(cboOrderBy, tabIndex)
   Call SetSmartTextBoxProperty(txtSearch, tabIndex, , , gMaxLengthName)
   Call SetCtrlProperty(grdData, tabIndex)
   Call SetCtrlProperty(cmdChoose, tabIndex)
   Call SetCtrlProperty(cmdExit, tabIndex)

BEFORE_EXIT:
   Exit Sub
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetCtrlProperty")
   Err.Raise gErrhandler.LastErrNo, "SetCtrlProperty", gErrhandler.LastErrMsg
End Sub

Private Sub InitData()
On Error GoTo errHandle
   
   mIsSelected = False
   
   cboOrderBy.Clear
   cboOrderBy.AddItem cORDER_BY_CODE
   cboOrderBy.AddItem cORDER_BY_NAME
   cboOrderBy.listindex = 0

BEFORE_EXIT:
   Exit Sub
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SETUI")
   Err.Raise gErrhandler.LastErrNo, "SETUI", gErrhandler.LastErrMsg
End Sub

Private Sub ChooseClick()
On Error GoTo errHandle
   
   If grdData.row <= 0 Then
      GoTo BEFORE_EXIT
   End If
   
   Set mCls = New clsEqType
   
   mCls.P_EQ_TYPE_ID = mCArray(grdData.row, GCOL.C_EQ_TYPE_ID)
   mCls.P_EQ_TYPE_CODE = mCArray(grdData.row, GCOL.C_EQ_TYPE_CODE)
   mCls.P_EQ_TYPE_NAME = mCArray(grdData.row, GCOL.C_EQ_TYPE_NAME)
   mCls.P_USE_FLAG = mCArray(grdData.row, GCOL.C_USE_FLAG)
   mCls.P_REMARK = mCArray(grdData.row, GCOL.C_REMARK)
   mCls.P_CREATE_USER = mCArray(grdData.row, GCOL.C_CREATE_USER)
   mCls.P_CREATE_DATETIME = mCArray(grdData.row, GCOL.C_CREATE_DATETIME)
   mCls.P_UPDATE_USER = mCArray(grdData.row, GCOL.C_UPDATE_USER)
   mCls.P_UPDATE_DATETIME = mCArray(grdData.row, GCOL.C_UPDATE_DATETIME)
   
   mIsSelected = True
   
   Call DoExit
   
BEFORE_EXIT:
   Exit Sub
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ChooseClick")
   Err.Raise gErrhandler.LastErrNo, "ChooseClick", gErrhandler.LastErrMsg
End Sub

Private Sub DoExit()
On Error GoTo errHandle

   Me.Hide
   
BEFORE_EXIT:
   Exit Sub
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   Err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Sub cmdChoose_Click()
On Error GoTo errHandle

   Call ChooseClick
   
BEFORE_EXIT:
   Exit Sub
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdChoose_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExit_Click()
On Error GoTo errHandle

   Call DoExit
   
BEFORE_EXIT:
   Exit Sub
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_DblClick()
On Error GoTo errHandle

   Call ChooseClick
   
BEFORE_EXIT:
   Exit Sub
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtSearch_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo errHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   Dim sData As String
   Dim pCol As Long

   If KeyCode <> vbKeyReturn Then
      If cboOrderBy.listindex = 0 Then
         pCol = GCOL.C_EQ_TYPE_CODE
      Else
         pCol = GCOL.C_EQ_TYPE_NAME
      End If
      
      sData = Trim$(txtSearch.Text)
      Call KeyFindItemInGrid(grdData, sData, pCol)
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
errHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtSearch_KeyUp")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub KeyFindItemInGrid(grdFind As GridEX, ByVal sData As String, ByVal pCol As Long)
On Error GoTo errHandle
   Dim iRow As Long
   Dim lngResult As Long

   If grdFind.ItemCount > 0 Then
   lngResult = mCArray.FindPattern(pCol, sData)
      If lngResult <> 0 Then
         grdFind.row = lngResult
      Else
         grdFind.row = 1
      End If
   End If

BEFORE_EXIT:
   Exit Sub
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "KeyFindItemInGrid")
   Err.Raise gErrhandler.LastErrNo, "KeyFindItemInGrid", gErrhandler.LastErrMsg
End Sub

Private Function LoadData() As Boolean
On Error GoTo errHandle
   
   Dim lngSin As Long
   Dim lngSout As Long
   Dim rowCount As Long
   Dim pData() As String
   Dim sServiceName As String
   Dim i As Long
   Dim cls As clsPipeData
   
   Dim sOrderBy As String
   Dim sUseFlag As String
   
   LoadData = False
   mCArray.Clear
   mCGridEx.Rebind
   
   sOrderBy = IIf(cboOrderBy.listindex = 0, "", FLAG_N)
   sUseFlag = FLAG_Y
   
   Select Case mProductType
      Case Enum_EqProductType.OFFICE
         sServiceName = "A4_LstOffEqType"
         
      Case Enum_EqProductType.SURVEY
         sServiceName = "A4_LstSurveyType"
         
      Case Else
         Call MsgBox(GetMsg(Missing_Data, "Product Type"), vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
   End Select
   
   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ORDER_BY", sOrderBy) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "USE_FLAG", sUseFlag) Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, lngSout) Then GoTo BEFORE_EXIT
   
   rowCount = val(SASDGetValue(gSaSc, lngSout, "ROW_COUNT"))
   
   Set cls = New clsPipeData
   If Not cls.init(gSaSc, columnpipe, rowCount, GCOL.C_COUNT, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   Select Case mProductType
      Case Enum_EqProductType.OFFICE
         Call cls.SetValue(GCOL.C_EQ_TYPE_ID, "OFF_EQ_TYPE_ID")
         Call cls.SetValue(GCOL.C_EQ_TYPE_CODE, "OFF_EQ_TYPE_CODE")
         Call cls.SetValue(GCOL.C_EQ_TYPE_NAME, "OFF_EQ_TYPE_NAME")
         
      Case Enum_EqProductType.SURVEY
         Call cls.SetValue(GCOL.C_EQ_TYPE_ID, "SURVEY_TYPE_ID")
         Call cls.SetValue(GCOL.C_EQ_TYPE_CODE, "SURVEY_TYPE_CODE")
         Call cls.SetValue(GCOL.C_EQ_TYPE_NAME, "SURVEY_TYPE_NAME")
         
   End Select
   
   Call cls.SetValue(GCOL.C_REMARK, "REMARK")
   Call cls.SetValue(GCOL.C_USE_FLAG, "USE_FLAG")
   Call cls.SetValue(GCOL.C_CREATE_USER, "CREATE_USER")
   Call cls.SetValue(GCOL.C_CREATE_DATETIME, "CREATE_DATETIME")
   Call cls.SetValue(GCOL.C_UPDATE_USER, "UPDATE_USER")
   Call cls.SetValue(GCOL.C_UPDATE_DATETIME, "UPDATE_DATETIME")
   
   ReDim pData(GCOL.C_COUNT) As String
   
   For i = 0 To rowCount - 1
      pData(GCOL.C_EQ_TYPE_ID) = cls.GetValue(GCOL.C_EQ_TYPE_ID)
      pData(GCOL.C_EQ_TYPE_CODE) = cls.GetValue(GCOL.C_EQ_TYPE_CODE)
      pData(GCOL.C_EQ_TYPE_NAME) = cls.GetValue(GCOL.C_EQ_TYPE_NAME)
      pData(GCOL.C_REMARK) = cls.GetValue(GCOL.C_REMARK)
      pData(GCOL.C_USE_FLAG) = cls.GetValue(GCOL.C_USE_FLAG)
      pData(GCOL.C_CREATE_USER) = cls.GetValue(GCOL.C_CREATE_USER)
      pData(GCOL.C_CREATE_DATETIME) = cls.GetValue(GCOL.C_CREATE_DATETIME)
      pData(GCOL.C_UPDATE_USER) = cls.GetValue(GCOL.C_UPDATE_USER)
      pData(GCOL.C_UPDATE_DATETIME) = cls.GetValue(GCOL.C_UPDATE_DATETIME)
      
      mCArray.Add pData
   Next i

   mCGridEx.Rebind
   
   LoadData = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
errHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function
