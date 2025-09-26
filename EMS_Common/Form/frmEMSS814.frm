VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS814 
   BackColor       =   &H80000014&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ค้นหาหมายเลขเครื่องจักรฯ"
   ClientHeight    =   3945
   ClientLeft      =   4830
   ClientTop       =   3165
   ClientWidth     =   6420
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3945
   ScaleWidth      =   6420
   ShowInTaskbar   =   0   'False
   Begin VB.TextBox txtName 
      Height          =   330
      Left            =   2895
      MaxLength       =   250
      TabIndex        =   1
      Top             =   90
      Width           =   3390
   End
   Begin VB.ComboBox cboEng_id 
      Height          =   315
      ItemData        =   "frmEMSS814.frx":0000
      Left            =   580
      List            =   "frmEMSS814.frx":000A
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   90
      Width           =   2265
   End
   Begin VB.CommandButton cmdChoose 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   135
      TabIndex        =   3
      Top             =   3465
      Width           =   1230
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   5055
      TabIndex        =   4
      Top             =   3465
      Width           =   1230
   End
   Begin GridEX20.GridEX grdEX 
      Height          =   2895
      Left            =   120
      TabIndex        =   2
      Top             =   510
      Width           =   6165
      _ExtentX        =   10874
      _ExtentY        =   5106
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
      Column(1)       =   "frmEMSS814.frx":0036
      Column(2)       =   "frmEMSS814.frx":018A
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS814.frx":02B6
      FormatStyle(2)  =   "frmEMSS814.frx":0412
      FormatStyle(3)  =   "frmEMSS814.frx":04C2
      FormatStyle(4)  =   "frmEMSS814.frx":0576
      FormatStyle(5)  =   "frmEMSS814.frx":064E
      FormatStyle(6)  =   "frmEMSS814.frx":0706
      ImageCount      =   0
      PrinterProperties=   "frmEMSS814.frx":07E6
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "เรียง"
      Height          =   195
      Left            =   120
      TabIndex        =   5
      Top             =   150
      Width           =   345
   End
End
Attribute VB_Name = "frmEMSS814"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS814"
Private SCREEN_ID As String ' "EMSS814"
Private TITLE_NAME As String  ' "ค้นหาหมายเลขเครื่องจักรฯ"

Private Const gConst_ORDER_MACHINE_CODE = "ตามรหัสประเภทเครื่องจักรกล"
Private Const gConst_ORDER_MACHINE_NAME = "ตามชื่อประเภทเครื่องจักรกล"

Private Const gConst_ORDER_CAP_CODE = "ตามรหัสสมรรถนะ"
Private Const gConst_ORDER_CAP_NAME = "ตามชื่อสมรรถนะ"

Private Const gConst_ORDER_RENT_GROUP_CODE = "ตามรหัสกลุ่มค่าเช่า"
Private Const gConst_ORDER_RENT_GROUP_NAME = "ตามชื่อกลุ่มค่าเช่า"

Private Const gConst_ORDER_PART_TYPE_CODE = "ตามรหัสประเภทพัสดุ"
Private Const gConst_ORDER_PART_TYPE_NAME = "ตามชื่อประเภทพัสดุ"

'****************รหัสเครื่องจักร ****************'
Private Const CONST_COL_COUNT_TYPE = 3
Private Const CONST_EQ_TYPE_CODE_TYPE = 0
Private Const CONST_EQ_TYPE_NAME_TYPE = 1
Private Const CONST_EQ_TYPE_NAME_EN_TYPE = 2

'****************รหัสสมรรถนะ ****************'
Private Const CONST_COL_COUNT_CAP = 2
Private Const CONST_EQ_CAP_CODE_CAP = 0
Private Const CONST_EQ_CAP_NAME_CAP = 1


'****************รหัสกลุ่มค่าเช่า ****************'
Private Const CONST_COL_COUNT_RENT = 3
Private Const CONST_RENT_GROUP_CODE_RENT = 0 '[n]   รหัสกลุ่มค่าเช่า
Private Const CONST_RENT_GROUP_NAME_RENT = 1 '[n]   รายละเอียด
Private Const CONST_EQ_TYPE_CODE_RENT = 2

'****************รหัสประเภทพัสดุ ****************'
Private Const CONST_COL_COUNT_PART_TYPE = 3
Private Const CONST_PART_TYPE_CODE_PART = 0  'รหัสประเภทพัสดุ
Private Const CONST_PART_TYPE_NAME_PART = 1 'ชื่อประเภทพัสดุ
Private Const CONST_PART_TYPE_ID_PART = 2 'รหัสอ้างอิงประเภทพัสดุ


Private Enum OrderDefault
   TYPE_MACHINE_NAME = "1"    '"ตามชื่อเครื่องจักร"
   TYPE_MACHINE_CODE = "2"  '"ตามรหัสเครื่องจักร"
   CAP_MACHINE_NAME = "1" '"ตามชื่อสมรรถนะ"
   CAP_MACHINE_CODE = "2" '"ตามรหัสสมรรถนะ"
   RENT_GROUP_NAME = "2" '"ตามชื่อกลุ่มค่าเช่า"
   RENT_GROUP_CODE = "1" '"ตามรหัสกลุ่มค่าเช่า"
   PART_TYPE_NAME = "2" '"ตามชื่อประเภทพัสดุ"
   PART_TYPE_CODE = "1" '"ตามรหัสกลุ่มค่าเช่า"
   
End Enum

Private Type eTypeOrder
   eOrderBy As OrderDefault
End Type

Private mOrderBy As eTypeOrder


Dim mCGridEx As CGridEX
Dim mCArray As CgrdArray

Dim mblnCmdOK As Boolean
Dim mCase As String
Dim mblnLoadForm As Boolean  '  load form ได้ หรือเปล่า
Dim mInputEQ_Type As String ' กรณีส่งรหัสเครื่องจักรเข้ามา

Dim sEQ_TYPE_CODE As String 'รหัสเครื่องจักร
Dim sEQ_TYPE_NAME As String 'ชื่อเครื่องจักร
Dim sEQ_TYPE_NAME_EN As String 'ชื่อเครื่องจักร Eng

Dim sEQ_CAP_CODE As String 'รหัสสมรรถนะ
Dim sEQ_CAP_NAME As String 'ชื่อสมรรถนะ

Dim sRENT_GROUP_CODE  As String  '"ตามรหัสกลุ่มค่าเช่า"
Dim sRENT_GROUP_NAME As String  '"ตามชื่อกลุ่มค่าเช่า"
Dim sRENT_EQ_TYPE_CODE As String  '"รหัสประเภท"

Dim sPART_TYPE_ID As String  '[n]  รหัสอ้างอิงประเภทพัสดุ
Dim sPART_TYPE_CODE As String  '[n]   รหัสประเภทพัสดุ
Dim sPART_TYPE_NAME As String '[n]   ชื่อประเภทพัสดุ


Dim mServiceName As String

Public Property Get gPART_TYPE_ID() As String
   gPART_TYPE_ID = sPART_TYPE_ID
End Property

Public Property Get gPART_TYPE_CODE() As String
   gPART_TYPE_CODE = sPART_TYPE_CODE
End Property

Public Property Get gPART_TYPE_NAME() As String
   gPART_TYPE_NAME = sPART_TYPE_NAME
End Property

Public Property Let gTITLE_NAME(pData As String)
   TITLE_NAME = pData
End Property

Public Property Let gSCREEN_ID(pData As String)
   SCREEN_ID = pData
End Property

Public Property Get gLoadForm() As Boolean
     gLoadForm = mblnLoadForm
End Property

Public Property Let gCase(pData As String)
   mCase = pData
End Property

Public Property Let gInputEQ_TYPE(pData As String)
   mInputEQ_Type = pData
End Property

Public Property Get gConfirm() As Boolean
   gConfirm = mblnCmdOK
End Property

Public Property Get gRENT_GROUP_CODE() As String
   gRENT_GROUP_CODE = sRENT_GROUP_CODE
End Property

Public Property Get gRENT_EQ_TYPE_CODE() As String
   gRENT_EQ_TYPE_CODE = sRENT_EQ_TYPE_CODE
End Property

Public Property Get gRENT_GROUP_NAME() As String
   gRENT_GROUP_NAME = sRENT_GROUP_NAME
End Property

Public Property Get gEQ_CAP_CODE() As String
   gEQ_CAP_CODE = sEQ_CAP_CODE
End Property

Public Property Get gEQ_CAP_NAME() As String
   gEQ_CAP_NAME = sEQ_CAP_NAME
End Property

Public Property Get gEQ_TYPE_CODE() As String
   gEQ_TYPE_CODE = sEQ_TYPE_CODE
End Property

Public Property Get gEQ_TYPE_NAME() As String
   gEQ_TYPE_NAME = sEQ_TYPE_NAME
End Property

Public Property Get gEQ_TYPE_NAME_EN() As String
   gEQ_TYPE_NAME_EN = sEQ_TYPE_NAME_EN
End Property

Private Sub cboEng_id_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
Dim errcode As Long

If mCase = gConstCaseTYPE_MACHINE Then
   If cboEng_id.listindex = 0 Then  'ตามรหัส
      mOrderBy.eOrderBy = TYPE_MACHINE_CODE
   Else 'ตสมชื่อ
      mOrderBy.eOrderBy = TYPE_MACHINE_NAME
   End If
   If Not LoadTypeMachine(errcode, mOrderBy.eOrderBy) Then GoTo BEFORE_EXIT     ' Default ตามชื่อ
   
ElseIf mCase = gConstCaseCAP_MACHINE Then
   If cboEng_id.listindex = 0 Then  'ตามรหัส
      mOrderBy.eOrderBy = CAP_MACHINE_CODE
   Else 'ตสมชื่อ
      mOrderBy.eOrderBy = CAP_MACHINE_NAME
   End If
   If Not LoadCapMachine(errcode, mOrderBy.eOrderBy) Then GoTo BEFORE_EXIT ' Default ตามชื่อ
   
ElseIf mCase = gConstCaseRENT_GROUP Then

   If cboEng_id.listindex = 0 Then  'ตามรหัส
      mOrderBy.eOrderBy = RENT_GROUP_CODE
   Else 'ตสมชื่อ
      mOrderBy.eOrderBy = RENT_GROUP_NAME
   End If
   If Not LoadRentGroup(errcode, mOrderBy.eOrderBy) Then GoTo BEFORE_EXIT  ' Default ตามชื่อ
   
ElseIf mCase = gConstCasePART_TYPE Then

   If cboEng_id.listindex = 0 Then  'ตามรหัส
      mOrderBy.eOrderBy = PART_TYPE_CODE
   Else 'ตสมชื่อ
      mOrderBy.eOrderBy = PART_TYPE_NAME
   End If
   If Not LoadPartType(errcode, mOrderBy.eOrderBy) Then GoTo BEFORE_EXIT   ' Default ตามชื่อ
   
End If

grdEX.ColumnAutoResize = True


BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboEng_id_Click")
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
   
If mCArray.ItemCount > 0 Then
   If mCase = gConstCaseTYPE_MACHINE Then
      sEQ_TYPE_CODE = Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_EQ_TYPE_CODE_TYPE))
      sEQ_TYPE_NAME = Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_EQ_TYPE_NAME_TYPE))
      sEQ_TYPE_NAME_EN = Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_EQ_TYPE_NAME_EN_TYPE))
   ElseIf mCase = gConstCaseCAP_MACHINE Then
      sEQ_CAP_CODE = Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_EQ_CAP_CODE_CAP))
      sEQ_CAP_NAME = Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_EQ_CAP_NAME_CAP))
   ElseIf mCase = gConstCaseRENT_GROUP Then
      sRENT_GROUP_CODE = Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_RENT_GROUP_CODE_RENT))
      sRENT_GROUP_NAME = Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_RENT_GROUP_NAME_RENT))
      sRENT_EQ_TYPE_CODE = Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_EQ_TYPE_CODE_RENT))
   ElseIf mCase = gConstCasePART_TYPE Then
      sPART_TYPE_CODE = Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_PART_TYPE_CODE_PART))
      sPART_TYPE_NAME = Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_PART_TYPE_NAME_PART))
      sPART_TYPE_ID = Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_PART_TYPE_ID_PART))
   End If
   mblnCmdOK = True
   Unload Me
End If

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

Private Sub cmdExit_Click()
On Error GoTo ErrHandle

Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   Err.Raise gErrhandler.LastErrNo, "cmdExit_Click", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Activate()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Me.Caption = TITLE_NAME & Space(1) & "[" & SCREEN_ID & "]"
'   Me.Caption = "ค้นหาหมายเลขเครื่องจักรฯ" & Space(1) & "[" & "EMSS814" & "]"
   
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

Call SETUI
Call InitForm_Style(Me, True, True)
Call CenterForm(Me)
If mCase = gConstCaseTYPE_MACHINE Then
   Call InitGridType
ElseIf mCase = gConstCaseCAP_MACHINE Then
   Call InitGridCap
ElseIf mCase = gConstCaseRENT_GROUP Then
   Call InitGridRent
ElseIf mCase = gConstCasePART_TYPE Then
   Call InitGridPartType
End If

If Not LoadData Then GoTo BEFORE_EXIT
grdEX.ColumnAutoResize = True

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

Private Sub InitGridCap()
On Error GoTo ErrHandle

Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

Call Grid_Init_Default(grdEX, False, True, True)

Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสสมรรถนะ", 3, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อสมรรถนะ", 5, jgexAlignLeft)

m_TotalWidth = 8

Call CrateGrid(grdEX, m_GXColumns, m_TotalWidth)

Set mCGridEx = New CGridEX
Set mCArray = New CgrdArray
Call mCArray.init(CONST_COL_COUNT_CAP)
Call mCGridEx.InitObject(grdEX, mCArray, , False)

mCGridEx.AutoSortColumn = False
mCGridEx.NotColumnResize = True
grdEX.ColumnAutoResize = True

  

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGridCap")
   Err.Raise gErrhandler.LastErrNo, "InitGridCap", gErrhandler.LastErrMsg
End Sub


Private Function LoadData() As Boolean
On Error GoTo ErrHandle
Dim errcode As Long
LoadData = False
mblnLoadForm = False

If mCase = gConstCaseTYPE_MACHINE Then

   mOrderBy.eOrderBy = TYPE_MACHINE_NAME
   If Not LoadTypeMachine(errcode, mOrderBy.eOrderBy) Then GoTo BEFORE_EXIT     ' Default ตามชื่อ
   If errcode = RET_DATA_NOT_FOUND Then GoTo BEFORE_EXIT ' ไม่พบข้อมูลตอน Load  ครั้งแรก
   cboEng_id.Text = gConst_ORDER_MACHINE_NAME
   
ElseIf mCase = gConstCaseCAP_MACHINE Then

   mOrderBy.eOrderBy = CAP_MACHINE_NAME
   If Not LoadCapMachine(errcode, mOrderBy.eOrderBy) Then GoTo BEFORE_EXIT ' Default ตามชื่อ
   If errcode = RET_DATA_NOT_FOUND Then GoTo BEFORE_EXIT ' ไม่พบข้อมูลตอน Load  ครั้งแรก
   cboEng_id.Text = gConst_ORDER_CAP_NAME
   
ElseIf mCase = gConstCaseRENT_GROUP Then

   mOrderBy.eOrderBy = RENT_GROUP_NAME
   If Not LoadRentGroup(errcode, mOrderBy.eOrderBy) Then GoTo BEFORE_EXIT ' Default ตามชื่อ
   If errcode = RET_DATA_NOT_FOUND Then GoTo BEFORE_EXIT ' ไม่พบข้อมูลตอน Load  ครั้งแรก
   cboEng_id.Text = gConst_ORDER_RENT_GROUP_NAME
   
ElseIf mCase = gConstCasePART_TYPE Then

   mOrderBy.eOrderBy = PART_TYPE_NAME
   If Not LoadPartType(errcode, mOrderBy.eOrderBy) Then GoTo BEFORE_EXIT  ' Default ตามชื่อ
   If errcode = RET_DATA_NOT_FOUND Then GoTo BEFORE_EXIT ' ไม่พบข้อมูลตอน Load  ครั้งแรก
   cboEng_id.Text = gConst_ORDER_PART_TYPE_NAME
   
End If

mblnLoadForm = True
LoadData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function LoadRentGroup(ByRef errcode As Long, ByVal mServiceOpt As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim pData() As String
Dim i As Long
LoadRentGroup = False
mCArray.Clear
mCGridEx.DataClear

pSASD = gSaSc.SASDAlloc
If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", mServiceOpt) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE", mInputEQ_Type) Then GoTo BEFORE_EXIT

mServiceName = "E2_LstRentGroup"
If Not CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

sData = gSaSc.SASDGetValue(rcode, "RET_CODE")
If val(sData) = RET_DATA_NOT_FOUND Then
   errcode = RET_DATA_NOT_FOUND
   mCGridEx.Rebind
   LoadRentGroup = True
   Call GetResMsg(0, GetMsg(No_Data_Found), , vbInformation, MSG_TITLE_INFORMATION)
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

sData = gSaSc.SASDGetValue(rcode, "ROWS")
Rowcount = val(sData)
ReDim pData(CONST_COL_COUNT_RENT - 1) As String

For i = 0 To Rowcount - 1

   pData(CONST_EQ_TYPE_CODE_RENT) = SASDGetValue_Array(gSaSc, rcode, "EQ_TYPE_CODE", i)
   pData(CONST_RENT_GROUP_CODE_RENT) = SASDGetValue_Array(gSaSc, rcode, "RENT_GROUP_CODE", i)
   pData(CONST_RENT_GROUP_NAME_RENT) = SASDGetValue_Array(gSaSc, rcode, "RENT_GROUP_NAME", i)
   mCArray.Add pData
  
Next

mCGridEx.Rebind
LoadRentGroup = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadRentGroup")
   Err.Raise gErrhandler.LastErrNo, "LoadRentGroup", gErrhandler.LastErrMsg
End Function

Private Function LoadPartType(ByRef errcode As Long, ByVal mServiceOpt As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim pData() As String
Dim i As Long
LoadPartType = False
mCArray.Clear
mCGridEx.DataClear

pSASD = gSaSc.SASDAlloc
If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", mServiceOpt) Then GoTo BEFORE_EXIT

mServiceName = "E6_LstPartType"
If Not CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

sData = gSaSc.SASDGetValue(rcode, "RET_CODE")
If val(sData) = RET_DATA_NOT_FOUND Then
   errcode = RET_DATA_NOT_FOUND
   mCGridEx.Rebind
   LoadPartType = True
   Call GetResMsg(0, GetMsg(No_Data_Found), , vbInformation, MSG_TITLE_INFORMATION)
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

sData = gSaSc.SASDGetValue(rcode, "ROWS")
Rowcount = val(sData)
ReDim pData(CONST_COL_COUNT_RENT - 1) As String

For i = 0 To Rowcount - 1

   pData(CONST_PART_TYPE_CODE_PART) = SASDGetValue_Array(gSaSc, rcode, "PART_TYPE_CODE", i)
   pData(CONST_PART_TYPE_NAME_PART) = SASDGetValue_Array(gSaSc, rcode, "PART_TYPE_NAME", i)
   pData(CONST_PART_TYPE_ID_PART) = SASDGetValue_Array(gSaSc, rcode, "PART_TYPE_ID", i)
   mCArray.Add pData
  
Next

mCGridEx.Rebind
LoadPartType = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadPartType")
   Err.Raise gErrhandler.LastErrNo, "LoadPartType", gErrhandler.LastErrMsg
End Function


Private Sub InitGridType()
On Error GoTo ErrHandle

Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

Call Grid_Init_Default(grdEX, False, True, True)

Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสประเภทเครื่องจักรกล", 4, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อประเภทเครื่องจักรกล(ไทย)", 5, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อประเภทเครื่องจักรกล(อังกฤษ)", 5, jgexAlignLeft)

m_TotalWidth = 14

Call CrateGrid(grdEX, m_GXColumns, m_TotalWidth)

Set mCGridEx = New CGridEX
Set mCArray = New CgrdArray
Call mCArray.init(CONST_COL_COUNT_TYPE)
Call mCGridEx.InitObject(grdEX, mCArray, , False)

mCGridEx.AutoSortColumn = False
mCGridEx.NotColumnResize = False
grdEX.ColumnAutoResize = True

  

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGridType")
   Err.Raise gErrhandler.LastErrNo, "InitGridType", gErrhandler.LastErrMsg
End Sub

Private Sub InitGridRent()
On Error GoTo ErrHandle

Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

Call Grid_Init_Default(grdEX, False, True, True)

Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสกลุ่มเช่า", 3, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อกลุ่มเช่า", 5, jgexAlignLeft)

m_TotalWidth = 8

Call CrateGrid(grdEX, m_GXColumns, m_TotalWidth)

Set mCGridEx = New CGridEX
Set mCArray = New CgrdArray
Call mCArray.init(CONST_COL_COUNT_RENT)
Call mCGridEx.InitObject(grdEX, mCArray, , False)

mCGridEx.AutoSortColumn = False
mCGridEx.NotColumnResize = True
grdEX.ColumnAutoResize = True

  

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGridRent")
   Err.Raise gErrhandler.LastErrNo, "InitGridRent", gErrhandler.LastErrMsg
End Sub

Private Sub InitGridPartType()
On Error GoTo ErrHandle

Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

Call Grid_Init_Default(grdEX, False, True, True)

Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสประเภทพัสดุ", 3, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อพัสดุ", 5, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "PART_TYPE_ID", 0, jgexAlignLeft, , , False)

m_TotalWidth = 8

Call CrateGrid(grdEX, m_GXColumns, m_TotalWidth)

Set mCGridEx = New CGridEX
Set mCArray = New CgrdArray
Call mCArray.init(CONST_COL_COUNT_PART_TYPE)
Call mCGridEx.InitObject(grdEX, mCArray, , False)

mCGridEx.AutoSortColumn = False
mCGridEx.NotColumnResize = True
grdEX.ColumnAutoResize = True

  

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGridPartType")
   Err.Raise gErrhandler.LastErrNo, "InitGridPartType", gErrhandler.LastErrMsg
End Sub

Private Function LoadTypeMachine(ByRef errcode As Long, ByVal mServiceOpt As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim pData() As String
Dim i As Long
LoadTypeMachine = False
mCArray.Clear
mCGridEx.DataClear


pSASD = gSaSc.SASDAlloc
If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", mServiceOpt) Then GoTo BEFORE_EXIT

mServiceName = "E1_LstEquipType"
If Not CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

sData = gSaSc.SASDGetValue(rcode, "RET_CODE")
If val(sData) = RET_DATA_NOT_FOUND Then
   errcode = RET_DATA_NOT_FOUND
   mCGridEx.Rebind
   LoadTypeMachine = True
   Call GetResMsg(0, GetMsg(No_Data_Found), , vbInformation, MSG_TITLE_INFORMATION)
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

sData = gSaSc.SASDGetValue(rcode, "ROWS")
Rowcount = val(sData)
ReDim pData(CONST_COL_COUNT_TYPE - 1) As String

For i = 0 To Rowcount - 1
 
   pData(CONST_EQ_TYPE_CODE_TYPE) = SASDGetValue_Array(gSaSc, rcode, "EQ_TYPE_CODE", i)
   pData(CONST_EQ_TYPE_NAME_TYPE) = SASDGetValue_Array(gSaSc, rcode, "EQ_TYPE_NAME", i)
   pData(CONST_EQ_TYPE_NAME_EN_TYPE) = SASDGetValue_Array(gSaSc, rcode, "EQ_TYPE_NAME_EN", i)
   mCArray.Add pData
  
Next

mCGridEx.Rebind
LoadTypeMachine = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadTypeMachine")
   Err.Raise gErrhandler.LastErrNo, "LoadTypeMachine", gErrhandler.LastErrMsg
End Function

Private Function LoadCapMachine(ByRef errcode As Long, ByVal mServiceOpt As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim pData() As String
Dim i As Long
LoadCapMachine = False
mCArray.Clear
mCGridEx.DataClear

pSASD = gSaSc.SASDAlloc
If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", mServiceOpt) Then GoTo BEFORE_EXIT
If Trim$(mInputEQ_Type) <> "" Then
   If Not SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE", mInputEQ_Type) Then GoTo BEFORE_EXIT
End If

mServiceName = "E1_LstEquipCap"
If Not CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

sData = gSaSc.SASDGetValue(rcode, "RET_CODE")
If val(sData) = RET_DATA_NOT_FOUND Then
   errcode = RET_DATA_NOT_FOUND
   mCGridEx.Rebind
   LoadCapMachine = True
   Call GetResMsg(0, GetMsg(No_Data_Found), , vbInformation, MSG_TITLE_INFORMATION)
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

sData = gSaSc.SASDGetValue(rcode, "ROWS")
Rowcount = val(sData)
ReDim pData(CONST_COL_COUNT_CAP - 1) As String

For i = 0 To Rowcount - 1
 
   pData(CONST_EQ_CAP_CODE_CAP) = SASDGetValue_Array(gSaSc, rcode, "EQ_CAP_CODE", i)
   pData(CONST_EQ_CAP_NAME_CAP) = SASDGetValue_Array(gSaSc, rcode, "EQ_CAP_NAME", i)
   mCArray.Add pData
  
Next

mCGridEx.Rebind
LoadCapMachine = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadCapMachine")
   Err.Raise gErrhandler.LastErrNo, "LoadCapMachine", gErrhandler.LastErrMsg
End Function

Private Sub SETUI()
On Error GoTo ErrHandle

cboEng_id.Clear

If mCase = gConstCaseTYPE_MACHINE Then
   cboEng_id.AddItem gConst_ORDER_MACHINE_CODE
   cboEng_id.AddItem gConst_ORDER_MACHINE_NAME
ElseIf mCase = gConstCaseCAP_MACHINE Then
   cboEng_id.AddItem gConst_ORDER_CAP_CODE
   cboEng_id.AddItem gConst_ORDER_CAP_NAME
ElseIf mCase = gConstCaseRENT_GROUP Then
   cboEng_id.AddItem gConst_ORDER_RENT_GROUP_CODE
   cboEng_id.AddItem gConst_ORDER_RENT_GROUP_NAME
ElseIf mCase = gConstCasePART_TYPE Then
   cboEng_id.AddItem gConst_ORDER_PART_TYPE_CODE
   cboEng_id.AddItem gConst_ORDER_PART_TYPE_NAME
End If


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SETUI")
   Err.Raise gErrhandler.LastErrNo, "SETUI", gErrhandler.LastErrMsg
End Sub


Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

If Not mLock Is Nothing Then Set mLock = Nothing
If Not mCArray Is Nothing Then Set mCArray = Nothing
If Not mCGridEx Is Nothing Then Set mCGridEx = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub

Private Sub grdEX_DblClick()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
mLock.UnlockUI
Call cmdChoose_Click

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdEX_DblClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdEX_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

If KeyCode = vbKeyReturn Then
   KeyCode = 0
   mLock.UnlockUI
   Call cmdChoose_Click
End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdEX_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub KeyFindItemInGrid(grdFind As gridEx, ByVal sData As String, ByVal pCol As Long)
On Error GoTo ErrHandle
Dim iRow As Long
Dim lngResult As Long

If grdFind.ItemCount > 0 Then
   lngResult = mCArray.FindPattern(pCol, sData)
   If lngResult <> 0 Then
      grdFind.Row = lngResult
   Else
      grdFind.Row = 1
   End If
End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "KeyFindItemInGrid")
   Err.Raise gErrhandler.LastErrNo, "KeyFindItemInGrid", gErrhandler.LastErrMsg
End Sub

Private Sub txtName_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle


 If KeyCode = vbKeyReturn Then
    KeyCode = 0
    If grdEX.ItemCount < 1 Then GoTo BEFORE_EXIT
    SendKeys "{TAB}"
 End If
 

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtName_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtName_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
Dim sData As String
Dim pCol As Long

If KeyCode <> vbKeyReturn Then
   
   If mCase = gConstCaseTYPE_MACHINE Then
      If cboEng_id.listindex = 0 Then  'ตามรหัส
         pCol = CONST_EQ_TYPE_CODE_TYPE
      Else 'ตสมชื่อ
         pCol = CONST_EQ_TYPE_NAME_TYPE
      End If
   ElseIf mCase = gConstCaseCAP_MACHINE Then
      If cboEng_id.listindex = 0 Then  'ตามรหัส
         pCol = CONST_EQ_CAP_CODE_CAP
      Else 'ตสมชื่อ
         pCol = CONST_EQ_CAP_NAME_CAP
      End If
   ElseIf mCase = gConstCaseRENT_GROUP Then
      If cboEng_id.listindex = 0 Then  'ตามรหัส
         pCol = CONST_RENT_GROUP_CODE_RENT
      Else 'ตสมชื่อ
         pCol = CONST_RENT_GROUP_NAME_RENT
      End If
   ElseIf mCase = gConstCasePART_TYPE Then
      If cboEng_id.listindex = 0 Then  'ตามรหัส
         pCol = CONST_PART_TYPE_CODE_PART
      Else 'ตสมชื่อ
         pCol = CONST_PART_TYPE_NAME_PART
      End If
   End If
   sData = Trim$(txtName.Text)
   Call KeyFindItemInGrid(grdEX, sData, pCol)
   
End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtName_KeyUp")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
