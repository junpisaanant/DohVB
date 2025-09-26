VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS130 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ข้อมูลรหัสยี่ห้อเครื่องจักรกล"
   ClientHeight    =   6810
   ClientLeft      =   270
   ClientTop       =   2430
   ClientWidth     =   10710
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6810
   ScaleWidth      =   10710
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   1485
      Left            =   60
      TabIndex        =   8
      Top             =   0
      Width           =   10515
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   300
         Left            =   8895
         TabIndex        =   3
         Top             =   285
         Width           =   1335
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   300
         Left            =   8895
         TabIndex        =   4
         Top             =   660
         Width           =   1335
      End
      Begin EMS.SmartTextBox txtBrand_id 
         Height          =   315
         Left            =   2445
         TabIndex        =   0
         Top             =   255
         Width           =   870
         _ExtentX        =   1535
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   3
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
      Begin EMS.SmartTextBox txtBrand_name 
         Height          =   315
         Left            =   2445
         TabIndex        =   1
         Top             =   615
         Width           =   6135
         _ExtentX        =   10821
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   50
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
      Begin EMS.SmartTextBox txtBrand_name_eng 
         Height          =   315
         Left            =   2445
         TabIndex        =   2
         Top             =   975
         Width           =   6135
         _ExtentX        =   10821
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   50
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
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ชื่อยี่ห้อเครื่องจักรกลภาษาอังกฤษ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   75
         TabIndex        =   11
         Top             =   975
         Width           =   2280
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "รหัสยี่ห้อเครื่องจักรกล"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   870
         TabIndex        =   10
         Top             =   255
         Width           =   1500
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ชื่อยี่ห้อเครื่องจักรกลภาษาไทย"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   270
         TabIndex        =   9
         Top             =   615
         Width           =   2085
      End
   End
   Begin VB.CommandButton cmdChoose 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   60
      TabIndex        =   6
      Top             =   6375
      Width           =   1230
   End
   Begin VB.CommandButton cmdEnd 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   9420
      TabIndex        =   7
      Top             =   6375
      Width           =   1230
   End
   Begin GridEX20.GridEX GridMake 
      Height          =   4785
      Left            =   60
      TabIndex        =   5
      Top             =   1500
      Width           =   10605
      _ExtentX        =   18706
      _ExtentY        =   8440
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      TabKeyBehavior  =   1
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
      Column(1)       =   "frmEMSS130.frx":0000
      Column(2)       =   "frmEMSS130.frx":0144
      Column(3)       =   "frmEMSS130.frx":0284
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS130.frx":03C8
      FormatStyle(2)  =   "frmEMSS130.frx":0524
      FormatStyle(3)  =   "frmEMSS130.frx":05D4
      FormatStyle(4)  =   "frmEMSS130.frx":0688
      FormatStyle(5)  =   "frmEMSS130.frx":0760
      FormatStyle(6)  =   "frmEMSS130.frx":0818
      ImageCount      =   0
      PrinterProperties=   "frmEMSS130.frx":08F8
   End
End
Attribute VB_Name = "frmEMSS130"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS130"
Private Const SCREEN_ID = "EMSS130"
Private Const TITLE_NAME = "ข้อมูลยี่ห้อเครื่องจักรกล"

Private Const CONST_COL_COUNT = 4
Private Const CONST_MAKE_CODE = 0
Private Const CONST_MAKE_TH_NAME = 1
Private Const CONST_MAKE_EN_NAME = 2
Private Const CONST_MAKE_USED = 3

Private mlRowCount As Long
Private msData() As String

Private mGridEX As CGridEX
Private mArray As CgrdArray
Private m_Cancel As Boolean
Private mBrandId As String
Private mBrandname As String
'Private mEqMakeCode As String
'Private mEqMakeName As String
Private m_OPTION_STATUS As Boolean
Private m_FRMCancel As Boolean
'Public Property Get gEQ_MAKE_CODE() As String
'   gEQ_MAKE_CODE = mEqMakeCode
'End Property
'Public Property Get gEQ_MAKE_NAME() As String
'   gEQ_MAKE_NAME = mEqMakeName
'End Property

Public Property Get LoadFormCancel() As Boolean
        LoadFormCancel = m_FRMCancel
End Property

Public Property Let gOPTION_STATUS(pData As Boolean)
   m_OPTION_STATUS = pData
End Property
Public Property Get SelectCancel() As Boolean
On Error GoTo ErrHandle
        SelectCancel = m_Cancel
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_SelectCancel")
   Err.Raise gErrhandler.LastErrNo, "PropGet_SelectCancel", gErrhandler.LastErrMsg
End Property

Public Property Get gBrandId() As String
On Error GoTo ErrHandle
      gBrandId = mBrandId
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_gBrandId")
   Err.Raise gErrhandler.LastErrNo, "PropGet_gBrandId", gErrhandler.LastErrMsg
End Property

Public Property Get gBrandName() As String
On Error GoTo ErrHandle
      gBrandName = mBrandname
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_gBrandName")
   Err.Raise gErrhandler.LastErrNo, "PropGet_gBrandName", gErrhandler.LastErrMsg
End Property

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClearField
   mArray.Clear
   mGridEX.Rebind
   mLock.UnlockUI
   txtBrand_id.SetFocus
   
   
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

   If mArray.ItemCount <> 0 Then
      mBrandId = mArray.data(GridMake.RowIndex(GridMake.row), 0)
      mBrandname = mArray.data(GridMake.RowIndex(GridMake.row), 1)
      'mEqMakeCode = mArray.Data(GridMake.RowIndex(GridMake.Row), 0)
      'mEqMakeName = mArray.Data(GridMake.RowIndex(GridMake.Row), 1)
      m_Cancel = False
      Unload Me
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdChoose_Click")
   Err.Raise gErrhandler.LastErrNo, "cmdChoose_Click", gErrhandler.LastErrMsg
End Sub

Private Sub cmdEnd_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   m_Cancel = True
   Unload Me
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdEnd_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
Dim Errcode As Long

   If Not mLock.LockUI Then
      Exit Sub
   End If
   If Not ValidateData Then
      Call ClearField
      cmdChoose.enabled = False
      mArray.Clear
      mGridEX.Rebind
      txtBrand_id.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Not LoadData(Errcode) Then
      cmdChoose.enabled = False
      Call ClearField
      mArray.Clear
      mGridEX.Rebind
      txtBrand_id.SetFocus
   Else '
      mLock.UnlockUI
      GridMake.SetFocus
      cmdChoose.enabled = True
   End If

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

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
ValidateData = False

   If Trim$(txtBrand_id.Text) = "" And Trim$(txtBrand_name.Text) = "" And Trim$(txtBrand_name_eng.Text) = "" Then
      Call GetResMsg(0, GetMsg(Require_Condition), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtBrand_id.SetFocus
      GoTo BEFORE_EXIT
   End If
   
ValidateData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function


Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Call InitForm_Style(Me, True, True, True)

   Me.Caption = TITLE_NAME & Space(1) & "[" & SCREEN_ID & "]"
   Set mGridEX = New CGridEX
   Set mArray = New CgrdArray
   Call initGrid
   m_Cancel = True
   cmdChoose.enabled = False
   m_FRMCancel = False
   'BUDGET_EQUIP_TYPE = gSelectBudget
   'With cmdDate
      '.Item(0).Picture = LoadResPicture("CALENDAR", 0)
      '.Item(1).Picture = LoadResPicture("CALENDAR", 0)
   'End With
   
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


Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

Call Grid_Init_Default(GridMake, False, True, True)

Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสยี่ห้อเครื่องจักรกล", 3, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อยี่ห้อเครื่องจักรกลภาษาไทย", 6, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อยี่ห้อเครื่องจักรกลภาษาอังกฤษ", 6, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ใช้งาน", 2, jgexAlignCenter)

m_TotalWidth = 17
   
Call CrateGrid(GridMake, m_GXColumns, m_TotalWidth, 300)

Call mArray.init(CONST_COL_COUNT)
Call mGridEX.InitObject(GridMake, mArray, , False)

mGridEX.AutoSortColumn = False
mGridEX.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub




'Private Sub InitGrid()
'On Error GoTo ErrHandle
'Dim m_ColCount As Long
'Dim m_GXColumns() As GXColumn
'Dim m_TotalWidth As Long
'
'Call Grid_Init_Default(GridMake, False, True, True)
'
'Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสยี่ห้อเครื่องจักรกล", 3, jgexAlignCenter)
'Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อยี่ห้อเครื่องจักรกลภาษาไทย", 6, jgexAlignLeft)
'Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อยี่ห้อเครื่องจักรกลภาษาอังกฤษ", 6, jgexAlignLeft)
'Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ใช้งาน", 1, jgexAlignCenter)
'
'm_TotalWidth = 16
'
'Call CrateGrid(GridMake, m_GXColumns, m_TotalWidth, 600)
'
'Call mArray.Init(4)
'Call mGridEX.InitObject(GridMake, mArray, , True)
'
'mGridEX.ColumnFormat(1) = cfNone
'mGridEX.ColumnFormat(2) = cfNone
'mGridEX.ColumnFormat(3) = cfNone
'mGridEX.ColumnFormat(4) = cfNone
'mGridEX.AutoSortColumn = False
'mGridEX.NotColumnResize = True
'
'BEFORE_EXIT:
'   Exit Sub
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
'   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
'End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle
  Unload Me
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   Err.Raise gErrhandler.LastErrNo, "cmdExit_Click", gErrhandler.LastErrMsg
End Sub

Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control
            
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.Text = ""
      End If
   Next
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
   Set frmEMSS130 = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub

Private Function LoadData(ByRef Errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim sChek As String
Dim pData() As String
Dim lRows As Long
Dim lCols As Long
Dim sBrandId As String
Dim sBrandName As String
Dim sBrandNameEng As String
Dim sNamethai_Like As String
Dim sNameEng_Like As String
Dim blnFlagOverLimitRows As Boolean
Dim bEOF As Boolean

sBrandId = Trim$(txtBrand_id.Text)
sBrandName = ReplaceStarWithPercent(Trim$(txtBrand_name.Text), sNamethai_Like)
sBrandNameEng = ReplaceStarWithPercent(Trim$(txtBrand_name_eng.Text), sNameEng_Like)

LoadData = False

   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   'input Data
   
   If Trim$(sBrandId) <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "EQ_MAKE_CODE", sBrandId) Then GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSaSc, pSASD, "EQ_MAKE_NAME_LIKE", sNamethai_Like) Then GoTo BEFORE_EXIT
   If Trim$(sBrandName) <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "EQ_MAKE_NAME", sBrandName) Then GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSaSc, pSASD, "EQ_MAKE_NAME_EN_LIKE", sNameEng_Like) Then GoTo BEFORE_EXIT
   If Trim$(sBrandNameEng) <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "EQ_MAKE_NAME_EN", sBrandNameEng) Then GoTo BEFORE_EXIT
   End If
   ' ' ' If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   rcode = gSASc.CallService("E1_LstEquipMake", pSASD, 60)
'
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSaSc, "E1_LstEquipMake", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   sData = gSaSc.SASDGetValue(rcode, "RET_CODE")
   If Not SASDShow_Return_Get(gSaSc, rcode) Then
      GoTo BEFORE_EXIT
   End If

   'Output Data
   mArray.Clear
   ReDim pData(CONST_COL_COUNT - 1) As String
   
   sData = gSaSc.SASDGetValue(rcode, "ROW_COUNT")
   Rowcount = val(sData)
   
   For lRows = 0 To Rowcount - 1
      lCols = 1
      sData = SASDGetValue_Array(gSaSc, rcode, "RECORD", lRows)
      
      pData(CONST_MAKE_CODE) = GetParam(sData, lCols, bEOF)
      pData(CONST_MAKE_TH_NAME) = GetParam(sData, lCols, bEOF)
      pData(CONST_MAKE_EN_NAME) = GetParam(sData, lCols, bEOF)
      pData(CONST_MAKE_USED) = GetParam(sData, lCols, bEOF)
      If bEOF Then Exit For
            
      If pData(CONST_MAKE_USED) = gSTATUS_OK Then
         pData(CONST_MAKE_USED) = gOK
      Else
         pData(CONST_MAKE_USED) = gCancel
      End If
      
      If m_OPTION_STATUS Then
         If pData(CONST_MAKE_USED) = gOK Then mArray.Add pData
      Else
         mArray.Add pData
      End If
   Next lRows
   mGridEX.Rebind
   
   If mArray.ItemCount = 0 Then
      Call MsgBox(GetMsg(No_Data_Found), vbExclamation, MSG_TITLE_EXCLAMATION)
      cmdChoose.enabled = False
      GoTo BEFORE_EXIT
   End If


   LoadData = True

   Call gSaSc.SASDFree(pSASD)

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function
Private Sub GridMake_DblClick()
On Error GoTo ErrHandle


   If mArray.ItemCount <> 0 Then
      mBrandId = mArray.data(GridMake.RowIndex(GridMake.row), 0)
      mBrandname = mArray.data(GridMake.RowIndex(GridMake.row), 1)
      m_Cancel = False
      Unload Me
   End If
   

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GridMake_DblClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub GridMake_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle

   If KeyCode = 13 Then
      If mArray.ItemCount <> 0 Then
         mBrandId = mArray.data(GridMake.RowIndex(GridMake.row), 0)
         mBrandname = mArray.data(GridMake.RowIndex(GridMake.row), 1)
         m_Cancel = False
         Unload Me
      End If
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GridMake_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtBrand_id_Change()
On Error GoTo ErrHandle
   mArray.Clear
   mGridEX.Rebind
   cmdChoose.enabled = False
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtBrand_id_Change")
   Err.Raise gErrhandler.LastErrNo, "txtBrand_id_Change", gErrhandler.LastErrMsg
End Sub

Private Sub txtBrand_id_GotFocus()
On Error GoTo ErrHandle

    Call SetHighLightTextBox(txtBrand_id)
    
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtBrand_id_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "txtBrand_id_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub txtBrand_name_Change()
On Error GoTo ErrHandle
   mArray.Clear
   mGridEX.Rebind
   cmdChoose.enabled = False
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtBrand_name_Change")
   Err.Raise gErrhandler.LastErrNo, "txtBrand_name_Change", gErrhandler.LastErrMsg
End Sub

Private Sub txtBrand_name_eng_Change()
On Error GoTo ErrHandle
   mArray.Clear
   mGridEX.Rebind
   cmdChoose.enabled = False
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtBrand_name_eng_Change")
   Err.Raise gErrhandler.LastErrNo, "txtBrand_name_eng_Change", gErrhandler.LastErrMsg
End Sub

Private Sub txtBrand_name_eng_GotFocus()
On Error GoTo ErrHandle
 Call SetHighLightTextBox(txtBrand_name_eng)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtBrand_name_eng_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "txtBrand_name_eng_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub txtBrand_name_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtBrand_name)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtBrand_name_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "txtBrand_name_GotFocus", gErrhandler.LastErrMsg
End Sub
