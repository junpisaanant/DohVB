VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS135 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "ข้อมูลรุ่นเครื่องจักรกล"
   ClientHeight    =   6300
   ClientLeft      =   105
   ClientTop       =   675
   ClientWidth     =   10710
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6300
   ScaleWidth      =   10710
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdEnd 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   9360
      TabIndex        =   6
      Top             =   5820
      Width           =   1230
   End
   Begin VB.CommandButton cmdChoose 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   90
      TabIndex        =   5
      Top             =   5820
      Width           =   1230
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   1065
      Left            =   120
      TabIndex        =   7
      Top             =   60
      Width           =   10455
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   300
         Left            =   8400
         TabIndex        =   3
         Top             =   645
         Width           =   1335
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   300
         Left            =   8400
         TabIndex        =   2
         Top             =   285
         Width           =   1335
      End
      Begin EMS.SmartTextBox txtEng_id 
         Height          =   315
         Left            =   1620
         TabIndex        =   8
         TabStop         =   0   'False
         Top             =   255
         Width           =   615
         _ExtentX        =   1085
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         Locked          =   -1  'True
         MaxValue        =   0
         MaxLength       =   0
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
      Begin EMS.SmartTextBox txtModel_code 
         Height          =   315
         Left            =   1620
         TabIndex        =   0
         Top             =   615
         Width           =   615
         _ExtentX        =   1085
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   5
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
      Begin EMS.SmartTextBox txtEng_name 
         Height          =   315
         Left            =   2280
         TabIndex        =   9
         TabStop         =   0   'False
         Top             =   255
         Width           =   4875
         _ExtentX        =   8599
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         Locked          =   -1  'True
         MaxValue        =   0
         MaxLength       =   0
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
      Begin EMS.SmartTextBox txtModel_name 
         Height          =   315
         Left            =   2280
         TabIndex        =   1
         Top             =   615
         Width           =   4875
         _ExtentX        =   8599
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
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "รหัสรุ่นเครื่องจักรกล"
         Height          =   195
         Left            =   135
         TabIndex        =   11
         Top             =   615
         Width           =   1410
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "รหัสยี่ห้อเครื่องจักรกล"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   75
         TabIndex        =   10
         Top             =   285
         Width           =   1500
      End
   End
   Begin GridEX20.GridEX grdData 
      Height          =   4575
      Left            =   120
      TabIndex        =   4
      Top             =   1200
      Width           =   10455
      _ExtentX        =   18441
      _ExtentY        =   8070
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      PreviewRowLines =   3
      HeaderStyle     =   2
      MethodHoldFields=   -1  'True
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      ColumnsCount    =   5
      Column(1)       =   "frmEMSS135.frx":0000
      Column(2)       =   "frmEMSS135.frx":012C
      Column(3)       =   "frmEMSS135.frx":0254
      Column(4)       =   "frmEMSS135.frx":0394
      Column(5)       =   "frmEMSS135.frx":04DC
      FormatStylesCount=   7
      FormatStyle(1)  =   "frmEMSS135.frx":0640
      FormatStyle(2)  =   "frmEMSS135.frx":0720
      FormatStyle(3)  =   "frmEMSS135.frx":087C
      FormatStyle(4)  =   "frmEMSS135.frx":092C
      FormatStyle(5)  =   "frmEMSS135.frx":09E0
      FormatStyle(6)  =   "frmEMSS135.frx":0AB8
      FormatStyle(7)  =   "frmEMSS135.frx":0B70
      ImageCount      =   0
      PrinterProperties=   "frmEMSS135.frx":0B90
   End
End
Attribute VB_Name = "frmEMSS135"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS135"
Private Const SCREEN_ID = "EMSS135"
Private Const TITLE_NAME = "ค้นหาข้อมูลรุ่นเครื่องจักรกล"

Private Const CONST_COL_COUNT = 5
Private Const CONST_EQ_MAKE_CODE = 0
Private Const CONST_EQ_MODEL_CODE = 1
Private Const CONST_EQ_MODEL_NAME = 2
Private Const CONST_REMARK = 3
Private Const CONST_STATUS = 4

Private mCGridEx As CGridEX
Private mCArray As CgrdArray
Private mEQ_MAKE_CODE As String
Private mEQ_MAKE_NAME As String
Private mEQ_MODEL_CODE As String
Private mEQ_MODEL_NAME As String
Private mEng_name_id As String
Private m_Cancel As Boolean
Private mEng_name As String
Private m_OPTION_STATUS As Boolean
Private m_FRMCancel As Boolean
Public Property Let gOPTION_STATUS(pData As Boolean)
   m_OPTION_STATUS = pData
End Property


Public Property Get LoadFormCancel() As Boolean
        LoadFormCancel = m_FRMCancel
End Property
Public Property Get EQ_MAKE_CODE() As String
On Error GoTo ErrHandle

   EQ_MAKE_CODE = mEQ_MAKE_CODE
   
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_EQ_MAKE_CODE")
   Err.Raise gErrhandler.LastErrNo, "PropGet_EQ_MAKE_CODE", gErrhandler.LastErrMsg
End Property

Public Property Let EQ_MAKE_CODE(ByVal pData As String)
On Error GoTo ErrHandle

   mEQ_MAKE_CODE = pData
   
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropLet_EQ_MAKE_CODE")
   Err.Raise gErrhandler.LastErrNo, "PropLet_EQ_MAKE_CODE", gErrhandler.LastErrMsg
End Property

Public Property Get EQ_MAKE_NAME() As String
On Error GoTo ErrHandle

   EQ_MAKE_NAME = mEQ_MAKE_NAME
   
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_EQ_MAKE_NAME")
   Err.Raise gErrhandler.LastErrNo, "PropGet_EQ_MAKE_NAME", gErrhandler.LastErrMsg
End Property

Public Property Let EQ_MAKE_NAME(ByVal pData As String)
On Error GoTo ErrHandle

   mEQ_MAKE_NAME = pData
   
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropLet_EQ_MAKE_NAME")
   Err.Raise gErrhandler.LastErrNo, "PropLet_EQ_MAKE_NAME", gErrhandler.LastErrMsg
End Property



Public Property Get EQ_MODEL_CODE() As String
On Error GoTo ErrHandle

   EQ_MODEL_CODE = mEQ_MODEL_CODE
   
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_EQ_MODEL_CODE")
   Err.Raise gErrhandler.LastErrNo, "PropGet_EQ_MODEL_CODE", gErrhandler.LastErrMsg
End Property

Public Property Let EQ_MODEL_CODE(ByVal pData As String)
On Error GoTo ErrHandle

   mEQ_MODEL_CODE = pData
   
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropLet_EQ_MODEL_CODE")
   Err.Raise gErrhandler.LastErrNo, "PropLet_EQ_MODEL_CODE", gErrhandler.LastErrMsg
End Property

Public Property Get EQ_MODEL_NAME() As String
On Error GoTo ErrHandle

   EQ_MODEL_NAME = mEQ_MODEL_NAME
   
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_EQ_MODEL_NAME")
   Err.Raise gErrhandler.LastErrNo, "PropGet_EQ_MODEL_NAME", gErrhandler.LastErrMsg
End Property

Public Property Let EQ_MODEL_NAME(ByVal pData As String)
On Error GoTo ErrHandle

   mEQ_MODEL_NAME = pData
   
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropLet_EQ_MODEL_NAME")
   Err.Raise gErrhandler.LastErrNo, "PropLet_EQ_MODEL_NAME", gErrhandler.LastErrMsg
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

Public Property Get gEng_name_id() As String
On Error GoTo ErrHandle

      gEng_name_id = mEng_name_id
      
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_ggEng_name_id")
   Err.Raise gErrhandler.LastErrNo, "PropGet_gEng_name_id", gErrhandler.LastErrMsg
End Property
Public Property Get gEng_name() As String
On Error GoTo ErrHandle

      gEng_name = mEng_name
      
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_ggEng_name_id")
   Err.Raise gErrhandler.LastErrNo, "PropGet_gEng_name_id", gErrhandler.LastErrMsg
End Property

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   Call ClearField
   Call LoadDataMake
   mCArray.Clear
   mCGridEx.Rebind
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
   Err.Raise gErrhandler.LastErrNo, "cmdCancel_Click", gErrhandler.LastErrMsg
End Sub

Private Sub cmdChoose_Click()
On Error GoTo ErrHandle


   If mCArray.ItemCount <> 0 Then
      mEng_name_id = mCArray.data(grdData.RowIndex(grdData.row), 1)
      mEng_name = mCArray.data(grdData.RowIndex(grdData.row), 2)
      
      mEQ_MODEL_CODE = mCArray.data(grdData.RowIndex(grdData.row), 1)
      mEQ_MODEL_NAME = mCArray.data(grdData.RowIndex(grdData.row), 2)
      
      m_Cancel = False
      Unload Me
'   Else
'      Call GetResMsg(ERR_CODE_NO_DATA, , , vbExclamation, MSG_TITLE_EXCLAMATION)
'      mLock.UnlockUI
'      txtModel_code.SetFocus
'      GoTo BEFORE_EXIT
   End If
   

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
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not LoadData() Then
      'Call ClearField
      LoadDataMake
      mCArray.Clear
      mCGridEx.Rebind
      mLock.UnlockUI
      If txtModel_code.enabled Then txtModel_code.SetFocus
   Else
      mLock.UnlockUI
      grdData.SetFocus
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

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Me.Caption = TITLE_NAME & Space(1) & "[" & SCREEN_ID & "]"
   Call InitForm_Style(Me, True, True)
   Call initGrid
   Call LoadDataMake
    m_Cancel = True
    m_FRMCancel = False
   cmdChoose.enabled = False
   Screen.MousePointer = vbDefault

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
Set mCGridEx = New CGridEX
Set mCArray = New CgrdArray
   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสยี่ห้อ", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสรุ่น", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อรุ่นเครื่องจักรกล", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเหตุ", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ใช้งาน", 1, jgexAlignCenter)
   m_TotalWidth = 13

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)

   Call mCArray.init(CONST_COL_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)
   Call mCGridEx.Rebind
   mCGridEx.ColumnFormat(CONST_EQ_MAKE_CODE + 1) = cfNone
   mCGridEx.ColumnFormat(CONST_EQ_MODEL_CODE + 1) = cfNone
   mCGridEx.ColumnFormat(CONST_EQ_MODEL_NAME + 1) = cfNone
   mCGridEx.ColumnFormat(CONST_REMARK + 1) = cfNone
   mCGridEx.ColumnFormat(CONST_STATUS + 1) = cfNone

   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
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

Private Function LoadData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim pData() As String
Dim sCode As String
Dim sName As String
Dim aCode_Like As String
Dim sName_Like As String
Dim lRows As Long
Dim lCols As Long
Dim blnFlagOverLimitRows As Boolean
Dim bEOF As Boolean
   
   LoadData = False

   sCode = ReplaceStarWithPercent(Trim$(txtModel_code.Text), aCode_Like)
   sName = ReplaceStarWithPercent(Trim$(txtModel_name.Text), sName_Like)
   
   mCArray.Clear
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then
      Call MsgBox("SASD Clear Fail", vbCritical, "Error")
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSaSc, pSASD, "EQ_MAKE_CODE", mEQ_MAKE_CODE) Then Call MsgBox("SASD AddVar Fail [EQ_MAKE_CODE]", vbCritical, "Error"): GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EQ_MODEL_CODE_LIKE", aCode_Like) Then Call MsgBox("SASD AddVar Fail [EQ_MODEL_CODE]", vbCritical, "Error"): GoTo BEFORE_EXIT
   If Trim$(sCode) <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "EQ_MODEL_CODE", sCode) Then Call MsgBox("SASD AddVar Fail [EQ_MODEL_CODE]", vbCritical, "Error"): GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSaSc, pSASD, "EQ_MODEL_NAME_LIKE", sName_Like) Then Call MsgBox("SASD AddVar Fail [EQ_MODEL_NAME]", vbCritical, "Error"): GoTo BEFORE_EXIT
   If Trim$(sName) <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "EQ_MODEL_NAME", sName) Then Call MsgBox("SASD AddVar Fail [EQ_MODEL_NAME]", vbCritical, "Error"): GoTo BEFORE_EXIT
   End If
   '' ' If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   rcode = gSASc.CallService("E1_LstEquipModel", pSASD, 60)

'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSaSc, "E1_LstEquipModel", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   sData = gSaSc.SASDGetValue(rcode, "RET_CODE")
   If Not SASDShow_Return_Get(gSaSc, rcode) Then
      GoTo BEFORE_EXIT
   End If

   sData = gSaSc.SASDGetValue(rcode, "ROW_COUNT")
   Rowcount = val(sData)

   ReDim pData(CONST_COL_COUNT - 1) As String

   For lRows = 0 To Rowcount - 1
      lCols = 1
      sData = SASDGetValue_Array(gSaSc, rcode, "RECORD", lRows)
      
      pData(CONST_EQ_MAKE_CODE) = GetParam(sData, lCols, bEOF)
      pData(CONST_EQ_MODEL_CODE) = GetParam(sData, lCols, bEOF)
      pData(CONST_EQ_MODEL_NAME) = GetParam(sData, lCols, bEOF)
      pData(CONST_REMARK) = GetParam(sData, lCols, bEOF)
      pData(CONST_STATUS) = GetParam(sData, lCols, bEOF)
      If bEOF Then Exit For
      
      If pData(CONST_STATUS) = gSTATUS_OK Then
         pData(CONST_STATUS) = gOK
      Else
         pData(CONST_STATUS) = gCancel
      End If
      
      If m_OPTION_STATUS Then
         If pData(CONST_STATUS) = gOK Then
            mCArray.Add pData
         End If
      Else
         mCArray.Add pData
      End If
      
   Next lRows
   
   mCGridEx.Rebind
   If mCArray.ItemCount = 0 Then
      Call MsgBox(GetMsg(No_Data_Found), vbExclamation, MSG_TITLE_EXCLAMATION)
      cmdChoose.enabled = False
      GoTo BEFORE_EXIT
   End If


   LoadData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub LoadDataMake()
On Error GoTo ErrHandle

   txtEng_id.Text = mEQ_MAKE_CODE
   txtEng_name.Text = mEQ_MAKE_NAME

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataMake")
   Err.Raise gErrhandler.LastErrNo, "LoadDataMake", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set mCGridEx = Nothing
   Set mCArray = Nothing
   Set frmEMSS135 = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub

Private Sub grdData_DblClick()
On Error GoTo ErrHandle

   If mCArray.ItemCount <> 0 Then
      mEng_name_id = mCArray.data(grdData.RowIndex(grdData.row), 1)
      mEng_name = mCArray.data(grdData.RowIndex(grdData.row), 2)
      
      mEQ_MODEL_CODE = mCArray.data(grdData.RowIndex(grdData.row), 1)
      mEQ_MODEL_NAME = mCArray.data(grdData.RowIndex(grdData.row), 2)
      
      m_Cancel = False
      Unload Me
'   Else
'      Call GetResMsg(ERR_CODE_NO_DATA, , , vbExclamation, MSG_TITLE_EXCLAMATION)
'      mLock.UnlockUI
'      txtModel_code.SetFocus
'      GoTo BEFORE_EXIT
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_DblClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub grdData_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle


   If KeyCode <> 13 Then
      GoTo BEFORE_EXIT
   End If
   
   If mCArray.ItemCount <> 0 Then
      mEng_name_id = mCArray.data(grdData.RowIndex(grdData.row), 1)
      mEng_name = mCArray.data(grdData.RowIndex(grdData.row), 2)
      m_Cancel = False
      Unload Me
'   Else
'      Call GetResMsg(ERR_CODE_NO_DATA, , , vbExclamation, MSG_TITLE_EXCLAMATION)
'      mLock.UnlockUI
'      txtModel_code.SetFocus
'      GoTo BEFORE_EXIT
   End If
   
   

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtModel_code_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

      mCArray.Clear
      mCGridEx.Rebind
      cmdChoose.enabled = False
      
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtModel_code_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtModel_code_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtModel_code)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtModel_code_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "txtModel_code_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub txtModel_name_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

      mCArray.Clear
      mCGridEx.Rebind
      cmdChoose.enabled = False
      
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtModel_name_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtModel_name_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtModel_name)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtModel_name_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "txtModel_name_GotFocus", gErrhandler.LastErrMsg
End Sub
