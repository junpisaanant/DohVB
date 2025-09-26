VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS312 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   $"frmEMSS312.frx":0000
   ClientHeight    =   6900
   ClientLeft      =   1680
   ClientTop       =   2340
   ClientWidth     =   11655
   LinkTopic       =   "Form2"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6900
   ScaleWidth      =   11655
   ShowInTaskbar   =   0   'False
   Begin VB.Frame fraHH 
      BackColor       =   &H00FFFFFF&
      Height          =   6855
      Left            =   0
      TabIndex        =   11
      Top             =   0
      Width           =   11655
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   300
         Left            =   2400
         TabIndex        =   9
         Top             =   6420
         Width           =   1100
      End
      Begin VB.CommandButton cmdDelete 
         Caption         =   "ลบ"
         Height          =   300
         Left            =   1260
         TabIndex        =   8
         Top             =   6420
         Width           =   1100
      End
      Begin VB.CommandButton cmdAdd 
         Caption         =   "เพิ่ม"
         Height          =   300
         Left            =   120
         TabIndex        =   7
         Top             =   6420
         Width           =   1100
      End
      Begin VB.CommandButton cmdExit 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ออก"
         Height          =   300
         Left            =   10440
         TabIndex        =   10
         Top             =   6420
         Width           =   1100
      End
      Begin VB.CommandButton cmdModelID 
         Caption         =   "..."
         Height          =   300
         Left            =   2580
         TabIndex        =   1
         Top             =   360
         Width           =   300
      End
      Begin VB.Frame fraH 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   5175
         Left            =   120
         TabIndex        =   5
         Top             =   1200
         Width           =   11415
         Begin GridEX20.GridEX grdData 
            Height          =   4935
            Left            =   120
            TabIndex        =   6
            Top             =   120
            Width           =   11175
            _ExtentX        =   19711
            _ExtentY        =   8705
            Version         =   "2.0"
            BoundColumnIndex=   ""
            ReplaceColumnIndex=   ""
            EmptyRows       =   -1  'True
            MethodHoldFields=   -1  'True
            AllowColumnDrag =   0   'False
            AllowEdit       =   0   'False
            GroupByBoxVisible=   0   'False
            DataMode        =   99
            ColumnHeaderHeight=   285
            IntProp1        =   0
            IntProp2        =   0
            IntProp7        =   0
            ColumnsCount    =   6
            Column(1)       =   "frmEMSS312.frx":0005
            Column(2)       =   "frmEMSS312.frx":0129
            Column(3)       =   "frmEMSS312.frx":0225
            Column(4)       =   "frmEMSS312.frx":0329
            Column(5)       =   "frmEMSS312.frx":0421
            Column(6)       =   "frmEMSS312.frx":0521
            FormatStylesCount=   6
            FormatStyle(1)  =   "frmEMSS312.frx":0625
            FormatStyle(2)  =   "frmEMSS312.frx":0781
            FormatStyle(3)  =   "frmEMSS312.frx":0831
            FormatStyle(4)  =   "frmEMSS312.frx":08E5
            FormatStyle(5)  =   "frmEMSS312.frx":09BD
            FormatStyle(6)  =   "frmEMSS312.frx":0A75
            ImageCount      =   0
            PrinterProperties=   "frmEMSS312.frx":0B55
         End
      End
      Begin EMS.SmartTextBox txtModelName 
         Height          =   315
         Left            =   4980
         TabIndex        =   2
         Top             =   360
         Width           =   6495
         _ExtentX        =   11456
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   0
         Enabled         =   0   'False
         MaxValue        =   0
         MaxLength       =   0
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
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
      Begin EMS.SmartTextBox txtModelCycle 
         Height          =   315
         Left            =   4980
         TabIndex        =   3
         Top             =   720
         Width           =   1395
         _ExtentX        =   2461
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   0
         Enabled         =   0   'False
         MaxValue        =   0
         MaxLength       =   0
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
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
      Begin EMS.SmartTextBox txtModelType 
         Height          =   315
         Left            =   7830
         TabIndex        =   4
         Top             =   720
         Width           =   3645
         _ExtentX        =   6429
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   0
         Enabled         =   0   'False
         MaxValue        =   0
         MaxLength       =   0
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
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
      Begin EMS.SmartTextBox txtModelCode 
         Height          =   315
         Left            =   1920
         TabIndex        =   0
         Top             =   360
         Width           =   615
         _ExtentX        =   1085
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   10
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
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
      Begin VB.Label lblModelType 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ชนิดเครื่องจักรกล"
         Height          =   255
         Left            =   6510
         TabIndex        =   15
         Top             =   720
         Width           =   1275
      End
      Begin VB.Label lblModelName 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ชื่อรูปแบบบริการหล่อลื่น"
         Height          =   315
         Left            =   3180
         TabIndex        =   14
         Top             =   360
         Width           =   1755
      End
      Begin VB.Label lblModelID 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "รหัสรูปแบบบริการหล่อลื่น"
         ForeColor       =   &H000000FF&
         Height          =   255
         Left            =   120
         TabIndex        =   13
         Top             =   360
         Width           =   1815
      End
      Begin VB.Label lblModelCycle 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "รอบบริการ"
         Height          =   255
         Left            =   4140
         TabIndex        =   12
         Top             =   720
         Width           =   795
      End
   End
End
Attribute VB_Name = "frmEMSS312"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const CONST_COL_COUNT = 7 '12

Private Const CONST_NO = 0
Private Const CONST_EQ_MAKE_CODE = 1
Private Const CONST_EQ_MAKE_NAME = 2
Private Const CONST_EQ_MODEL_CODE = 3
Private Const CONST_EQ_MODEL_NAME = 4
Private Const CONST_CREATE_USER = 5
Private Const CONST_CREATE_DATE = 6

Private Const MAKE_AND_MODEL_LUBRICATE_ADD = "1"
Private Const MAKE_AND_MODEL_LUBRICATE_DELETE = "2"

'Private Const CONST_SP_ID = 6
'Private Const CONST_SP_DESC = 7
'Private Const CONST_MODEL_CODE = 8
'Private Const CONST_MODEL_NAME = 9
'Private Const CONST_LUBRICATE_CYCLE = 10

Private mCArray As CgrdArray
Private mCGridEx As CGridEX

Private mModelID As String
Private mMode As Enum_ScrMode
Private mRecordCount As Long

Private mScreenNo As String
Private Const MODULE_NAME = "frmEMSS312"
Private mLock As New clsLockUI
Private Const FORM_TITLE = "กำหนดรูปแบบบริการหล่อลื่นกับรุ่นและยี่ห้อ"

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle

   frmEMSS312b.FormCall = Me
   frmEMSS312b.ServiceOption = MAKE_AND_MODEL_LUBRICATE_ADD
   frmEMSS312b.show vbModal
   
   If mRecordCount > 0 Then
      mMode = Ready
   Else
      mMode = Initial
   End If
   Call SetLocalMode
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdAdd_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDelete_Click()
On Error GoTo ErrHandle

   frmEMSS312c.FormCall = Me
   frmEMSS312c.ServiceOption = MAKE_AND_MODEL_LUBRICATE_DELETE
   frmEMSS312c.show vbModal
   
   If mRecordCount > 0 Then
      mMode = Ready
   Else
      mMode = Initial
   End If
   Call SetLocalMode
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDelete_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdModelID_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not SelectModel Then
      GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdModelID_Click")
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
   
   If Not SelectModel Then
      GoTo BEFORE_EXIT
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

Private Sub cmdExit_Click()
On Error GoTo ErrHandle
   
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

Private Sub Form_Activate()
On Error GoTo ErrHandle

   frmMain.cStatusBar1.FormNo = mScreenNo
   frmMain.lblScreenName.Caption = FORM_TITLE

BEFORE_EXIT:
   Exit Sub
ErrHandle:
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

   mScreenNo = SCREENNO(MODULE_NAME) & "-C"
   Me.tag = mScreenNo
   cmdAdd.tag = "ADD"
   cmdDelete.tag = "DELETE"
   cmdSearch.tag = "SEARCH"
   cmdModelID.tag = "SEARCH"
   
   Call InitForm_Style(Me)
   Call InitGrid
   
   mMode = -1
   Call SetLocalMode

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

   Set mLock = Nothing
   Set frmEMSS312 = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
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

   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, False)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสยี่ห้อ", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อยี่ห้อ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสรุ่น", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อรุ่น", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้ปรับปรุง", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ปรับปรุง", 3, jgexAlignCenter)

   'Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "SP_ID", 0, jgexAlignCenter, jgexNoButton, , False)
   'Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "SP_DESC", 0, jgexAlignCenter, jgexNoButton, , False)
   'Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "MODEL_CODE", 0, jgexAlignCenter, jgexNoButton, , False)
   'Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "MODEL_NAME", 0, jgexAlignCenter, jgexNoButton, , False)
   'Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "LUBRICATE_CYCLE", 0, jgexAlignCenter, jgexNoButton, , False)

   m_TotalWidth = 17

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   Call mCArray.init(CONST_COL_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)

   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = False
   grdData.ColumnAutoResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Function InsertModelMap() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim strStatus As String

   InsertModelMap = False
   
   strServiceName = "E3_InsModelMap"
   
   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
'   If Not SASDAddVar(gSASc, lngSin, "DOH_ID", mDOH_ID) Then
'      GoTo BEFORE_EXIT
'   End If
'   If Not SASDAddVar(gSASc, lngSin, "REMARK", Trim$(txtRemark.Text)) Then
'      GoTo BEFORE_EXIT
'   End If
   
   If Not CallService(gSaSc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_Insert(gSaSc, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   InsertModelMap = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "InsertModelMap")
   err.Raise gErrhandler.LastErrNo, "InsertModelMap", gErrhandler.LastErrMsg
End Function

Public Function ListModelMap() As Boolean
On Error GoTo ErrHandle
   
   Dim i As Long
   Dim lngRow As Long
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim pData() As String

   ListModelMap = False
   
   strServiceName = "E3_LstModelMap"
   
   mCArray.Clear
   
   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSaSc, lngSin, "MODEL_CODE", Trim$(txtModelCode.Text)) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSaSc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_List(gSaSc, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   mRecordCount = val(gSaSc.SASDGetValue(lngSout, "RECORD_COUNT"))
   ReDim pData(CONST_COL_COUNT - 1) As String
   
   For i = 1 To mRecordCount
   
      lngRow = i - 1
      
      pData(CONST_NO) = CStr(i)
      pData(CONST_EQ_MAKE_CODE) = SASDGetValue_Array(gSaSc, lngSout, "EQ_MAKE_CODE", lngRow)
      pData(CONST_EQ_MAKE_NAME) = SASDGetValue_Array(gSaSc, lngSout, "EQ_MAKE_NAME", lngRow)
      pData(CONST_EQ_MODEL_NAME) = SASDGetValue_Array(gSaSc, lngSout, "EQ_MODEL_NAME", lngRow)
      pData(CONST_CREATE_USER) = SASDGetValue_Array(gSaSc, lngSout, "CREATE_USER", lngRow)
      pData(CONST_CREATE_DATE) = UserDateToThai(SASDGetValue_Array(gSaSc, lngSout, "CREATE_DATETIME", lngRow))
      
      'pData(CONST_SP_ID) = SASDGetValue_Array(gSASc, lngSout, "SP_ID", lngRow)
      'pData(CONST_SP_DESC) = SASDGetValue_Array(gSASc, lngSout, "SP_DESC", lngRow)
      'pData(CONST_MODEL_CODE) = SASDGetValue_Array(gSASc, lngSout, "MODEL_CODE", lngRow)
      'pData(CONST_MODEL_NAME) = SASDGetValue_Array(gSASc, lngSout, "MODEL_NAME", lngRow)
      'pData(CONST_LUBRICATE_CYCLE) = SASDGetValue_Array(gSASc, lngSout, "LUBRICATE_CYCLE", lngRow)
      pData(CONST_EQ_MODEL_CODE) = SASDGetValue_Array(gSaSc, lngSout, "EQ_MODEL_CODE", lngRow)
      
      If Not mCArray.Add(pData) Then
         GoTo BEFORE_EXIT
      End If
      
   Next i
   
   mCGridEx.Rebind
   grdData.ColumnAutoResize = True
   
   ListModelMap = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "ListModelMap")
   err.Raise gErrhandler.LastErrNo, "ListModelMap", gErrhandler.LastErrMsg
End Function

Private Sub SetFocusGrid(pLastMode As Enum_ScrMode, pID As String)
On Error GoTo ErrHandle

   Dim lngResult As Long

   If pLastMode = Add Then
      lngResult = mCArray.FindItem(CONST_EQ_MODEL_CODE, pID)
   ElseIf pLastMode = Edit Then
      lngResult = mCArray.FindItem(CONST_EQ_MODEL_CODE, pID)
   End If
   
   If lngResult > 0 Then
      grdData.Row = lngResult
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetFocusGrid")
   err.Raise gErrhandler.LastErrNo, "SetFocusGrid", gErrhandler.LastErrMsg
End Sub

Private Sub SetLocalMode()
On Error GoTo ErrHandle

   If mMode = Initial Then
      cmdAdd.Visible = True
      cmdDelete.Visible = False
      
   ElseIf mMode = Ready Then
      cmdAdd.Visible = True
      cmdDelete.Visible = True
      
   ElseIf mMode = -1 Then
      cmdAdd.Visible = False
      cmdDelete.Visible = False
      
      txtModelName.Text = ""
      txtModelCycle.Text = ""
      txtModelType.Text = ""
      
      Call mCArray.Clear
      Call mCGridEx.Rebind
      grdData.ColumnAutoResize = True
      
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub


Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

   ValidateData = False
   
   '--- ถ้า mskMachineID key ไม่ได้ >> เปลี่ยนเป็น text
'   If Len(txtMachineType.Text) = 0 Or Len(mDOH_ID) = 0 Then
'      MsgBox GetMsg(Missing_Data, "หมายเลขเครื่องจักรกล"), vbExclamation, MSG_TITLE_EXCLAMATION
'      Me.Enabled = True
'      If cmdMachineID.Enabled = True Then
'         cmdMachineID.SetFocus
'      End If
'      GoTo BEFORE_EXIT
'   End If
   
   ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Function SelectModel() As Boolean
On Error GoTo ErrHandle

   Dim blnSelect As Boolean
   Dim strID As String
   Dim strCode As String

   SelectModel = False

   frmEMSS_304.show vbModal
      blnSelect = frmEMSS_304.Get_Select
      strCode = frmEMSS_304.Get_ModelCode
      strID = frmEMSS_304.Get_ModelID
   Unload frmEMSS_304
   
   If blnSelect Then
   
      txtModelCode.Text = strCode
      mModelID = strCode
      If Not GetModel Then
         GoTo BEFORE_EXIT
      End If

      If Len(txtModelName.Text) > 0 Then
          mMode = Initial
      Else
          mMode = -1
      End If
      
      If Not ListModelMap Then
         GoTo BEFORE_EXIT
      End If
      If mRecordCount > 0 Then
         mMode = Ready
      End If
      
      Call SetLocalMode
   
   End If
   
   Me.Enabled = True
   If txtModelCode.Enabled Then
      txtModelCode.SetFocus
   End If

   SelectModel = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectModel")
   err.Raise gErrhandler.LastErrNo, "SelectModel", gErrhandler.LastErrMsg
End Function

Private Function GetModel() As Boolean
On Error GoTo ErrHandle

   Dim i As Long
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim blnStatus As Boolean

   GetModel = False
   
   strServiceName = "E3_GetModel"

   lngSin = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If

'   If Not SASDAddVar(gSASc, lngSin, "MODEL_ID", mModelID) Then
'      GoTo BEFORE_EXIT
'   End If

   If Not SASDAddVar(gSaSc, lngSin, "MODEL_CODE", Trim$(txtModelCode.Text)) Then
      GoTo BEFORE_EXIT
   End If

   If Not CallService(gSaSc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_Get(gSaSc, lngSout, , , , "รูปแบบบริการ") Then
      GoTo BEFORE_EXIT
   End If

   mModelID = gSaSc.SASDGetValue(lngSout, "MODEL_ID")
   txtModelCode.Text = gSaSc.SASDGetValue(lngSout, "MODEL_CODE")
   txtModelName.Text = gSaSc.SASDGetValue(lngSout, "MODEL_NAME")
   txtModelCycle.Text = gSaSc.SASDGetValue(lngSout, "LUBRICATE_CYCLE")
   txtModelType.Text = gSaSc.SASDGetValue(lngSout, "SP_DESC")
   blnStatus = (gSaSc.SASDGetValue(lngSout, "STATUS") = "Y")
   If blnStatus Then
      cmdAdd.Enabled = cBoolTag(cmdAdd.tag)
   Else
      cmdAdd.Enabled = False
   End If
   
   GetModel = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetModel")
   err.Raise gErrhandler.LastErrNo, "GetModel", gErrhandler.LastErrMsg
End Function

Private Sub txtModelCode_Change()
On Error GoTo ErrHandle

   mMode = -1
   Call SetLocalMode

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtModelCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtModelCode_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtModelCode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtModelCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtModelCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyAscii <> 13 Then
      GoTo BEFORE_EXIT
   End If
   
   txtModelCode.Text = Trim$(txtModelCode.Text)
   If Len(txtModelCode.Text) = 0 Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CheckKeyPress_Permission(cmdModelID.tag, KeyAscii) Then
      GoTo BEFORE_EXIT
   End If

   If Not GetModel Then
      GoTo BEFORE_EXIT
   End If
   If Len(txtModelName.Text) > 0 Then
       mMode = Initial
   Else
       mMode = -1
   End If

   If Not ListModelMap Then
      GoTo BEFORE_EXIT
   End If
   If mRecordCount > 0 Then
      mMode = Ready
   End If
   
   Call SetLocalMode
   Call SetHighLightTextBox(txtModelCode)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   If txtModelCode.Enabled Then
      txtModelCode.SetFocus
   End If
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtModelCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Public Property Get ModelID()
   ModelID = mModelID
End Property
