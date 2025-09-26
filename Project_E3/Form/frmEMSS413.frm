VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS413 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   $"frmEMSS413.frx":0000
   ClientHeight    =   6900
   ClientLeft      =   1425
   ClientTop       =   2160
   ClientWidth     =   11655
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6900
   ScaleWidth      =   11655
   ShowInTaskbar   =   0   'False
   Begin VB.Frame fraHH 
      BackColor       =   &H00FFFFFF&
      Height          =   6855
      Left            =   0
      TabIndex        =   9
      Top             =   0
      Width           =   11655
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   300
         Left            =   2400
         TabIndex        =   7
         Top             =   6420
         Width           =   1100
      End
      Begin VB.CommandButton cmdDelete 
         Caption         =   "ลบ"
         Height          =   300
         Left            =   1260
         TabIndex        =   6
         Top             =   6420
         Width           =   1100
      End
      Begin VB.CommandButton cmdAdd 
         Caption         =   "เพิ่ม"
         Height          =   300
         Left            =   120
         TabIndex        =   5
         Top             =   6420
         Width           =   1100
      End
      Begin VB.CommandButton cmdExit 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ออก"
         Height          =   300
         Left            =   10440
         TabIndex        =   8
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
         TabIndex        =   10
         Top             =   1200
         Width           =   11415
         Begin GridEX20.GridEX grdData 
            Height          =   4935
            Left            =   120
            TabIndex        =   4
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
            Column(1)       =   "frmEMSS413.frx":0005
            Column(2)       =   "frmEMSS413.frx":0129
            Column(3)       =   "frmEMSS413.frx":0225
            Column(4)       =   "frmEMSS413.frx":0329
            Column(5)       =   "frmEMSS413.frx":0421
            Column(6)       =   "frmEMSS413.frx":0521
            FormatStylesCount=   6
            FormatStyle(1)  =   "frmEMSS413.frx":0625
            FormatStyle(2)  =   "frmEMSS413.frx":0781
            FormatStyle(3)  =   "frmEMSS413.frx":0831
            FormatStyle(4)  =   "frmEMSS413.frx":08E5
            FormatStyle(5)  =   "frmEMSS413.frx":09BD
            FormatStyle(6)  =   "frmEMSS413.frx":0A75
            ImageCount      =   0
            PrinterProperties=   "frmEMSS413.frx":0B55
         End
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
      Begin EMS.SmartTextBox txtModelType 
         Height          =   315
         Left            =   9030
         TabIndex        =   3
         Top             =   720
         Width           =   2475
         _ExtentX        =   4366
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
      Begin VB.Label lblModelType 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ชนิดเครื่องจักรกล"
         Height          =   195
         Left            =   7590
         TabIndex        =   13
         Top             =   720
         Width           =   1245
      End
      Begin VB.Label lblModelName 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ชื่อรูปแบบการซ่อมบำรุง"
         Height          =   315
         Left            =   3180
         TabIndex        =   12
         Top             =   360
         Width           =   1755
      End
      Begin VB.Label lblModelID 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "รหัสรูปแบบการซ่อมบำรุง"
         ForeColor       =   &H000000FF&
         Height          =   255
         Left            =   120
         TabIndex        =   11
         Top             =   360
         Width           =   1755
      End
   End
End
Attribute VB_Name = "frmEMSS413"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const CONST_COL_COUNT = 7

Private Const CONST_NO = 0
Private Const CONST_EQ_MAKE_CODE = 1
Private Const CONST_EQ_MAKE_NAME = 2
Private Const CONST_EQ_MODEL_CODE = 3
Private Const CONST_EQ_MODEL_NAME = 4
Private Const CONST_CREATE_USER = 5
Private Const CONST_CREATE_DATE = 6

Private Const MAKE_AND_MODEL_MAP_ADD = "3"
Private Const MAKE_AND_MODEL_MAP_DELETE = "4"

Private mCArray As CgrdArray
Private mCGridEx As CGridEX

Private mModelID As String
Private mMode As Enum_ScrMode
Private mRecordCount As Long

Private mScreenNo As String
Private Const MODULE_NAME = "frmEMSS413"
Private mLock As New clsLockUI
Private Const FORM_TITLE = "กำหนดรูปแบบบริการซ่อมบำรุงกับยี่ห้อ,รุ่น"
Private mStatus As String

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle

   frmEMSS312b.FormCall = Me
   frmEMSS312b.serviceOption = MAKE_AND_MODEL_MAP_ADD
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
   err.Raise gErrhandler.LastErrNo, "cmdAdd_Click", gErrhandler.LastErrMsg
End Sub

Private Sub cmdDelete_Click()
On Error GoTo ErrHandle

   frmEMSS312c.FormCall = Me
   frmEMSS312c.serviceOption = MAKE_AND_MODEL_MAP_DELETE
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
   err.Raise gErrhandler.LastErrNo, "cmdDelete_Click", gErrhandler.LastErrMsg
End Sub

Private Sub cmdModelID_Click()
On Error GoTo ErrHandle
Dim Frm As frmEMSS412s
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Screen.MousePointer = vbHourglass
   Set Frm = New frmEMSS412s
   Load Frm
   Frm.show vbModal
   If Not Frm.SelectCancel Then
      txtModelCode.Text = Frm.MODEL_CODE
      If Not GetModel Then
         Me.enabled = True
         If txtModelCode.enabled Then
            txtModelCode.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      If Len(txtModelName.Text) > 0 Then
          mMode = Initial
      Else
          mMode = -1
      End If
      
      If Not GetModelMap Then
         Me.enabled = True
         If txtModelCode.enabled Then
            txtModelCode.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      
      If mRecordCount > 0 Then
         mMode = Ready
      End If
      
      Call SetLocalMode
      Me.enabled = True
      If txtModelCode.enabled Then
         txtModelCode.SetFocus
      End If
   End If
   Unload Frm
   Screen.MousePointer = vbDefault
   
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
Dim Frm As frmEMSS412s
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Screen.MousePointer = vbHourglass
   Set Frm = New frmEMSS412s
   Load Frm
   Frm.show vbModal
   If Not Frm.SelectCancel Then
      txtModelCode.Text = Frm.MODEL_CODE
      If Not GetModel Then
         GoTo BEFORE_EXIT
      End If
      If Len(txtModelName.Text) > 0 Then
          mMode = Initial
      Else
          mMode = -1
      End If
      
      If Not GetModelMap Then
         GoTo BEFORE_EXIT
      End If
      
      If mRecordCount > 0 Then
         mMode = Ready
      End If
      
      Call SetLocalMode
      Call SetHighLightTextBox(txtModelCode)
   End If
   Unload Frm
   Screen.MousePointer = vbDefault
   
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

Private Sub Form_Activate()
On Error GoTo ErrHandle

   frmMain.cStatusBar1.FormNo = mScreenNo
   frmMain.lblScreenName.Caption = FORM_TITLE
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Activate")
   err.Raise gErrhandler.LastErrNo, "Form_Activate", gErrhandler.LastErrMsg
End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle

    Unload Me
    
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   err.Raise gErrhandler.LastErrNo, "cmdExit_Click", gErrhandler.LastErrMsg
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
   cmdModelID.tag = "SEARCH"
   cmdSearch.tag = "SEARCH"
   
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

Private Sub SetLocalMode()
On Error GoTo ErrHandle

   If mMode = Initial Then
      cmdAdd.Visible = True
      If mStatus = gSTATUS_CANCEL Then
         cmdAdd.enabled = False
      Else
         cmdAdd.enabled = cBoolTag(cmdAdd.tag)
      End If
      cmdDelete.Visible = False
      
   ElseIf mMode = Ready Then
      cmdAdd.Visible = True
      If mStatus = gSTATUS_CANCEL Then
         cmdAdd.enabled = False
      Else
         cmdAdd.enabled = cBoolTag(cmdAdd.tag)
      End If
      cmdDelete.Visible = True
      
   ElseIf mMode = -1 Then
      cmdAdd.Visible = False
      cmdDelete.Visible = False
      
      txtModelName.Text = ""
      txtModelType.Text = ""
      
      Call mCArray.Clear
      Call mCGridEx.Rebind
      
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Sub InitGrid()
On Error GoTo ErrHandle

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสยี่ห้อ", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อยี่ห้อ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสรุ่น", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อรุ่น", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้สร้าง", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่สร้าง", 3, jgexAlignLeft)

   m_TotalWidth = 17

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   Call mCArray.init(CONST_COL_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)

   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set frmEMSS413 = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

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


Private Sub txtModelCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyAscii <> 13 Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CheckKeyPress_Permission(cmdModelID.tag, KeyAscii) Then
      GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(txtModelCode.Text)) = 0 Then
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
   
   If Not GetModelMap Then
      GoTo BEFORE_EXIT
   End If
   
   If mRecordCount > 0 Then
      mMode = Ready
   End If
   
   Call SetLocalMode
   Me.enabled = True
   If txtModelCode.enabled Then
      Call SetHighLightTextBox(txtModelCode)
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   If txtModelCode.enabled Then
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

Private Function GetModelMap() As Boolean
On Error GoTo ErrHandle

   Dim i As Long
   Dim lngSin As Long
   Dim lngSout As Long
   Dim lngRow As Long
   Dim strServiceName As String
   Dim pData() As String

   GetModelMap = False
   
   mCArray.Clear
   mCGridEx.Rebind
   
   strServiceName = "E4_GetModelMap"

   lngSin = gSASc.SASDAlloc

   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDAddVar(gSASc, lngSin, "MODEL_CODE", Trim$(txtModelCode.Text)) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_List(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   mModelID = gSASc.SASDGetValue(lngSout, "MODEL_ID")
   txtModelName.Text = gSASc.SASDGetValue(lngSout, "MODEL_NAME")
   txtModelType.Text = gSASc.SASDGetValue(lngSout, "SP_DESC")
   mStatus = gSASc.SASDGetValue(lngSout, "STATUS")
   mRecordCount = val(gSASc.SASDGetValue(lngSout, "ROW_COUNT"))
   ReDim pData(CONST_COL_COUNT - 1) As String
   
   For i = 1 To mRecordCount
   
      lngRow = i - 1
      
      pData(CONST_NO) = CStr(i)
      pData(CONST_EQ_MAKE_CODE) = SASDGetValue_Array(gSASc, lngSout, "EQ_MAKE_CODE", lngRow)
      pData(CONST_EQ_MAKE_NAME) = SASDGetValue_Array(gSASc, lngSout, "EQ_MAKE_NAME", lngRow)
      pData(CONST_EQ_MODEL_NAME) = SASDGetValue_Array(gSASc, lngSout, "EQ_MODEL_NAME", lngRow)
      pData(CONST_CREATE_USER) = SASDGetValue_Array(gSASc, lngSout, "CREATE_USER", lngRow)
      pData(CONST_CREATE_DATE) = UserDateToThai(SASDGetValue_Array(gSASc, lngSout, "CREATE_DATETIME", lngRow))
      
      pData(CONST_EQ_MODEL_CODE) = SASDGetValue_Array(gSASc, lngSout, "EQ_MODEL_CODE", lngRow)
      
      If Not mCArray.Add(pData) Then
         GoTo BEFORE_EXIT
      End If
      
   Next i
   
   mCGridEx.Rebind
   
   GetModelMap = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetModelMap")
   err.Raise gErrhandler.LastErrNo, "GetModelMap", gErrhandler.LastErrMsg
End Function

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

Public Property Get ModelID()
On Error GoTo ErrHandle

   ModelID = mModelID
   
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_ModelID")
   err.Raise gErrhandler.LastErrNo, "PropGet_ModelID", gErrhandler.LastErrMsg
End Property

Private Function InsertModelMap() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim strStatus As String

   InsertModelMap = False
   
   strServiceName = "E4_InsModelMap"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_Insert(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   InsertModelMap = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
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
   
   strServiceName = "E4_GetModelMap"
   
   mCArray.Clear
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "MODEL_CODE", Trim$(txtModelCode.Text)) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_List(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   mRecordCount = val(gSASc.SASDGetValue(lngSout, "ROW_COUNT"))
   ReDim pData(CONST_COL_COUNT - 1) As String
   
   For i = 1 To mRecordCount
   
      lngRow = i - 1
      
      pData(CONST_NO) = CStr(i)
      pData(CONST_EQ_MAKE_CODE) = SASDGetValue_Array(gSASc, lngSout, "EQ_MAKE_CODE", lngRow)
      pData(CONST_EQ_MAKE_NAME) = SASDGetValue_Array(gSASc, lngSout, "EQ_MAKE_NAME", lngRow)
      pData(CONST_EQ_MODEL_NAME) = SASDGetValue_Array(gSASc, lngSout, "EQ_MODEL_NAME", lngRow)
      pData(CONST_CREATE_USER) = SASDGetValue_Array(gSASc, lngSout, "CREATE_USER", lngRow)
      pData(CONST_CREATE_DATE) = UserDateToThai(SASDGetValue_Array(gSASc, lngSout, "CREATE_DATETIME", lngRow))
   
      pData(CONST_EQ_MODEL_CODE) = SASDGetValue_Array(gSASc, lngSout, "EQ_MODEL_CODE", lngRow)
      
      If Not mCArray.Add(pData) Then
         GoTo BEFORE_EXIT
      End If
      
   Next i
   
   mCGridEx.Rebind
   
   ListModelMap = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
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
      grdData.row = lngResult
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetFocusGrid")
   err.Raise gErrhandler.LastErrNo, "SetFocusGrid", gErrhandler.LastErrMsg
End Sub

Private Function GetModel() As Boolean
On Error GoTo ErrHandle

   Dim i As Long
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String

   GetModel = False
   
   strServiceName = "E4_GetModel"

   lngSin = gSASc.SASDAlloc

   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDAddVar(gSASc, lngSin, "MODEL_CODE", Trim$(txtModelCode.Text)) Then
      GoTo BEFORE_EXIT
   End If

   If Not CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_Get(gSASc, lngSout, , , True, "รหัสรูปแบบการซ่อมบำรุง") Then
      GoTo BEFORE_EXIT
   End If
   
   mModelID = gSASc.SASDGetValue(lngSout, "MODEL_ID")
   txtModelName.Text = gSASc.SASDGetValue(lngSout, "MODEL_NAME")
   txtModelType.Text = gSASc.SASDGetValue(lngSout, "SP_DESC")
   
   
   GetModel = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetModel")
   err.Raise gErrhandler.LastErrNo, "GetModel", gErrhandler.LastErrMsg
End Function
