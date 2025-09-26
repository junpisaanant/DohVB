VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSSA47 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ค้นหาเอกสาร พ.1-28/1"
   ClientHeight    =   6075
   ClientLeft      =   2985
   ClientTop       =   2220
   ClientWidth     =   8715
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6075
   ScaleWidth      =   8715
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame fraCondition 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   1770
      Left            =   60
      TabIndex        =   5
      Top             =   30
      Width           =   8600
      Begin VB.ComboBox cboDocStatus 
         Height          =   315
         Left            =   2970
         Style           =   2  'Dropdown List
         TabIndex        =   16
         Top             =   1320
         Width           =   1935
      End
      Begin VB.CommandButton cmdDate 
         Height          =   315
         Index           =   1
         Left            =   5790
         Style           =   1  'Graphical
         TabIndex        =   13
         TabStop         =   0   'False
         Top             =   600
         Width           =   375
      End
      Begin VB.CommandButton cmdDate 
         Height          =   315
         Index           =   0
         Left            =   4005
         Style           =   1  'Graphical
         TabIndex        =   12
         TabStop         =   0   'False
         Top             =   600
         Width           =   375
      End
      Begin VB.CommandButton cmdClear 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   375
         Left            =   7290
         TabIndex        =   1
         Top             =   600
         Width           =   1150
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   375
         Left            =   7290
         TabIndex        =   0
         Top             =   180
         Width           =   1150
      End
      Begin EMS.SmartTextBox txtF1281No 
         Height          =   315
         Left            =   2970
         TabIndex        =   7
         Top             =   240
         Width           =   1905
         _ExtentX        =   3360
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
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
      Begin MSMask.MaskEdBox mskDate 
         Height          =   315
         Index           =   0
         Left            =   2970
         TabIndex        =   9
         Top             =   600
         Width           =   1005
         _ExtentX        =   1773
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   315
         Index           =   1
         Left            =   4755
         TabIndex        =   10
         Top             =   600
         Width           =   1005
         _ExtentX        =   1773
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtF128No 
         Height          =   315
         Left            =   2970
         TabIndex        =   14
         Top             =   960
         Width           =   1905
         _ExtentX        =   3360
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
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
      Begin VB.Label lblDocStatus 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000009&
         BackStyle       =   0  'Transparent
         Caption         =   "สถานะ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   2415
         TabIndex        =   17
         Top             =   1380
         Width           =   465
      End
      Begin VB.Label lblF128No 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000009&
         BackStyle       =   0  'Transparent
         Caption         =   "ใบสั่งซื้อ/สั่งจ้างเลขที่"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   1485
         TabIndex        =   15
         Top             =   1020
         Width           =   1395
      End
      Begin VB.Label lblDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000009&
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   1
         Left            =   4515
         TabIndex        =   11
         Top             =   660
         Width           =   180
      End
      Begin VB.Label lblF1281No 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000009&
         BackStyle       =   0  'Transparent
         Caption         =   "ใบตรวจรับเลขที่"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   1755
         TabIndex        =   8
         Top             =   300
         Width           =   1125
      End
      Begin VB.Label lblDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000009&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่ใบตรวจรับ"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   0
         Left            =   1800
         TabIndex        =   6
         Top             =   660
         Width           =   1080
      End
   End
   Begin VB.CommandButton cmdChoose 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   60
      TabIndex        =   3
      Top             =   5655
      Width           =   1200
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   7460
      TabIndex        =   4
      Top             =   5655
      Width           =   1200
   End
   Begin GridEX20.GridEX grdData 
      Height          =   3744
      Left            =   60
      TabIndex        =   2
      Top             =   1800
      Width           =   8600
      _ExtentX        =   15161
      _ExtentY        =   6615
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
      FormatStyle(1)  =   "frmEMSSA47.frx":0000
      FormatStyle(2)  =   "frmEMSSA47.frx":015C
      FormatStyle(3)  =   "frmEMSSA47.frx":020C
      FormatStyle(4)  =   "frmEMSSA47.frx":02C0
      FormatStyle(5)  =   "frmEMSSA47.frx":0398
      FormatStyle(6)  =   "frmEMSSA47.frx":0450
      FormatStyle(7)  =   "frmEMSSA47.frx":0530
      ImageCount      =   0
      PrinterProperties=   "frmEMSSA47.frx":0550
   End
End
Attribute VB_Name = "frmEMSSA47"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSSA47"
Private Const SCREEN_ID = "EMSSA47"
Private Const TITLE_NAME = "ค้นหาเอกสาร พ.1-28/1"

Private Enum GCOL
   C_F128_1_NO
   C_F128_1_DATE
   C_EXPIRE_DATE
   C_CONSIGNEE_DATE
   C_F128_NO
   C_DOC_STATUS
   C_F128_ID
   C_COUNT
End Enum

Private Const CBO_DOC_STATUS_NO As Integer = 0
Private Const CBO_DOC_STATUS_YES As Integer = 1
Private Const CBO_DOC_STATUS_ALL As Integer = 2

Private Const CA_F128_1_DATE_FROM As Integer = 0
Private Const CA_F128_1_DATE_TO As Integer = 1

Private mcArray As CgrdArray
Private mCGridEx As CGridEX

Private mSelected As Boolean
Private mF128ID As String
Private mF1281No As String


'###############################################
'##                                              Property                                                    ##
'###############################################

Public Property Get P_SELECTED() As Boolean
   P_SELECTED = mSelected
End Property

Public Property Get P_F128_ID() As String
   P_F128_ID = mF128ID
End Property

Public Property Get P_F128_1_NO() As String
   P_F128_1_NO = mF1281No
End Property


'###############################################
'##                                          Form Event                                                  ##
'###############################################

Private Sub Form_Load()
On Error GoTo ErrHandle
   
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call InitForm_Style(Me, True, True)
   Call InitialGrid
   Call SetControlProperty
   Call SetTabIndex
   Call InitialData
   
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

Private Sub Form_Unload(CANCEL As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Set mLock = Nothing
   Set mcArray = Nothing
   Set mCGridEx = Nothing
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


'###############################################
'##                                Command Button Event                                    ##
'###############################################

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If Not LoadData Then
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

Private Sub cmdClear_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Call ClearCondition
   Call ClearGrid

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdClear_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdChoose_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Call ChooseClick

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
   
   Me.Hide
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDate_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskDate(Index))
   
   mLock.UnlockUI
   If mskDate(Index).Enabled And mskDate(Index).Visible Then
      mskDate(Index).SetFocus
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDate_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


'###############################################
'##                                     Common Event                                               ##
'###############################################

Private Sub cboDocStatus_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Call ClearGrid

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboDocStatus_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_DblClick()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call ChooseClick
   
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

Private Sub mskDate_Change(Index As Integer)
On Error GoTo ErrHandle
   
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_GotFocus(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call SetHighLightMaskEdBox(mskDate(Index))
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtF1281No_Change()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Call ClearGrid

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtF1281No_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtF128No_Change()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Call ClearGrid

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtF128No_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


'###############################################
'##                                         Sub & Function                                            ##
'###############################################

Private Sub InitialGrid()
On Error GoTo ErrHandle
   
   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Set mCGridEx = New CGridEX
   Set mcArray = New CgrdArray

   Call Grid_Init_Default(grdData, True, True, True)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ใบตรวจรับ", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ใบตรวจรับ", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่สิ้นสุดการส่งมอบ", 5, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ตรวจรับ", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ใบสั่งซื้อ/สั่งจ้าง", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 4, jgexAlignLeft)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "F128_ID", 0, jgexAlignCenter, , , False)
   
   m_TotalWidth = 27

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 100)
   Call mcArray.init(GCOL.C_COUNT)
   Call mCGridEx.InitObject(grdData, mcArray, , False)

   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitialGrid")
   Err.Raise gErrhandler.LastErrNo, "InitialGrid", gErrhandler.LastErrMsg
End Sub

Private Sub SetControlProperty()
On Error GoTo ErrHandle

   Dim i As Integer
   
   Call ResetControlProperty(Me)
   
   For i = 0 To cmdDate.count - 1
      cmdDate(i).Picture = LoadResPicture("CALENDAR", 0)
   Next i
   
   txtF1281No.MaxLength = 20
   txtF128No.MaxLength = 20

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetControlProperty")
   Err.Raise gErrhandler.LastErrNo, "SetControlProperty", gErrhandler.LastErrMsg
End Sub

Private Sub SetTabIndex()
On Error GoTo ErrHandle
   
   Dim Index As Integer
   
   Index = 0
   txtF1281No.tabIndex = Index
   Index = Index + 1
   mskDate(CA_F128_1_DATE_FROM).tabIndex = Index
   Index = Index + 1
   cmdDate(CA_F128_1_DATE_FROM).tabIndex = Index
   Index = Index + 1
   mskDate(CA_F128_1_DATE_TO).tabIndex = Index
   Index = Index + 1
   cmdDate(CA_F128_1_DATE_TO).tabIndex = Index
   Index = Index + 1
   txtF128No.tabIndex = Index
   Index = Index + 1
   cboDocStatus.tabIndex = Index
   Index = Index + 1
   cmdSearch.tabIndex = Index
   Index = Index + 1
   cmdClear.tabIndex = Index
   Index = Index + 1
   grdData.tabIndex = Index
   Index = Index + 1
   cmdChoose.tabIndex = Index
   Index = Index + 1
   cmdExit.tabIndex = Index
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabIndex")
   Err.Raise gErrhandler.LastErrNo, "SetTabIndex", gErrhandler.LastErrMsg
End Sub

Private Sub InitialData()
On Error GoTo ErrHandle
   
   Me.Caption = TITLE_NAME & " [" & SCREEN_ID & "]"
   
   mSelected = False
   cmdChoose.Enabled = False
   
   cboDocStatus.Clear
   cboDocStatus.AddItem E10_DOC_STATUS_NO_DESC
   cboDocStatus.AddItem E10_DOC_STATUS_YES_DESC
   cboDocStatus.AddItem ALL_DESC
   cboDocStatus.listindex = CBO_DOC_STATUS_ALL
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitialData")
   Err.Raise gErrhandler.LastErrNo, "InitialData", gErrhandler.LastErrMsg
End Sub

Private Sub ClearCondition()
On Error GoTo ErrHandle
   
   Dim obj As control
   
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.Text = ""
         obj.tag = ""
      ElseIf TypeOf obj Is MaskEdBox Then
         obj.Text = ClearMskEd(obj)
         obj.tag = ""
      End If
   Next
   
   cboDocStatus.listindex = CBO_DOC_STATUS_ALL
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearCondition")
   Err.Raise gErrhandler.LastErrNo, "ClearCondition", gErrhandler.LastErrMsg
End Sub

Private Sub ClearGrid()
On Error GoTo ErrHandle
   
   If mcArray.ItemCount = 0 Then
      GoTo BEFORE_EXIT
   End If
   
   mcArray.Clear
   mCGridEx.Rebind
   
   cmdChoose.Enabled = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   Err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Sub

Private Sub ChooseClick()
On Error GoTo ErrHandle
   
   If grdData.row <= 0 Then
      GoTo BEFORE_EXIT
   End If
   
   mF128ID = mcArray(grdData.row, GCOL.C_F128_ID)
   mF1281No = mcArray(grdData.row, GCOL.C_F128_1_NO)
   mSelected = True
   
   Me.Hide
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ChooseClick")
   Err.Raise gErrhandler.LastErrNo, "ChooseClick", gErrhandler.LastErrMsg
End Sub

Private Function EncodeDocStatus(Index As Integer) As String
On Error GoTo ErrHandle
   
   Select Case Index
      Case CBO_DOC_STATUS_NO
         EncodeDocStatus = E10_DOC_STATUS_NO
      Case CBO_DOC_STATUS_YES
         EncodeDocStatus = E10_DOC_STATUS_YES
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EncodeDocStatus")
   Err.Raise gErrhandler.LastErrNo, "EncodeDocStatus", gErrhandler.LastErrMsg
End Function

Private Function DecodeDocStatus(value As String) As String
On Error GoTo ErrHandle
   
   Select Case value
      Case E10_DOC_STATUS_NO
         DecodeDocStatus = E10_DOC_STATUS_NO_DESC
      Case E10_DOC_STATUS_YES
         DecodeDocStatus = E10_DOC_STATUS_YES_DESC
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DecodeDocStatus")
   Err.Raise gErrhandler.LastErrNo, "DecodeDocStatus", gErrhandler.LastErrMsg
End Function

Private Function LoadData() As Boolean
On Error GoTo ErrHandle
   
   LoadData = False
   
   If Not ValidateCondition Then
      GoTo BEFORE_EXIT
   End If
   
   If Not ListF128_1 Then
      GoTo BEFORE_EXIT
   End If
   
   cmdChoose.Enabled = True
   
   LoadData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function ValidateCondition() As Boolean
On Error GoTo ErrHandle
   
   Dim enErrType As Enum_ErrorType
   
   ValidateCondition = False
   
   If Len(txtF1281No.Text) = 0 _
   And mskDate(CA_F128_1_DATE_FROM).Text = gConstMskDate _
   And mskDate(CA_F128_1_DATE_TO).Text = gConstMskDate _
   And Len(txtF128No.Text) = 0 _
   And cboDocStatus.listindex = CBO_DOC_STATUS_ALL Then
      MsgBox GetMsg(Require_Condition), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtF1281No.Enabled And txtF1281No.Visible Then
         txtF1281No.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtF1281No.Text, lblF1281No.Caption, 1, 20, False, False) Then
      mLock.UnlockUI
      If txtF1281No.Enabled And txtF1281No.Visible Then
         txtF1281No.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date_FromTo_Ex(mskDate(CA_F128_1_DATE_FROM), mskDate(CA_F128_1_DATE_TO), "วันที่ใบตรวจรับ (จาก)", "วันที่ใบตรวจรับ (ถึง)", False, False, False, enErrType) Then
      mLock.UnlockUI
      Select Case enErrType
         Case ERR_TYPE_FROM
            If mskDate(CA_F128_1_DATE_FROM).Enabled And mskDate(CA_F128_1_DATE_FROM).Visible Then
               mskDate(CA_F128_1_DATE_FROM).SetFocus
            End If
         Case ERR_TYPE_TO
            If mskDate(CA_F128_1_DATE_TO).Enabled And mskDate(CA_F128_1_DATE_TO).Visible Then
               mskDate(CA_F128_1_DATE_TO).SetFocus
            End If
      End Select
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtF128No.Text, lblF128No.Caption, 1, 20, False, False) Then
      mLock.UnlockUI
      If txtF128No.Enabled And txtF128No.Visible Then
         txtF128No.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   ValidateCondition = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateCondition")
   Err.Raise gErrhandler.LastErrNo, "ValidateCondition", gErrhandler.LastErrMsg
End Function

Private Function ListF128_1() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim i As Integer
   Dim lngRowCount As Long
   Dim lngColCount As Long
   Dim strData() As String
   Dim cls As clsPipeData
   
   Dim strOrgID As String
   Dim strF1281No As String
   Dim strF1281DateFrom As String
   Dim strF1281DateTo As String
   Dim strF128No As String
   Dim strDocStatus As String
   
   ListF128_1 = False
   
   strServiceName = "E10_LstF128_1"
   
   mcArray.Clear
   mCGridEx.Rebind

   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   strOrgID = gUser.ORG_ID
   strF1281No = txtF1281No.Text
   strF1281DateFrom = DateDMY2YMD(mskDate(CA_F128_1_DATE_FROM).Text)
   strF1281DateTo = DateDMY2YMD(mskDate(CA_F128_1_DATE_TO).Text)
   strF128No = txtF128No.Text
   strDocStatus = EncodeDocStatus(cboDocStatus.listindex)
   
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", strOrgID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "F128_1_NO", strF1281No) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "F128_1_DATE_FROM", strF1281DateFrom) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "F128_1_DATE_TO", strF1281DateTo) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "F128_NO", strF128No) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "DOC_STATUS", strDocStatus) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
      
   If Not SASDShow_Return_Get(gSaSc, lngSout, lngRetCode, strRetMsg) Then
      GoTo BEFORE_EXIT
   End If
   
   lngRowCount = val(SASDGetValue(gSaSc, lngSout, "ROW_COUNT"))
   lngColCount = val(SASDGetValue(gSaSc, lngSout, "COL_COUNT"))
   
   ReDim strData(GCOL.C_COUNT) As String
   Set cls = New clsPipeData
   
   With cls
      If Not .init(gSaSc, ColumnPipe, lngRowCount, GCOL.C_COUNT, lngSout) Then
         GoTo BEFORE_EXIT
      End If
            
      Call .SetValue(GCOL.C_F128_ID, "F128_ID")
      Call .SetValue(GCOL.C_F128_1_NO, "F128_1_NO")
      Call .SetValue(GCOL.C_F128_1_DATE, "F128_1_DATE")
      Call .SetValue(GCOL.C_EXPIRE_DATE, "EXPIRE_DATE")
      Call .SetValue(GCOL.C_CONSIGNEE_DATE, "CONSIGNEE_DATE")
      Call .SetValue(GCOL.C_F128_NO, "F128_NO")
      Call .SetValue(GCOL.C_DOC_STATUS, "DOC_STATUS")
      
      For i = 1 To lngRowCount
         strData(GCOL.C_F128_ID) = .GetValue(GCOL.C_F128_ID)
         strData(GCOL.C_F128_1_NO) = .GetValue(GCOL.C_F128_1_NO)
         strData(GCOL.C_F128_1_DATE) = ThaiDate(.GetValue(GCOL.C_F128_1_DATE))
         strData(GCOL.C_EXPIRE_DATE) = ThaiDate(.GetValue(GCOL.C_EXPIRE_DATE))
         strData(GCOL.C_CONSIGNEE_DATE) = ThaiDate(.GetValue(GCOL.C_CONSIGNEE_DATE))
         strData(GCOL.C_F128_NO) = .GetValue(GCOL.C_F128_NO)
         strData(GCOL.C_DOC_STATUS) = DecodeDocStatus(.GetValue(GCOL.C_DOC_STATUS))
         
         If Not mcArray.Add(strData) Then
            GoTo BEFORE_EXIT
         End If
      Next i
   End With
   
   mCGridEx.Rebind
   
   ListF128_1 = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "ListF128_1")
   Err.Raise gErrhandler.LastErrNo, "ListF128_1", gErrhandler.LastErrMsg
End Function
