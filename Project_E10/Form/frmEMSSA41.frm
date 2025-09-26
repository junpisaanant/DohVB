VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSSA41 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ค้นหาใบเบิก-จ่ายพัสดุ"
   ClientHeight    =   5925
   ClientLeft      =   2985
   ClientTop       =   2220
   ClientWidth     =   8400
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5925
   ScaleWidth      =   8400
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame fraCondition 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   1635
      Left            =   70
      TabIndex        =   5
      Top             =   30
      Width           =   8235
      Begin VB.ComboBox cboFlagRequest 
         Height          =   315
         Left            =   1620
         Style           =   2  'Dropdown List
         TabIndex        =   16
         Top             =   1140
         Width           =   1935
      End
      Begin VB.ComboBox cboStatus 
         Height          =   315
         Left            =   4350
         Style           =   2  'Dropdown List
         TabIndex        =   12
         Top             =   1140
         Width           =   1440
      End
      Begin VB.CommandButton cmdDate 
         Height          =   315
         Index           =   0
         Left            =   2655
         Style           =   1  'Graphical
         TabIndex        =   7
         Top             =   765
         Width           =   375
      End
      Begin VB.CommandButton cmdDate 
         Height          =   315
         Index           =   1
         Left            =   5385
         Style           =   1  'Graphical
         TabIndex        =   6
         Top             =   765
         Width           =   375
      End
      Begin VB.CommandButton cmdClear 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   315
         Left            =   6780
         TabIndex        =   1
         Top             =   600
         Width           =   1300
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   315
         Left            =   6780
         TabIndex        =   0
         Top             =   240
         Width           =   1300
      End
      Begin EMS.SmartTextBox txtF102No 
         Height          =   315
         Left            =   1620
         TabIndex        =   10
         Top             =   390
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
         Left            =   1620
         TabIndex        =   14
         Top             =   765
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
         Left            =   4350
         TabIndex        =   15
         Top             =   765
         Width           =   1005
         _ExtentX        =   1773
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin VB.Label lblFlagRequest 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000009&
         BackStyle       =   0  'Transparent
         Caption         =   "ประเภทการขอเบิก"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   240
         TabIndex        =   17
         Top             =   1140
         Width           =   1290
      End
      Begin VB.Label lblStatus 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000009&
         BackStyle       =   0  'Transparent
         Caption         =   "สถานะ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   3795
         TabIndex        =   13
         Top             =   1140
         Width           =   465
      End
      Begin VB.Label lblF102No 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000009&
         BackStyle       =   0  'Transparent
         Caption         =   "เลขที่ใบเบิก"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   690
         TabIndex        =   11
         Top             =   390
         Width           =   840
      End
      Begin VB.Label lblDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000009&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่ใบเบิก"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   0
         Left            =   735
         TabIndex        =   9
         Top             =   765
         Width           =   795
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
         Left            =   4080
         TabIndex        =   8
         Top             =   765
         Width           =   180
      End
   End
   Begin VB.CommandButton cmdChoose 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   60
      TabIndex        =   3
      Top             =   5505
      Width           =   1300
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   7010
      TabIndex        =   4
      Top             =   5505
      Width           =   1300
   End
   Begin GridEX20.GridEX grdData 
      Height          =   3690
      Left            =   60
      TabIndex        =   2
      Top             =   1755
      Width           =   8250
      _ExtentX        =   14552
      _ExtentY        =   6509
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
      FormatStyle(1)  =   "frmEMSSA41.frx":0000
      FormatStyle(2)  =   "frmEMSSA41.frx":015C
      FormatStyle(3)  =   "frmEMSSA41.frx":020C
      FormatStyle(4)  =   "frmEMSSA41.frx":02C0
      FormatStyle(5)  =   "frmEMSSA41.frx":0398
      FormatStyle(6)  =   "frmEMSSA41.frx":0450
      FormatStyle(7)  =   "frmEMSSA41.frx":0530
      ImageCount      =   0
      PrinterProperties=   "frmEMSSA41.frx":0550
   End
End
Attribute VB_Name = "frmEMSSA41"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSSA41"
Private Const SCREEN_ID = "EMSSA41"
Private Const TITLE_NAME = "ค้นหาใบเบิก-จ่ายพัสดุ"

Private Enum GCOL
   C_F102_NO
   C_FLAG_REQUEST
   C_F102_DATE
   C_STATUS
   C_SECTION_NAME
   C_SECTION_FROM
   C_SECTION_TO
   C_F102_ID
   C_FLAG_PARTIAL_REC
   C_PURCHASE_DESC
   C_FLAG_CANCEL_REC
   C_COUNT
End Enum

Private Const CA_F102_DATE_FROM As Integer = 0
Private Const CA_F102_DATE_TO As Integer = 1

Private Const CBO_FLAG_REQUEST_FOR_PAY As Integer = 0
Private Const CBO_FLAG_REQUEST_FOR_STOCK As Integer = 1
Private Const CBO_FLAG_REQUEST_ALL As Integer = 2
Private Const CBO_STATUS_OPEN As Integer = 0
Private Const CBO_STATUS_APPROVE As Integer = 1
Private Const CBO_STATUS_PROCUMENT As Integer = 2
Private Const CBO_STATUS_CLOSE As Integer = 3
Private Const CBO_STATUS_CANCEL As Integer = 4
Private Const CBO_STATUS_ALL As Integer = 5

Private mCArray As CgrdArray
Private mCGridEx As CGridEX

Private mSelected As Boolean
Private mF102ID As String
Private mF102No As String


'###############################################
'##                                              Property                                                    ##
'###############################################

Public Property Get P_SELECTED() As Boolean
   P_SELECTED = mSelected
End Property

Public Property Get P_F102_ID() As String
   P_F102_ID = mF102ID
End Property

Public Property Get P_F102_NO() As String
   P_F102_NO = mF102No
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

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Set mLock = Nothing
   Set mCArray = Nothing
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
   
   If Not ValidateCondition Then
      GoTo BEFORE_EXIT
   End If
   
   If Not ListF102 Then
      GoTo BEFORE_EXIT
   End If
   
   cmdChoose.Enabled = True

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
   If mskDate(Index).Enabled Then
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

Private Sub cboFlagRequest_Click()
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
   Call gErrhandler.LogError(MODULE_NAME, "cboFlagRequest_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboStatus_Click()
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
   Call gErrhandler.LogError(MODULE_NAME, "cboStatus_Click")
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

Private Sub txtF102No_Change()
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
   Call gErrhandler.LogError(MODULE_NAME, "txtF102No_Change")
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
   Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ พ.1-02", 20, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทการเบิก", 16, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่", 13, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 25, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยงาน", 30, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จาก", 20, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ถึง", 20, jgexAlignLeft)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "F102_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "FLAG_PARTIAL_REC", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "PURCHASE_DESC", 0, jgexAlignCenter, , , False)
   
   m_TotalWidth = 100

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   Call mCArray.init(GCOL.C_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)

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
   
   txtF102No.MaxLength = 20
   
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
   txtF102No.tabIndex = Index
   Index = Index + 1
   mskDate(CA_F102_DATE_FROM).tabIndex = Index
   Index = Index + 1
   cmdDate(CA_F102_DATE_FROM).tabIndex = Index
   Index = Index + 1
   mskDate(CA_F102_DATE_TO).tabIndex = Index
   Index = Index + 1
   cmdDate(CA_F102_DATE_TO).tabIndex = Index
   Index = Index + 1
   cboFlagRequest.tabIndex = Index
   Index = Index + 1
   cboStatus.tabIndex = Index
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
   
   cboFlagRequest.Clear
   cboFlagRequest.AddItem FLAG_REQUEST_FOR_PAY_DESC
   cboFlagRequest.AddItem FLAG_REQUEST_FOR_STOCK_DESC
   cboFlagRequest.AddItem ALL_DESC
   cboFlagRequest.listindex = CBO_FLAG_REQUEST_ALL
   
   cboStatus.Clear
   cboStatus.AddItem F102_STATUS_OPEN_DESC
   cboStatus.AddItem F102_STATUS_APPROVE_DESC
   cboStatus.AddItem F102_STATUS_PROCUMENT_DESC
   cboStatus.AddItem F102_STATUS_CLOSE_DESC
   cboStatus.AddItem F102_STATUS_PURCHASE_CANCEL_DESC
   cboStatus.AddItem ALL_DESC
   cboStatus.listindex = CBO_STATUS_ALL
   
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
   
   cboFlagRequest.listindex = 2
   cboStatus.listindex = CBO_STATUS_ALL
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearCondition")
   Err.Raise gErrhandler.LastErrNo, "ClearCondition", gErrhandler.LastErrMsg
End Sub

Private Sub ClearGrid()
On Error GoTo ErrHandle
   
   If mCArray.ItemCount = 0 Then
      GoTo BEFORE_EXIT
   End If
   
   mCArray.Clear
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
   
   mSelected = True
   
   mF102ID = mCArray(grdData.row, GCOL.C_F102_ID)
   mF102No = mCArray(grdData.row, GCOL.C_F102_NO)
   
   Me.Hide
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ChooseClick")
   Err.Raise gErrhandler.LastErrNo, "ChooseClick", gErrhandler.LastErrMsg
End Sub

Private Function EncodeFlagRequest(Index As Integer) As String
On Error GoTo ErrHandle
   
   Select Case Index
      Case CBO_FLAG_REQUEST_FOR_PAY
         EncodeFlagRequest = FLAG_REQUEST_FOR_PAY
      Case CBO_FLAG_REQUEST_FOR_STOCK
         EncodeFlagRequest = FLAG_REQUEST_FOR_STOCK
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EncodeFlagRequest")
   Err.Raise gErrhandler.LastErrNo, "EncodeFlagRequest", gErrhandler.LastErrMsg
End Function

Private Function EncodeStatus(Index As Integer) As String
On Error GoTo ErrHandle
   
   Select Case Index
      Case CBO_STATUS_OPEN
         EncodeStatus = F102_STATUS_OPEN
      Case CBO_STATUS_APPROVE
         EncodeStatus = F102_STATUS_APPROVE
      Case CBO_STATUS_PROCUMENT
         EncodeStatus = F102_STATUS_PROCUMENT
      Case CBO_STATUS_CLOSE
         EncodeStatus = F102_STATUS_CLOSE
      Case CBO_STATUS_CANCEL
         EncodeStatus = F102_STATUS_CANCEL
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EncodeStatus")
   Err.Raise gErrhandler.LastErrNo, "EncodeStatus", gErrhandler.LastErrMsg
End Function

Private Function DecodeFlagRequest(value As String) As String
On Error GoTo ErrHandle
   
   Select Case value
      Case FLAG_REQUEST_FOR_PAY
         DecodeFlagRequest = FLAG_REQUEST_FOR_PAY_DESC
      Case FLAG_REQUEST_FOR_STOCK
         DecodeFlagRequest = FLAG_REQUEST_FOR_STOCK_DESC
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DecodeFlagRequest")
   Err.Raise gErrhandler.LastErrNo, "DecodeFlagRequest", gErrhandler.LastErrMsg
End Function

Private Function ValidateCondition() As Boolean
On Error GoTo ErrHandle
   
   Dim enErrType As Enum_ErrorType
   
   ValidateCondition = False
   
   If Len(txtF102No.Text) = 0 _
   And mskDate(CA_F102_DATE_FROM).Text = gConstMskDate _
   And mskDate(CA_F102_DATE_TO).Text = gConstMskDate _
   And cboFlagRequest.listindex = CBO_FLAG_REQUEST_ALL _
   And cboStatus.listindex = CBO_STATUS_ALL Then
      MsgBox GetMsg(Require_Condition), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtF102No.Enabled And txtF102No.Visible Then
         txtF102No.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtF102No.Text, lblF102No.Caption, 1, 20, False, False) Then
      mLock.UnlockUI
      If txtF102No.Enabled And txtF102No.Visible Then
         txtF102No.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date_FromTo_Ex(mskDate(CA_F102_DATE_FROM), mskDate(CA_F102_DATE_TO), "วันที่ใบเบิก (จาก) ", "วันที่ใบเบิก (ถึง) ", False, False, False, enErrType) Then
      mLock.UnlockUI
      Select Case enErrType
         Case ERR_TYPE_FROM
            If mskDate(CA_F102_DATE_FROM).Enabled And mskDate(CA_F102_DATE_TO).Visible Then
               mskDate(CA_F102_DATE_FROM).SetFocus
            End If
         Case ERR_TYPE_TO
            If mskDate(CA_F102_DATE_TO).Enabled And mskDate(CA_F102_DATE_TO).Visible Then
               mskDate(CA_F102_DATE_TO).SetFocus
            End If
      End Select
      GoTo BEFORE_EXIT
   End If
   
   ValidateCondition = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateCondition")
   Err.Raise gErrhandler.LastErrNo, "ValidateCondition", gErrhandler.LastErrMsg
End Function

Private Function ListF102() As Boolean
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
   Dim strF102No As String
   Dim strF102DateFrom As String
   Dim strF102DateTo As String
   Dim strFlagRequest As String
   Dim strStatus As String
   
   ListF102 = False
   
   strServiceName = "E10_LstF102"
   
   mCArray.Clear
   mCGridEx.Rebind

   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   strOrgID = gUser.ORG_ID
   strF102No = txtF102No.Text
   strF102DateFrom = DateDMY2YMD(mskDate(CA_F102_DATE_FROM).Text)
   strF102DateTo = DateDMY2YMD(mskDate(CA_F102_DATE_TO).Text)
   strFlagRequest = EncodeFlagRequest(cboFlagRequest.listindex)
   strStatus = EncodeStatus(cboStatus.listindex)
   
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", strOrgID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "F102_NO", strF102No) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "F102_DATE_FROM", strF102DateFrom) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "F102_DATE_TO", strF102DateTo) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "FLAG_REQUEST", strFlagRequest) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "STATUS", strStatus) Then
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
   
   If lngRowCount <> 0 Then
      ReDim strData(GCOL.C_COUNT) As String
      Set cls = New clsPipeData
      
      With cls
         If Not .init(gSaSc, ColumnPipe, lngRowCount, GCOL.C_COUNT, lngSout) Then
            GoTo BEFORE_EXIT
         End If
               
         Call .SetValue(GCOL.C_F102_ID, "F102_ID")
         Call .SetValue(GCOL.C_F102_NO, "F102_NO")
         Call .SetValue(GCOL.C_F102_DATE, "F102_DATE")
         Call .SetValue(GCOL.C_FLAG_REQUEST, "FLAG_REQUEST")
         Call .SetValue(GCOL.C_STATUS, "STATUS")
         Call .SetValue(GCOL.C_FLAG_PARTIAL_REC, "FLAG_PARTIAL_REC")
         Call .SetValue(GCOL.C_PURCHASE_DESC, "PURCHASE_DESC")
         Call .SetValue(GCOL.C_SECTION_NAME, "SECTION_NAME")
         Call .SetValue(GCOL.C_SECTION_FROM, "SECTION_FROM")
         Call .SetValue(GCOL.C_SECTION_TO, "SECTION_TO")
         Call .SetValue(GCOL.C_FLAG_CANCEL_REC, "FLAG_CANCEL_REC")
         
         
         For i = 1 To lngRowCount
            strData(GCOL.C_F102_ID) = .GetValue(GCOL.C_F102_ID)
            strData(GCOL.C_F102_NO) = .GetValue(GCOL.C_F102_NO)
            strData(GCOL.C_F102_DATE) = ThaiDate(.GetValue(GCOL.C_F102_DATE))
            strData(GCOL.C_FLAG_REQUEST) = DecodeFlagRequest(.GetValue(GCOL.C_FLAG_REQUEST))
            strData(GCOL.C_FLAG_PARTIAL_REC) = .GetValue(GCOL.C_FLAG_PARTIAL_REC)
            strData(GCOL.C_FLAG_CANCEL_REC) = .GetValue(GCOL.C_FLAG_CANCEL_REC)
            strData(GCOL.C_PURCHASE_DESC) = .GetValue(GCOL.C_PURCHASE_DESC)
            strData(GCOL.C_STATUS) = GetF102StatusDesc(.GetValue(GCOL.C_STATUS), strData(GCOL.C_PURCHASE_DESC), strData(GCOL.C_FLAG_PARTIAL_REC), strData(GCOL.C_FLAG_CANCEL_REC))
            strData(GCOL.C_SECTION_NAME) = .GetValue(GCOL.C_SECTION_NAME)
            strData(GCOL.C_SECTION_FROM) = .GetValue(GCOL.C_SECTION_FROM)
            strData(GCOL.C_SECTION_TO) = .GetValue(GCOL.C_SECTION_TO)
            
            If Not mCArray.Add(strData) Then
               GoTo BEFORE_EXIT
            End If
         Next i
      End With
      
      mCGridEx.Rebind
   
   End If
   
   ListF102 = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "ListF102")
   Err.Raise gErrhandler.LastErrNo, "ListF102", gErrhandler.LastErrMsg
End Function



