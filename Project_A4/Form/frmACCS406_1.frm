VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS406_1 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ค้นหาสินทรัพย์ เครื่องใช้สำนักงาน [ACCS406_1]"
   ClientHeight    =   6780
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   10365
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6780
   ScaleWidth      =   10365
   StartUpPosition =   2  'CenterScreen
   Begin EMS.SmartTextBox txtOffEq_name 
      Height          =   315
      Left            =   3030
      TabIndex        =   0
      Top             =   1020
      Width           =   5070
      _ExtentX        =   8943
      _ExtentY        =   556
      BorderStyle     =   0
      BorderColor     =   0
      DisableForeColor=   16777215
      MaxLength       =   100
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
   Begin VB.CommandButton cmdChoose 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   60
      TabIndex        =   16
      Top             =   6345
      Width           =   1230
   End
   Begin VB.CommandButton cmdEnd 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   9045
      TabIndex        =   15
      Top             =   6330
      Width           =   1230
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   1905
      Left            =   60
      TabIndex        =   1
      Top             =   0
      Width           =   10275
      Begin EMS.SmartTextBox txtOffEqIDTo2 
         Height          =   315
         Left            =   6440
         TabIndex        =   22
         Top             =   630
         Width           =   1590
         _ExtentX        =   2805
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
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
      Begin EMS.SmartTextBox txtOffEqIDTo1 
         Height          =   315
         Left            =   5750
         TabIndex        =   21
         Top             =   630
         Width           =   495
         _ExtentX        =   873
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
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
      Begin EMS.SmartTextBox txtOffEqIDFrom2 
         Height          =   315
         Left            =   3630
         TabIndex        =   18
         Top             =   630
         Width           =   1590
         _ExtentX        =   2805
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxLength       =   10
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
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   300
         Left            =   8850
         TabIndex        =   6
         Top             =   570
         Width           =   1335
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   300
         Left            =   8850
         TabIndex        =   5
         Top             =   240
         Width           =   1335
      End
      Begin VB.CommandButton cmdDate 
         Height          =   315
         Index           =   0
         Left            =   4170
         Style           =   1  'Graphical
         TabIndex        =   4
         TabStop         =   0   'False
         Top             =   1410
         Width           =   375
      End
      Begin VB.CommandButton cmdDate 
         Height          =   315
         Index           =   1
         Left            =   6870
         Style           =   1  'Graphical
         TabIndex        =   3
         TabStop         =   0   'False
         Top             =   1410
         Width           =   375
      End
      Begin VB.ComboBox cboOffEqtype 
         Height          =   315
         Left            =   2970
         Style           =   2  'Dropdown List
         TabIndex        =   2
         Top             =   240
         Width           =   5070
      End
      Begin EMS.SmartTextBox txtOffEqIDFrom1 
         Height          =   315
         Left            =   2970
         TabIndex        =   7
         Top             =   630
         Width           =   480
         _ExtentX        =   847
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
         InputStyle      =   1
         MaxLength       =   20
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
         TabIndex        =   8
         Top             =   1410
         Width           =   1140
         _ExtentX        =   2011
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
         Left            =   5700
         TabIndex        =   9
         Top             =   1410
         Width           =   1140
         _ExtentX        =   2011
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin VB.Label Label6 
         BackColor       =   &H00FFFFFF&
         Caption         =   "-"
         Height          =   345
         Left            =   6320
         TabIndex        =   23
         Top             =   690
         Width           =   345
      End
      Begin VB.Label Label5 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ถึง"
         Height          =   345
         Left            =   5390
         TabIndex        =   20
         Top             =   690
         Width           =   285
      End
      Begin VB.Label Label4 
         BackColor       =   &H00FFFFFF&
         Caption         =   "-"
         Height          =   255
         Left            =   3510
         TabIndex        =   19
         Top             =   690
         Width           =   225
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ประเภทครุภัณฑ์"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   1770
         TabIndex        =   14
         Top             =   300
         Width           =   1110
      End
      Begin VB.Label Label104 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่ตรวจรับ"
         ForeColor       =   &H00000000&
         Height          =   210
         Index           =   1
         Left            =   990
         TabIndex        =   13
         Top             =   1440
         Width           =   1860
      End
      Begin VB.Label Label113 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   330
         Index           =   1
         Left            =   5130
         TabIndex        =   12
         Top             =   1440
         Width           =   420
      End
      Begin VB.Label Label2 
         BackColor       =   &H00FFFFFF&
         Caption         =   "หมายเลขครุภัณฑ์"
         Height          =   315
         Left            =   1680
         TabIndex        =   11
         Top             =   690
         Width           =   1305
      End
      Begin VB.Label Label3 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ชื่อครุภัณฑ์"
         Height          =   225
         Left            =   2100
         TabIndex        =   10
         Top             =   1080
         Width           =   795
      End
   End
   Begin GridEX20.GridEX grdData 
      Height          =   4245
      Left            =   60
      TabIndex        =   17
      Top             =   1920
      Width           =   10275
      _ExtentX        =   18124
      _ExtentY        =   7488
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
      FormatStylesCount=   7
      FormatStyle(1)  =   "frmACCS406_1.frx":0000
      FormatStyle(2)  =   "frmACCS406_1.frx":015C
      FormatStyle(3)  =   "frmACCS406_1.frx":020C
      FormatStyle(4)  =   "frmACCS406_1.frx":02C0
      FormatStyle(5)  =   "frmACCS406_1.frx":0398
      FormatStyle(6)  =   "frmACCS406_1.frx":0450
      FormatStyle(7)  =   "frmACCS406_1.frx":0530
      ImageCount      =   0
      PrinterProperties=   "frmACCS406_1.frx":0550
   End
End
Attribute VB_Name = "frmACCS406_1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS406_1"
Private Const SCREEN_ID = "ACCS406_1"
Private Const TITLE_NAME = "ค้นหาข้อมูลสินทรัพย์ กลุ่มเครื่องใช้สำนักงาน"

Private Enum GCOL
   OFF_EQ_NO
   OFF_EQ_NAME
   RECEIVE_DATE
   PRICE
   OFF_EQ_ID
   OFF_EQ_TYPE_NAME
   C_COUNT
End Enum

Private Const DATE_FROM = 0
Private Const DATE_TO = 1

Private mCArray As CgrdArray
Private mCGridEX As CGridEX
Private mOffTypeData() As OffEqType
Private mcArrayBookBank As CgrdArray

Private mLockedOrg As Boolean
Private mSelected As Boolean
Private mOffEqNo As String
Private mOffEqType As String
Private mOffEqID As String
Private mOffEqName As String
Private mReceive_date As String
Private mPrice As String
Private mOffEqTypeName As String

Private iMode As Enum_ScrMode

Private Sub SetLocalMode(ScrMode As Enum_ScrMode)
On Error GoTo ErrHandle

   Select Case ScrMode
      Case Initial
         grdData.Enabled = False
         cmdChoose.Enabled = False
      Case Ready
         grdData.Enabled = True
         cmdChoose.Enabled = True
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Setlocalmode")
   Err.Raise gErrhandler.LastErrNo, "Setlocalmode", gErrhandler.LastErrMsg
End Sub

Private Sub ResetScreen()
On Error GoTo ErrHandle

   iMode = Initial
   Call SetLocalMode(iMode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ResetScreen")
   Err.Raise gErrhandler.LastErrNo, "ResetScreen", gErrhandler.LastErrMsg
End Sub

'###############################################
'##                                              Property                                                    ##
'###############################################

Public Property Let P_LOCKED_ORG(value As Boolean)
   mLockedOrg = value
End Property

Public Property Get P_SELECTED() As Boolean
   P_SELECTED = mSelected
End Property

Public Property Get P_OFF_EQ_NO() As String
   P_OFF_EQ_NO = mOffEqNo
End Property

Public Property Get P_OFF_EQ_ID() As String
   P_OFF_EQ_ID = mOffEqID
End Property

Public Property Get P_OFF_EQ_NAME() As String
   P_OFF_EQ_NAME = mOffEqName
End Property

Public Property Get P_OFF_EQ_TYPE() As String
   P_OFF_EQ_TYPE = mOffEqType
End Property

Public Property Get P_OFF_EQ_TYPE_NAME() As String
   P_OFF_EQ_TYPE_NAME = mOffEqTypeName
End Property

Public Property Get P_RECEIVE_DATE() As String
   P_RECEIVE_DATE = mReceive_date
End Property

Public Property Get P_PRICE() As String
   P_PRICE = mPrice
End Property

Private Sub cboOffEqtype_Change()
On Error GoTo ErrHandle

   ResetScreen
   ClearGrid

   cboOffEqtype.tag = mOffTypeData(cboOffEqtype.listindex).id
   txtOffEqIDFrom1.Text = mOffTypeData(cboOffEqtype.listindex).Code
   txtOffEqIDTo1.Text = mOffTypeData(cboOffEqtype.listindex).Code
   
   If cboOffEqtype.Text = "ทั้งหมด" Then
      txtOffEqIDFrom2.Enabled = False
      txtOffEqIDTo2.Enabled = False
   Else
      txtOffEqIDFrom2.Enabled = True
      txtOffEqIDTo2.Enabled = True
   End If
  
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboOffEqtype_Change")
   Err.Raise gErrhandler.LastErrNo, "cboOffEqtype_Change", gErrhandler.LastErrMsg
End Sub

Private Sub cboOffEqtype_Click()
On Error GoTo ErrHandle

   ResetScreen
   ClearGrid

   cboOffEqtype.tag = mOffTypeData(cboOffEqtype.listindex).id
   txtOffEqIDFrom1.Text = mOffTypeData(cboOffEqtype.listindex).Code
   txtOffEqIDTo1.Text = mOffTypeData(cboOffEqtype.listindex).Code
   
   If cboOffEqtype.Text = "ทั้งหมด" Then
      txtOffEqIDFrom2.Enabled = False
      txtOffEqIDTo2.Enabled = False
   Else
      txtOffEqIDFrom2.Enabled = True
      txtOffEqIDTo2.Enabled = True
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboOffEqtype_Click")
   Err.Raise gErrhandler.LastErrNo, "cboOffEqtype_Click", gErrhandler.LastErrMsg
End Sub

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   
   Call ClearCondition
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDate_Click(Index As Integer)
On Error GoTo ErrHandle
   
   Call ClickCalendar(mskDate(Index))
   
   mLock.UnlockUI
   If mskDate(Index).Enabled Then
      mskDate(Index).SetFocus
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDate_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub



Private Sub cmdEnd_Click()
On Error GoTo ErrHandle
   
   mSelected = False
   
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
   
   Call InitForm_Style(Me, blnSetGrid:=True)
   Call InitialGrid
   Call LoadCboData
   Call SetControlProperty
   Call SetTabIndex
   Call InitialData
   
Dim From1Index As Integer
Dim From2Index As Integer
   
   From1Index = txtOffEqIDFrom1.tabIndex
   From2Index = txtOffEqIDTo1.tabIndex
   
   Call SetSmartTextBoxProperty(txtOffEqIDFrom1, From1Index, True)
   Call SetSmartTextBoxProperty(txtOffEqIDTo1, From2Index, True)
   
   
   Me.Caption = SetFormCaption(TITLE_NAME, SCREEN_ID)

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

'###############################################
'##                                Command Button Event                                    ##
'###############################################

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   ResetScreen
   
   If Not ValidateCondition Then
      GoTo BEFORE_EXIT
   End If
   
   If Not ListAssetOff Then
      GoTo BEFORE_EXIT
   End If
   
   iMode = Ready
   Call SetLocalMode(iMode)
   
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



Private Sub cmdChoose_Click()
On Error GoTo ErrHandle

   Call ChooseClick
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdChoose_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle
   
   mSelected = False
   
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



'###############################################
'##                                     Common Event                                               ##
'###############################################


Private Sub grdData_DblClick()
On Error GoTo ErrHandle

   Call ChooseClick
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_DblClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_Change(Index As Integer)
On Error GoTo ErrHandle
   
   Call ClearGrid
   ResetScreen
   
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
   
   Call SetHighLightMaskEdBox(mskDate(Index))
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_GotFocus")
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

   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, True, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขครุภัณฑ์", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อครุภัณฑ์", 6, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ตรวจรับ", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาทรัพย์สินสุทธิ", 6, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ID", 0, jgexAlignCenter, , , False)

   m_TotalWidth = 20

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, GRID_ROW_HEADER_WIDTH)
   Call mCArray.init(GCOL.C_COUNT)
   Call mCGridEX.InitObject(grdData, mCArray, , False)

   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitialGrid")
   Err.Raise gErrhandler.LastErrNo, "InitialGrid", gErrhandler.LastErrMsg
End Sub

Private Sub SetControlProperty()
On Error GoTo ErrHandle

   Dim obj As control
   Dim i As Integer
   
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.alignMent = vbLeftJustify
         obj.inputStyle = eNormal
         obj.maxLength = 0
         obj.MaxValue = 0
         obj.TabStop = True
      ElseIf TypeOf obj Is MaskEdBox Then
         obj.TabStop = True
      ElseIf TypeOf obj Is CommandButton Then
         obj.TabStop = True
      ElseIf TypeOf obj Is ComboBox Then
         obj.TabStop = True
      End If
   Next
   
   cmdDate(0).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(1).Picture = LoadResPicture("CALENDAR", 0)
   txtOffEqIDFrom2.maxLength = 13
   txtOffEqIDTo2.maxLength = 13
   txtOffEq_name.maxLength = 100
   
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
  
   cboOffEqtype.tabIndex = Index
   Index = Index + 1
   txtOffEqIDFrom2.tabIndex = Index
   Index = Index + 1
   txtOffEqIDTo2.tabIndex = Index
   Index = Index + 1
   txtOffEq_name.tabIndex = Index
   Index = Index + 1
   mskDate(DATE_FROM).tabIndex = Index
   Index = Index + 1
   cmdDate(DATE_FROM).tabIndex = Index
   Index = Index + 1
   mskDate(DATE_TO).tabIndex = Index
   Index = Index + 1
   cmdDate(DATE_TO).tabIndex = Index
   Index = Index + 1
   cmdSearch.tabIndex = Index
   Index = Index + 1
   cmdCancel.tabIndex = Index
   Index = Index + 1
   grdData.tabIndex = Index
   Index = Index + 1
   cmdChoose.tabIndex = Index
   Index = Index + 1
   cmdEnd.tabIndex = Index

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabIndex")
   Err.Raise gErrhandler.LastErrNo, "SetTabIndex", gErrhandler.LastErrMsg
End Sub

Private Sub InitialData()
On Error GoTo ErrHandle
   
   Me.Caption = TITLE_NAME
   Screen.MousePointer = vbDefault
   
   mSelected = False
   
   cmdChoose.Enabled = False

   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitialData")
   Err.Raise gErrhandler.LastErrNo, "InitialData", gErrhandler.LastErrMsg
End Sub

Private Sub ClearCondition()
On Error GoTo ErrHandle
   
 txtOffEqIDFrom2.Text = ""
 txtOffEqIDTo2.Text = ""
 txtOffEq_name.Text = ""
 mskDate(0).Text = gConstMskDate
 mskDate(1).Text = gConstMskDate
 cboOffEqtype.Text = "ทั้งหมด"

   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearData")
   Err.Raise gErrhandler.LastErrNo, "ClearData", gErrhandler.LastErrMsg
End Sub

Private Sub ClearGrid()
On Error GoTo ErrHandle
   
   If mCArray.ItemCount = 0 Then
      GoTo BEFORE_EXIT
   End If
   
   mCArray.Clear
   mCGridEX.Rebind
   
   cmdChoose.Enabled = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   Err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Sub

Private Sub ChooseClick()
On Error GoTo ErrHandle
   
   If mCArray.ItemCount = 0 Then
      GoTo BEFORE_EXIT
   End If
   
   mSelected = True
   mOffEqNo = mCArray(grdData.row, GCOL.OFF_EQ_NO)
   mOffEqID = mCArray(grdData.row, GCOL.OFF_EQ_ID)
   mOffEqName = mCArray(grdData.row, GCOL.OFF_EQ_NAME)
   mOffEqType = cboOffEqtype.Text
   mReceive_date = mCArray(grdData.row, GCOL.RECEIVE_DATE)
   mPrice = mCArray(grdData.row, GCOL.PRICE)
   mOffEqTypeName = mCArray(grdData.row, GCOL.OFF_EQ_TYPE_NAME)
   
   Unload Me
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ChooesClick")
   Err.Raise gErrhandler.LastErrNo, "ChooesClick", gErrhandler.LastErrMsg
End Sub

Private Function ValidateCondition() As Boolean
On Error GoTo ErrHandle
   
   Dim enErrType As Enum_ErrorType
   
   ValidateCondition = False
   
   If Not AccValidate_TextBox_FromTo(txtOffEqIDFrom2, txtOffEqIDTo2, "หมายเลขครุภัณฑ์ (จาก)", "หมายเลขครุภัณฑ์ (ถึง)", False, False, , enErrType) Then
      mLock.UnlockUI
      Call CtrlSetFocusFromTo(txtOffEqIDFrom2, txtOffEqIDTo2, enErrType)
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date_FromTo_Ex(mskDate(0), mskDate(1), "วันที่ตรวจรับ (จาก)", "วันที่ตรวจรับ (ถึง)", False, False, , enErrType) Then
      mLock.UnlockUI
      Call CtrlSetFocusFromTo(mskDate(0), mskDate(1), enErrType)
      GoTo BEFORE_EXIT
   End If
    
   ValidateCondition = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateCondition")
   Err.Raise gErrhandler.LastErrNo, "ValidateCondition", gErrhandler.LastErrMsg
End Function

Private Function ListAssetOff() As Boolean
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
   Dim sFromNo As String
   Dim sToNo As String

   ListAssetOff = False
   
   strServiceName = "A4_SrhAssetOff"
   
   mCArray.Clear
   mCGridEX.Rebind

   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If

   sFromNo = txtOffEqIDFrom1.Text & "-" & txtOffEqIDFrom2.Text
   sToNo = txtOffEqIDTo1.Text & "-" & txtOffEqIDTo2.Text
   If txtOffEqIDFrom2.Text = "" Then sFromNo = ""
   If txtOffEqIDTo2.Text = "" Then sToNo = ""
   
   If Not SASDAddVar(gSaSc, lngSin, "ACC_STATUS", "A") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "LIKE_OFF_EQ_NO", "Y") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "FROM_OFF_EQ_NO", sFromNo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "TO_OFF_EQ_NO", sToNo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ASSET_OFF_EQ_NAME", txtOffEq_name.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "OFF_EQ_TYPE_ID", cboOffEqtype.tag) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "FROM_RECEIVE_DATE", DateDMY2YMD(mskDate(0).Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "TO_RECEIVE_DATE", DateDMY2YMD(mskDate(1).Text)) Then GoTo BEFORE_EXIT
  
   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
      
   If Not SASDShow_Return_Get(gSaSc, lngSout, lngRetCode, strRetMsg, True) Then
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

      Call .SetValue(GCOL.OFF_EQ_ID, "OFF_EQ_ID")
      Call .SetValue(GCOL.OFF_EQ_NAME, "ASSET_OFF_EQ_NAME")
      Call .SetValue(GCOL.OFF_EQ_NO, "OFF_EQ_NO")
      Call .SetValue(GCOL.PRICE, "PRICE")
      Call .SetValue(GCOL.OFF_EQ_TYPE_NAME, "OFF_EQ_TYPE_NAME")
      Call .SetValue(GCOL.RECEIVE_DATE, "RECEIVE_DATE")

      For i = 1 To lngRowCount
         strData(GCOL.OFF_EQ_ID) = .GetValue(GCOL.OFF_EQ_ID)
         strData(GCOL.OFF_EQ_NAME) = .GetValue(GCOL.OFF_EQ_NAME)
         strData(GCOL.RECEIVE_DATE) = ThaiDate(.GetValue(GCOL.RECEIVE_DATE))
         strData(GCOL.OFF_EQ_NO) = .GetValue(GCOL.OFF_EQ_NO)
         strData(GCOL.PRICE) = Format_Number(.GetValue(GCOL.PRICE))
         strData(GCOL.OFF_EQ_TYPE_NAME) = .GetValue(GCOL.OFF_EQ_TYPE_NAME)
         If Not mCArray.Add(strData) Then
            GoTo BEFORE_EXIT
         End If
      Next i
   End With
   
   mCGridEX.Rebind
   
   ListAssetOff = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "ListAssetOff")
   Err.Raise gErrhandler.LastErrNo, "ListAssetOff", gErrhandler.LastErrMsg
End Function


Private Function LoadCboData() As Boolean
On Error GoTo ErrHandle
   
  Call LoadCboOffEqType(cboOffEqtype, mOffTypeData, True)
  cboOffEqtype.Text = "ทั้งหมด"
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadCboData")
   Err.Raise gErrhandler.LastErrNo, "LoadCboData", gErrhandler.LastErrMsg
End Function

Private Sub txtOffEq_name_Change()
On Error GoTo ErrHandle

   ResetScreen
   ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtOffEq_name_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtOffEqIDFrom2_Change()
On Error GoTo ErrHandle
   ResetScreen
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtOffEqIDFrom2_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtOffEqIDTo2_Change()
On Error GoTo ErrHandle
   ResetScreen
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtOffEqIDTo2_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtBuild_name_Change()
On Error GoTo ErrHandle
   
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtBuild_name_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

