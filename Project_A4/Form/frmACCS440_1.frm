VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS440_1 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "ค้นหาข้อมูลสินทรัพย์ กลุ่มครุภัณฑ์สำรวจ [frmACCS440_1]"
   ClientHeight    =   6780
   ClientLeft      =   2760
   ClientTop       =   3750
   ClientWidth     =   10365
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6780
   ScaleWidth      =   10365
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   1545
      Left            =   30
      TabIndex        =   2
      Top             =   20
      Width           =   10275
      Begin EMS.SmartTextBox txtSurveyName 
         Height          =   315
         Left            =   1530
         TabIndex        =   17
         Top             =   630
         Width           =   3630
         _ExtentX        =   6403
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
      Begin VB.ComboBox cboSurveyType 
         Height          =   315
         Left            =   1530
         Style           =   2  'Dropdown List
         TabIndex        =   7
         Top             =   280
         Width           =   3660
      End
      Begin VB.CommandButton cmdDate 
         Height          =   315
         Index           =   1
         Left            =   7935
         Style           =   1  'Graphical
         TabIndex        =   6
         TabStop         =   0   'False
         Top             =   630
         Width           =   375
      End
      Begin VB.CommandButton cmdDate 
         Height          =   315
         Index           =   0
         Left            =   7935
         Style           =   1  'Graphical
         TabIndex        =   5
         TabStop         =   0   'False
         Top             =   280
         Width           =   375
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   375
         Left            =   8850
         TabIndex        =   4
         Top             =   240
         Width           =   1230
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   375
         Left            =   8850
         TabIndex        =   3
         Top             =   690
         Width           =   1230
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   315
         Index           =   0
         Left            =   6780
         TabIndex        =   8
         Top             =   285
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
         Left            =   6780
         TabIndex        =   9
         Top             =   630
         Width           =   1140
         _ExtentX        =   2011
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtSTCodeFr 
         Height          =   315
         Left            =   1530
         TabIndex        =   18
         TabStop         =   0   'False
         Top             =   990
         Width           =   570
         _ExtentX        =   1005
         _ExtentY        =   556
         Alignment       =   2
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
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
      Begin EMS.SmartTextBox txtSurveyNoFr 
         Height          =   315
         Left            =   2310
         TabIndex        =   19
         Top             =   990
         Width           =   2160
         _ExtentX        =   3810
         _ExtentY        =   556
         Alignment       =   2
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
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
      Begin EMS.SmartTextBox txtSTCodeTo 
         Height          =   315
         Left            =   5400
         TabIndex        =   21
         TabStop         =   0   'False
         Top             =   990
         Width           =   570
         _ExtentX        =   1005
         _ExtentY        =   556
         Alignment       =   2
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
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
      Begin EMS.SmartTextBox txtSurveyNoTo 
         Height          =   315
         Left            =   6150
         TabIndex        =   22
         Top             =   990
         Width           =   2160
         _ExtentX        =   3810
         _ExtentY        =   556
         Alignment       =   2
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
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
      Begin VB.Label lblDash 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "-"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   3
         Left            =   6000
         TabIndex        =   23
         Top             =   1050
         Width           =   75
      End
      Begin VB.Label lblDash 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "-"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   0
         Left            =   2160
         TabIndex        =   20
         Top             =   1050
         Width           =   75
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ชื่อครุภัณฑ์"
         Height          =   195
         Left            =   690
         TabIndex        =   15
         Top             =   690
         Width           =   750
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "หมายเลขครุภัณฑ์"
         Height          =   195
         Left            =   240
         TabIndex        =   14
         Top             =   1050
         Width           =   1200
      End
      Begin VB.Label Label113 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   1
         Left            =   6515
         TabIndex        =   13
         Top             =   690
         Width           =   180
      End
      Begin VB.Label Label104 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่ตรวจรับ"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   1
         Left            =   5810
         TabIndex        =   12
         Top             =   345
         Width           =   885
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ประเภทครุภัณฑ์"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   330
         TabIndex        =   11
         Top             =   345
         Width           =   1110
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         Height          =   195
         Left            =   5085
         TabIndex        =   10
         Top             =   1050
         Width           =   180
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   9075
      TabIndex        =   1
      Top             =   6280
      Width           =   1230
   End
   Begin VB.CommandButton cmdChoose 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   30
      TabIndex        =   0
      Top             =   6280
      Width           =   1230
   End
   Begin GridEX20.GridEX grdData 
      Height          =   4605
      Left            =   30
      TabIndex        =   16
      Top             =   1575
      Width           =   10275
      _ExtentX        =   18124
      _ExtentY        =   8123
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
      FormatStyle(1)  =   "frmACCS440_1.frx":0000
      FormatStyle(2)  =   "frmACCS440_1.frx":015C
      FormatStyle(3)  =   "frmACCS440_1.frx":020C
      FormatStyle(4)  =   "frmACCS440_1.frx":02C0
      FormatStyle(5)  =   "frmACCS440_1.frx":0398
      FormatStyle(6)  =   "frmACCS440_1.frx":0450
      FormatStyle(7)  =   "frmACCS440_1.frx":0530
      ImageCount      =   0
      PrinterProperties=   "frmACCS440_1.frx":0550
   End
End
Attribute VB_Name = "frmACCS440_1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS440_1"
Private Const SCREEN_ID = "ACCS440_1"
Private Const TITLE_NAME = "ค้นหาข้อมูลสินทรัพย์ กลุ่มครุภัณฑ์สำรวจ"

Private Enum GCOL
   C_SURVEY_NO
   C_ASSET_SURVEY_NAME
   C_MAKE_NAME
   C_RECEIVE_DATE
   C_PRICE
   C_SURVEY_ID
   C_SURVEY_TYPE_NAME
   C_SURVEY_TYPE_ID
   C_COUNT
End Enum

Private mCArray As CgrdArray
Private mCGridEX As CGridEX
Private mSurveyTypeData() As OffEqType

Private mLockedOrg As Boolean
Private mSelected As Boolean
Private mSurveyNo As String
Private mSurveyID As String
Private mSurveyName As String
Private mSurveyTypeName As String
Private mPrice As String

Private iMode As Enum_ScrMode

'###############################################
'##                                              Property                                                    ##
'###############################################

Public Property Let P_LOCKED_ORG(value As Boolean)
   mLockedOrg = value
End Property

Public Property Get P_SELECTED() As Boolean
   P_SELECTED = mSelected
End Property

Public Property Get P_SURVEY_ID() As String
   P_SURVEY_ID = mSurveyID
End Property

Public Property Get P_SURVEY_NO() As String
   P_SURVEY_NO = mSurveyNo
End Property

Public Property Get P_ASSET_SURVEY_NAME() As String
   P_ASSET_SURVEY_NAME = mSurveyName
End Property

Public Property Get P_SURVEY_TYPE_NAME() As String
   P_SURVEY_TYPE_NAME = mSurveyTypeName
End Property

Public Property Get P_PRICE() As String
   P_PRICE = mPrice
End Property

Private Sub SetLocalMode(ScrMode As Enum_ScrMode)
On Error GoTo ErrHandle

   Select Case ScrMode
      Case initial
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

   iMode = initial
   Call SetLocalMode(iMode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ResetScreen")
   Err.Raise gErrhandler.LastErrNo, "ResetScreen", gErrhandler.LastErrMsg
End Sub

Private Sub cboSurveyType_Change()
On Error GoTo ErrHandle

   ResetScreen
   ClearGrid

   cboSurveyType.tag = mSurveyTypeData(cboSurveyType.listindex).id
   txtSTCodeFr.Text = mSurveyTypeData(cboSurveyType.listindex).Code
   txtSTCodeTo.Text = mSurveyTypeData(cboSurveyType.listindex).Code
   
   If cboSurveyType.Text = "ทั้งหมด" Then
      txtSurveyNoFr.Enabled = False
      txtSurveyNoTo.Enabled = False
   Else
      txtSurveyNoFr.Enabled = True
      txtSurveyNoTo.Enabled = True
   End If
  
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboSurveyType_Change")
   Err.Raise gErrhandler.LastErrNo, "cboSurveyType_Change", gErrhandler.LastErrMsg
End Sub

Private Sub cboSurveyType_Click()
On Error GoTo ErrHandle

   ResetScreen
   ClearGrid

   cboSurveyType.tag = mSurveyTypeData(cboSurveyType.listindex).id
   txtSTCodeFr.Text = mSurveyTypeData(cboSurveyType.listindex).Code
   txtSTCodeTo.Text = mSurveyTypeData(cboSurveyType.listindex).Code
   
   If cboSurveyType.Text = "ทั้งหมด" Then
      txtSurveyNoFr.Enabled = False
      txtSurveyNoTo.Enabled = False
   Else
      txtSurveyNoFr.Enabled = True
      txtSurveyNoTo.Enabled = True
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboSurveyType_Click")
   Err.Raise gErrhandler.LastErrNo, "cboSurveyType_Click", gErrhandler.LastErrMsg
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
   
   If Not A4_SrhAssetSurvey Then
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
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อครุภัณฑ์", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ยี่ห้อ", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ตรวจรับ", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาทรัพย์สินสุทธิ", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ID", 0, jgexAlignCenter, , , False)

   m_TotalWidth = 21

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
   
      txtSurveyName.maxLength = 100
      cmdDate(0).Picture = LoadResPicture("CALENDAR", 0)
      cmdDate(1).Picture = LoadResPicture("CALENDAR", 0)
      
       txtSTCodeFr.maxLength = 4
       txtSTCodeFr.alignMent = vbCenter
       txtSurveyNoFr.maxLength = 13
       txtSurveyNoFr.alignMent = vbLeftJustify
   
       txtSTCodeTo.maxLength = 4
       txtSTCodeTo.alignMent = vbCenter
       txtSurveyNoTo.maxLength = 13
       txtSurveyNoTo.alignMent = vbLeftJustify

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
  
   cboSurveyType.tabIndex = Index
   Index = Index + 1
   txtSurveyName.tabIndex = Index
   Index = Index + 1
   mskDate(0).tabIndex = Index
   Index = Index + 1
   cmdDate(0).tabIndex = Index
   Index = Index + 1
   mskDate(1).tabIndex = Index
   Index = Index + 1
   cmdDate(1).tabIndex = Index
   Index = Index + 1
   txtSTCodeFr.tabIndex = Index
   Index = Index + 1
   txtSurveyNoFr.tabIndex = Index
   Index = Index + 1

   Index = Index + 1
   txtSTCodeTo.tabIndex = Index
   Index = Index + 1
   txtSurveyNoTo.tabIndex = Index
   Index = Index + 1
   
   cmdSearch.tabIndex = Index
   Index = Index + 1
   cmdCancel.tabIndex = Index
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
   
    txtSurveyName.Text = ""
    mskDate(0).Text = gConstMskDate
    mskDate(1).Text = gConstMskDate
    cboSurveyType.Text = "ทั้งหมด"
 
    txtSTCodeFr.Text = ""
    txtSurveyNoFr.Text = ""
    
    txtSTCodeTo.Text = ""
    txtSurveyNoTo.Text = ""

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
   mSurveyID = mCArray(grdData.row, GCOL.C_SURVEY_ID)
   mSurveyNo = mCArray(grdData.row, GCOL.C_SURVEY_NO)
   mSurveyName = mCArray(grdData.row, GCOL.C_ASSET_SURVEY_NAME)
   mSurveyTypeName = mCArray(grdData.row, GCOL.C_SURVEY_TYPE_NAME)
   mPrice = mCArray(grdData.row, GCOL.C_PRICE)
      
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
    
    If Not AccValidate_Date_FromTo_Ex(mskDate(0), mskDate(1), "วันที่ตรวจรับ (จาก)", "วันที่ตรวจรับ (ถึง)", False, False, , enErrType) Then
      mLock.UnlockUI
      Call CtrlSetFocusFromTo(mskDate(0), mskDate(1), enErrType)
      GoTo BEFORE_EXIT
    End If
    
    If Not AccValidate_TextBox_FromTo(txtSurveyNoFr, txtSurveyNoTo, "หมายเลขครุภัณฑ์ (จาก)", "หมายเลขครุภัณฑ์ (ถึง)", False, False, , enErrType) Then
      mLock.UnlockUI
      Call CtrlSetFocusFromTo(txtSurveyNoFr, txtSurveyNoTo, enErrType)
      GoTo BEFORE_EXIT
    End If
    
   ValidateCondition = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateCondition")
   Err.Raise gErrhandler.LastErrNo, "ValidateCondition", gErrhandler.LastErrMsg
End Function

Private Function A4_SrhAssetSurvey() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim i As Integer
   Dim lngRowCount As Long
   Dim lngColCount As Long
   Dim strData() As String
   Dim cls As clsPipeData
   Dim sSurveyNoFr As String
   Dim sSurveyNoTo As String

   A4_SrhAssetSurvey = False
     
   mCArray.Clear
   mCGridEX.Rebind

   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
 
  sSurveyNoFr = ""
  If txtSTCodeFr.Text <> "" And txtSurveyNoFr.Text <> "" Then
    sSurveyNoFr = txtSTCodeFr.Text & "-" & txtSurveyNoFr.Text
  End If
  
  sSurveyNoTo = ""
  If txtSTCodeTo.Text <> "" And txtSurveyNoTo.Text <> "" Then
    sSurveyNoTo = txtSTCodeTo.Text & "-" & txtSurveyNoTo.Text
  End If
  
  sSurveyNoFr = txtSTCodeFr.Text & "-" & txtSurveyNoFr.Text
  sSurveyNoTo = txtSTCodeTo.Text & "-" & txtSurveyNoTo.Text
  If Len(txtSurveyNoFr.Text) = 0 Then sSurveyNoFr = ""
  If Len(txtSurveyNoTo.Text) = 0 Then sSurveyNoTo = ""
  
   If Not SASDAddVar(gSaSc, lngSin, "SURVEY_TYPE_ID", cboSurveyType.tag) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "SURVEY_NO_FR", sSurveyNoFr) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "SURVEY_NO_TO", sSurveyNoTo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ASSET_SURVEY_NAME", Trim$(txtSurveyName.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "REC_DATE_FR", DateDMY2YMD(mskDate(0).Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "REC_DATE_TO", DateDMY2YMD(mskDate(1).Text)) Then GoTo BEFORE_EXIT
  
   If Not CallService(gSaSc, "A4_SrhAssetSurvey", lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, lngSout, lngRetCode, strRetMsg, True) Then GoTo BEFORE_EXIT

   lngRowCount = val(SASDGetValue(gSaSc, lngSout, "ROW_COUNT"))
   lngColCount = val(SASDGetValue(gSaSc, lngSout, "COL_COUNT"))
   ReDim strData(GCOL.C_COUNT) As String
   Set cls = New clsPipeData
   
   With cls
      If Not .init(gSaSc, ColumnPipe, lngRowCount, GCOL.C_COUNT, lngSout) Then
         GoTo BEFORE_EXIT
      End If

      Call .SetValue(GCOL.C_SURVEY_ID, "SURVEY_ID")
      Call .SetValue(GCOL.C_SURVEY_NO, "SURVEY_NO")
      Call .SetValue(GCOL.C_ASSET_SURVEY_NAME, "ASSET_SURVEY_NAME")
      Call .SetValue(GCOL.C_SURVEY_TYPE_ID, "SURVEY_TYPE_ID")
      Call .SetValue(GCOL.C_SURVEY_TYPE_NAME, "SURVEY_TYPE_NAME")
      Call .SetValue(GCOL.C_MAKE_NAME, "MAKE_NAME")
      Call .SetValue(GCOL.C_RECEIVE_DATE, "RECEIVE_DATE")
      Call .SetValue(GCOL.C_PRICE, "PRICE")

      For i = 1 To lngRowCount
         strData(GCOL.C_SURVEY_ID) = .GetValue(GCOL.C_SURVEY_ID)
         strData(GCOL.C_SURVEY_NO) = .GetValue(GCOL.C_SURVEY_NO)
         strData(GCOL.C_ASSET_SURVEY_NAME) = .GetValue(GCOL.C_ASSET_SURVEY_NAME)
         strData(GCOL.C_SURVEY_TYPE_ID) = .GetValue(GCOL.C_SURVEY_TYPE_ID)
         strData(GCOL.C_SURVEY_TYPE_NAME) = .GetValue(GCOL.C_SURVEY_TYPE_NAME)
         strData(GCOL.C_MAKE_NAME) = .GetValue(GCOL.C_MAKE_NAME)
         strData(GCOL.C_RECEIVE_DATE) = ThaiDate(.GetValue(GCOL.C_RECEIVE_DATE))
         strData(GCOL.C_PRICE) = Format_Number(.GetValue(GCOL.C_PRICE))
         
         If Not mCArray.Add(strData) Then
            GoTo BEFORE_EXIT
         End If
      Next i
   End With
   
   mCGridEX.Rebind
   
   A4_SrhAssetSurvey = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "A4_SrhAssetSurvey")
   Err.Raise gErrhandler.LastErrNo, "A4_SrhAssetSurvey", gErrhandler.LastErrMsg
End Function

Private Function LoadCboData() As Boolean
On Error GoTo ErrHandle
   
  Call LoadCboSurveyType(cboSurveyType, mSurveyTypeData, True)
  cboSurveyType.Text = "ทั้งหมด"
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadCboData")
   Err.Raise gErrhandler.LastErrNo, "LoadCboData", gErrhandler.LastErrMsg
End Function

Private Sub txtSurveyName_Change()
On Error GoTo ErrHandle

   ResetScreen
   ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtSurveyName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtSurveyNoFr_Change()
On Error GoTo ErrHandle
   ResetScreen
   Call ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtSurveyNoFr_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtSurveyNoTo_Change()
On Error GoTo ErrHandle
   ResetScreen
   Call ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtSurveyNoTo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
