VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS401s 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ค้นหาเอกสารลงทะเบียนคุมสินทรัพย์ กลุ่มเครื่องใช้สำนักงาน"
   ClientHeight    =   6855
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   10395
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6855
   ScaleWidth      =   10395
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdExit 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   9150
      TabIndex        =   20
      Top             =   6420
      Width           =   1185
   End
   Begin VB.CommandButton cmdChoose 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   60
      TabIndex        =   19
      Top             =   6420
      Width           =   1185
   End
   Begin VB.Frame fraCondition 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   1520
      Left            =   60
      TabIndex        =   0
      Top             =   90
      Width           =   10275
      Begin VB.CheckBox chkNoOffNo 
         BackColor       =   &H00FFFFFF&
         Caption         =   "แสดงข้อมูลที่ยังไม่กำหนดหมายเลขครุภัณฑ์"
         Height          =   300
         Left            =   6770
         TabIndex        =   24
         Top             =   1075
         Width           =   3360
      End
      Begin VB.ComboBox cboStatus 
         Height          =   315
         Left            =   1530
         Style           =   2  'Dropdown List
         TabIndex        =   22
         Top             =   700
         Width           =   2100
      End
      Begin VB.CommandButton cmdClear 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   375
         Left            =   8900
         TabIndex        =   7
         Top             =   680
         Width           =   1185
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   375
         Left            =   8900
         TabIndex        =   6
         Top             =   270
         Width           =   1185
      End
      Begin VB.CommandButton cmdDate 
         Height          =   315
         Index           =   0
         Left            =   6255
         Style           =   1  'Graphical
         TabIndex        =   5
         TabStop         =   0   'False
         Top             =   330
         Width           =   375
      End
      Begin VB.CommandButton cmdDate 
         Height          =   315
         Index           =   2
         Left            =   6255
         Style           =   1  'Graphical
         TabIndex        =   4
         TabStop         =   0   'False
         Top             =   700
         Width           =   375
      End
      Begin VB.CommandButton cmdDate 
         Height          =   315
         Index           =   3
         Left            =   8205
         Style           =   1  'Graphical
         TabIndex        =   3
         TabStop         =   0   'False
         Top             =   700
         Width           =   375
      End
      Begin VB.CommandButton cmdDate 
         Height          =   315
         Index           =   1
         Left            =   8205
         Style           =   1  'Graphical
         TabIndex        =   2
         TabStop         =   0   'False
         Top             =   330
         Width           =   375
      End
      Begin VB.ComboBox cboDocType 
         Height          =   315
         ItemData        =   "frmACCS401s.frx":0000
         Left            =   1530
         List            =   "frmACCS401s.frx":0013
         Style           =   2  'Dropdown List
         TabIndex        =   1
         Top             =   1060
         Width           =   4995
      End
      Begin EMS.SmartTextBox txtDocNo 
         Height          =   315
         Left            =   1530
         TabIndex        =   8
         Top             =   330
         Width           =   2100
         _ExtentX        =   3704
         _ExtentY        =   556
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
      Begin MSMask.MaskEdBox mskDate 
         Height          =   315
         Index           =   0
         Left            =   5130
         TabIndex        =   9
         Top             =   330
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   315
         Index           =   2
         Left            =   5130
         TabIndex        =   10
         Top             =   705
         Width           =   1095
         _ExtentX        =   1931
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
         Left            =   7080
         TabIndex        =   11
         Top             =   330
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   315
         Index           =   3
         Left            =   7080
         TabIndex        =   12
         Top             =   705
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin VB.Label lblStatus 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "สถานะ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   975
         TabIndex        =   23
         Top             =   780
         Width           =   465
      End
      Begin VB.Label lblDocNo 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "เลขที่เอกสาร"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   555
         TabIndex        =   18
         Top             =   390
         Width           =   885
      End
      Begin VB.Label lblDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่เอกสาร"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   0
         Left            =   4180
         TabIndex        =   17
         Top             =   390
         Width           =   840
      End
      Begin VB.Label lblDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่ตรวจรับ"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   2
         Left            =   4135
         TabIndex        =   16
         Top             =   765
         Width           =   885
      End
      Begin VB.Label lblDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   3
         Left            =   6770
         TabIndex        =   15
         Top             =   765
         Width           =   180
      End
      Begin VB.Label lblDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   1
         Left            =   6770
         TabIndex        =   14
         Top             =   390
         Width           =   180
      End
      Begin VB.Label lblDocType 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ประเภทเอกสาร"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   360
         TabIndex        =   13
         Top             =   1120
         Width           =   1080
      End
   End
   Begin GridEX20.GridEX grdData 
      Height          =   4725
      Left            =   60
      TabIndex        =   21
      Top             =   1650
      Width           =   10275
      _ExtentX        =   18124
      _ExtentY        =   8334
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
      FormatStylesCount=   7
      FormatStyle(1)  =   "frmACCS401s.frx":0079
      FormatStyle(2)  =   "frmACCS401s.frx":01D5
      FormatStyle(3)  =   "frmACCS401s.frx":0285
      FormatStyle(4)  =   "frmACCS401s.frx":0339
      FormatStyle(5)  =   "frmACCS401s.frx":0411
      FormatStyle(6)  =   "frmACCS401s.frx":04C9
      FormatStyle(7)  =   "frmACCS401s.frx":05A9
      ImageCount      =   0
      PrinterProperties=   "frmACCS401s.frx":05C9
   End
End
Attribute VB_Name = "frmACCS401s"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS401s"
Private Const SCREEN_ID = "ACCS401s"
Private Const TITLE_NAME = "ค้นหาเอกสารลงทะเบียนคุมสินทรัพย์ กลุ่มเครื่องใช้สำนักงาน"

Private Enum GCOL
   C_DOC_NO
   C_DOC_DATE
   C_RECEIVE_DATE
   C_QUANTITY
   C_PRICE
   C_DOC_STATUS
   C_REMARK
   C_REG_DOC_ID
   C_ORG_ID
   C_COUNT
End Enum

Private mCArray As CgrdArray
Private mCGridEX As CGridEX

Private Const CA_DOC_DATE_FROM As Integer = 0
Private Const CA_DOC_DATE_TO As Integer = 1
Private Const CA_RECEIVE_DATE_FROM As Integer = 2
Private Const CA_RECEIVE_DATE_TO As Integer = 3

Private Const SVO_OFF_EQ = "O"

Private mSelected As Boolean
Private mOrgID As String
Private mDocNo As String
Private mRegDocID As String
Private mDoc_status As String

'###############################################
'##                                              Property                                                    ##
'###############################################

Public Property Get P_SELECTED() As Boolean
   P_SELECTED = mSelected
End Property

Public Property Get P_ORG_ID() As String
   P_ORG_ID = mOrgID
End Property

Public Property Get P_DOC_NO() As String
   P_DOC_NO = mDocNo
End Property

Public Property Get P_REG_DOC_ID() As String
   P_REG_DOC_ID = mRegDocID
End Property

Public Property Let P_SERVICE_OPTION(value As String)
   mDoc_status = value
End Property

Private Sub cboStatus_Click()
On Error GoTo ErrHandle

   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboStatus_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub chkNoOffNo_Click()
On Error GoTo ErrHandle
   
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "chkNoOffNo_Click")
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
   If Not mLock.lockUI Then Exit Sub

   Call InitForm_Style(Me, blnSetGrid:=True)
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
   
   If Not SearchRegDoc Then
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
   
   Call ClearData
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdClear_Click")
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
'##                                     Common Event                                               ##
'###############################################

Private Sub cboDocType_Click()
On Error GoTo ErrHandle
   
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboDocType_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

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

Private Sub txtDocNo_Change()
On Error GoTo ErrHandle
   
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDocNo_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtDocNo)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNo_GotFocus")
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

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่เอกสาร", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่เอกสาร", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ตรวจรับ", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนครุภัณฑ์", 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงิน", 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเหตุ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "REG_DOC_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ORG_ID", 0, jgexAlignCenter, , , False)

   m_TotalWidth = 13

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   Call mCArray.init(GCOL.C_COUNT)
   Call mCGridEX.InitObject(grdData, mCArray, , False)

   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True
   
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
         obj.BackColor = &HFFFFFF
         obj.DisableBackColor = &HE0E0E0
      ElseIf TypeOf obj Is MaskEdBox Then
         obj.TabStop = True
      ElseIf TypeOf obj Is CommandButton Then
         obj.TabStop = True
      ElseIf TypeOf obj Is ComboBox Then
         obj.TabStop = True
      ElseIf TypeOf obj Is OptionButton Then
         obj.TabStop = True
      ElseIf TypeOf obj Is CheckBox Then
         obj.TabStop = True
      End If
   Next
   
   For i = 0 To cmdDate.count - 1
      cmdDate(i).Picture = LoadResPicture("CALENDAR", 0)
   Next i
   
   txtDocNo.maxLength = 20
   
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
   txtDocNo.tabIndex = Index
   Index = Index + 1
   cboStatus.tabIndex = Index
   Index = Index + 1
   mskDate(CA_DOC_DATE_FROM).tabIndex = Index
   Index = Index + 1
   cmdDate(CA_DOC_DATE_FROM).tabIndex = Index
   Index = Index + 1
   mskDate(CA_DOC_DATE_TO).tabIndex = Index
   Index = Index + 1
   cmdDate(CA_DOC_DATE_TO).tabIndex = Index
   Index = Index + 1
   mskDate(CA_RECEIVE_DATE_FROM).tabIndex = Index
   Index = Index + 1
   cmdDate(CA_RECEIVE_DATE_FROM).tabIndex = Index
   Index = Index + 1
   mskDate(CA_RECEIVE_DATE_TO).tabIndex = Index
   Index = Index + 1
   cmdDate(CA_RECEIVE_DATE_TO).tabIndex = Index
   Index = Index + 1
   cboDocType.tabIndex = Index
   Index = Index + 1
   chkNoOffNo.tabIndex = Index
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
   Screen.MousePointer = vbDefault
   
   mSelected = False
   cmdChoose.Enabled = False
   chkNoOffNo.value = Unchecked
   
   cboDocType.Clear
   cboDocType.AddItem A4_DOC_TYPE_01_DESC
   cboDocType.AddItem A4_DOC_TYPE_02_DESC
   cboDocType.AddItem A4_DOC_TYPE_03_DESC
   cboDocType.listindex = -1
   
   cboStatus.Clear
   cboStatus.AddItem ("ทั้งหมด")
   cboStatus.AddItem ("สร้างเอกสาร")
   cboStatus.AddItem ("ยืนยันข้อมูลแล้ว")
   If mDoc_status = "C" Then
        cboStatus.listindex = 2
        cboStatus.Enabled = False
        chkNoOffNo.Enabled = False
   Else
        cboStatus.listindex = 0
        cboStatus.Enabled = True
        chkNoOffNo.Enabled = True
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitialData")
   Err.Raise gErrhandler.LastErrNo, "InitialData", gErrhandler.LastErrMsg
End Sub

Private Sub ClearData()
On Error GoTo ErrHandle
   
   Dim obj As control
   
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
            obj.Text = ""
            obj.tag = ""
      ElseIf TypeOf obj Is MaskEdBox Then
            obj.Text = ClearMskEd(obj)
            obj.tag = ""
      ElseIf TypeOf obj Is ComboBox Then
         If Not obj.name = "cboStatus" Then
            obj.listindex = -1
         Else
            If mDoc_status = "C" Then
                 obj.listindex = 2
            Else
                 obj.listindex = 0
            End If
         End If
      End If
   Next
   
   chkNoOffNo.value = Unchecked
   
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
   
   If grdData.row <= 0 Then
      GoTo BEFORE_EXIT
   End If
   
   mSelected = True
   mOrgID = mCArray(grdData.row, GCOL.C_ORG_ID)
   mDocNo = mCArray(grdData.row, GCOL.C_DOC_NO)
   mRegDocID = mCArray(grdData.row, GCOL.C_REG_DOC_ID)
   
   Unload Me
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ChooseClick")
   Err.Raise gErrhandler.LastErrNo, "ChooseClick", gErrhandler.LastErrMsg
End Sub

Private Function EncodeDocType(Index As Integer) As String
On Error GoTo ErrHandle
   
   Select Case Index
      Case 0
         EncodeDocType = A4_DOC_TYPE_01
      Case 1
         EncodeDocType = A4_DOC_TYPE_02
      Case 2
         EncodeDocType = A4_DOC_TYPE_03
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EncodeDocType")
   Err.Raise gErrhandler.LastErrNo, "EncodeDocType", gErrhandler.LastErrMsg
End Function

Private Function ValidateCondition() As Boolean
On Error GoTo ErrHandle
   
   Dim enErrType As Enum_ErrorType
   
   ValidateCondition = False
   
   If Not AccValidate_Date_FromTo_Ex(mskDate(CA_DOC_DATE_FROM), mskDate(CA_DOC_DATE_TO), "วันที่เอกสารลงทะเบียนคุม (จาก)", "วันที่เอกสารลงทะเบียนคุม (ถึง)", False, False, False, enErrType) Then
      mLock.UnlockUI
      Call CtrlSetFocusFromTo(mskDate(CA_DOC_DATE_FROM), mskDate(CA_DOC_DATE_TO), enErrType)
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date_FromTo_Ex(mskDate(CA_RECEIVE_DATE_FROM), mskDate(CA_RECEIVE_DATE_TO), "วันที่ตรวจรับ (จาก)", "วันที่ตรวจรับ (ถึง)", False, False, False, enErrType) Then
      mLock.UnlockUI
      Call CtrlSetFocusFromTo(mskDate(CA_RECEIVE_DATE_FROM), mskDate(CA_RECEIVE_DATE_TO), enErrType)
      GoTo BEFORE_EXIT
   End If
   
   ValidateCondition = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateCondition")
   Err.Raise gErrhandler.LastErrNo, "ValidateCondition", gErrhandler.LastErrMsg
End Function

Private Function SearchRegDoc() As Boolean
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
   
   Dim strServiceOption As String
   Dim strOrgID As String
   Dim strDocNo As String
   Dim strDocDateFrom As String
   Dim strDocDateTo As String
   Dim strReceiveDateFrom As String
   Dim strReceiveDateTo As String
   Dim strNotLikeFlag As String
   Dim strDocType As String
   Dim strDocStatus As String
   Dim strNoOffFlag As String

   SearchRegDoc = False
   
   strServiceName = "A4_SrhRegDoc"
   
   mCArray.Clear
   mCGridEX.Rebind

   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   strServiceOption = SVO_OFF_EQ
   strOrgID = gUser.ORG_ID
   strDocNo = txtDocNo.Text
   strDocDateFrom = DateDMY2YMD(mskDate(CA_DOC_DATE_FROM).Text)
   strDocDateTo = DateDMY2YMD(mskDate(CA_DOC_DATE_TO).Text)
   strReceiveDateFrom = DateDMY2YMD(mskDate(CA_RECEIVE_DATE_FROM).Text)
   strReceiveDateTo = DateDMY2YMD(mskDate(CA_RECEIVE_DATE_TO).Text)
   strNotLikeFlag = "N"
   strDocType = EncodeDocType(cboDocType.listindex)
   If chkNoOffNo.value = checked Then
        strNoOffFlag = "Y"
   Else
        strNoOffFlag = "N"
   End If
   
   strDocStatus = ""
   Select Case cboStatus.listindex
    Case 1: strDocStatus = "O"
    Case 2: strDocStatus = "C"
   End Select

   If Not SASDAddVar(gSaSc, lngSin, "SERVICE_OPTION", strServiceOption) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "DOC_NO", strDocNo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "DOC_DATE_FROM", strDocDateFrom) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "DOC_DATE_TO", strDocDateTo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "RECEIVE_DATE_FROM", strReceiveDateFrom) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "RECEIVE_DATE_TO", strReceiveDateTo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "NOT_LIKE_FLAG", strNotLikeFlag) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "DOC_TYPE", strDocType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "DOC_STATUS", strDocStatus) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "UNDEFINE_FLAG", strNoOffFlag) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, lngSout, lngRetCode, strRetMsg, True) Then GoTo BEFORE_EXIT
   
   lngRowCount = val(SASDGetValue(gSaSc, lngSout, "ROW_COUNT"))
   lngColCount = val(SASDGetValue(gSaSc, lngSout, "COL_COUNT"))
   
   ReDim strData(GCOL.C_COUNT) As String
   Set cls = New clsPipeData
   
   With cls
      If Not .init(gSaSc, ColumnPipe, lngRowCount, GCOL.C_COUNT, lngSout) Then
         GoTo BEFORE_EXIT
      End If
            
      Call .SetValue(GCOL.C_REG_DOC_ID, "REG_DOC_ID")
      Call .SetValue(GCOL.C_ORG_ID, "ORG_ID")
      Call .SetValue(GCOL.C_DOC_NO, "DOC_NO")
      Call .SetValue(GCOL.C_DOC_DATE, "DOC_DATE")
      Call .SetValue(GCOL.C_RECEIVE_DATE, "RECEIVE_DATE")
      Call .SetValue(GCOL.C_QUANTITY, "QUANTITY")
      Call .SetValue(GCOL.C_PRICE, "PRICE")
      Call .SetValue(GCOL.C_REMARK, "REMARK")
      Call .SetValue(GCOL.C_DOC_STATUS, "DOC_STATUS")
      strDocStatus = ""
      For i = 1 To lngRowCount
         strData(GCOL.C_REG_DOC_ID) = .GetValue(GCOL.C_REG_DOC_ID)
         strData(GCOL.C_ORG_ID) = .GetValue(GCOL.C_ORG_ID)
         strData(GCOL.C_DOC_NO) = .GetValue(GCOL.C_DOC_NO)
         strData(GCOL.C_DOC_DATE) = ThaiDate(.GetValue(GCOL.C_DOC_DATE))
         strData(GCOL.C_RECEIVE_DATE) = ThaiDate(.GetValue(GCOL.C_RECEIVE_DATE))
         strData(GCOL.C_QUANTITY) = Format_Number(.GetValue(GCOL.C_QUANTITY), 0)
         strData(GCOL.C_PRICE) = Format_Number(.GetValue(GCOL.C_PRICE))
         strData(GCOL.C_REMARK) = .GetValue(GCOL.C_REMARK)
         strDocStatus = .GetValue(GCOL.C_DOC_STATUS)
         strData(GCOL.C_DOC_STATUS) = IIf(strDocStatus = "O", "สร้างเอกสาร", "ยืนยันข้อมูลแล้ว")
         
         If Not mCArray.Add(strData) Then
            GoTo BEFORE_EXIT
         End If
      Next i
   End With
   
   mCGridEX.Rebind
   
   SearchRegDoc = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "SearchRegDoc")
   Err.Raise gErrhandler.LastErrNo, "SearchRegDoc", gErrhandler.LastErrMsg
End Function
