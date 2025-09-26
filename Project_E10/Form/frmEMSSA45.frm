VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSSA45 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ค้นหาเอกสาร พ.1-01"
   ClientHeight    =   6885
   ClientLeft      =   2985
   ClientTop       =   2220
   ClientWidth     =   8790
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6885
   ScaleWidth      =   8790
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame fraCondition 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   2625
      Left            =   90
      TabIndex        =   5
      Top             =   30
      Width           =   8630
      Begin VB.ComboBox cboDocStatus 
         Height          =   315
         Left            =   4620
         Style           =   2  'Dropdown List
         TabIndex        =   22
         Top             =   2190
         Width           =   1800
      End
      Begin VB.ComboBox cboReqStatus 
         Height          =   315
         Left            =   2025
         Style           =   2  'Dropdown List
         TabIndex        =   20
         Top             =   2190
         Width           =   1800
      End
      Begin VB.ComboBox cboReqType 
         Height          =   315
         Left            =   2040
         Style           =   2  'Dropdown List
         TabIndex        =   19
         Top             =   1830
         Width           =   2300
      End
      Begin VB.CommandButton cmdDate 
         Height          =   315
         Index           =   1
         Left            =   5655
         Style           =   1  'Graphical
         TabIndex        =   13
         TabStop         =   0   'False
         Top             =   1080
         Width           =   375
      End
      Begin VB.CommandButton cmdDate 
         Height          =   315
         Index           =   0
         Left            =   3070
         Style           =   1  'Graphical
         TabIndex        =   12
         TabStop         =   0   'False
         Top             =   1080
         Width           =   375
      End
      Begin VB.CommandButton cmdClear 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   315
         Left            =   7140
         TabIndex        =   1
         Top             =   645
         Width           =   1300
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   315
         Left            =   7140
         TabIndex        =   0
         Top             =   270
         Width           =   1300
      End
      Begin EMS.SmartTextBox txtF101No 
         Height          =   315
         Left            =   2040
         TabIndex        =   7
         Top             =   330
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
         Left            =   2040
         TabIndex        =   9
         Top             =   1080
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
         Left            =   4620
         TabIndex        =   10
         Top             =   1080
         Width           =   1005
         _ExtentX        =   1773
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtSubject 
         Height          =   315
         Left            =   2040
         TabIndex        =   14
         Top             =   705
         Width           =   3990
         _ExtentX        =   7038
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
      Begin EMS.SmartTextBox txtF102No 
         Height          =   315
         Left            =   2040
         TabIndex        =   15
         Top             =   1455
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
         BackStyle       =   0  'Transparent
         Caption         =   "สถานะ"
         Height          =   195
         Left            =   4065
         TabIndex        =   23
         Top             =   2190
         Width           =   465
      End
      Begin VB.Label lblReqStatus 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ขั้นตอนเอกสาร"
         Height          =   195
         Left            =   885
         TabIndex        =   21
         Top             =   2190
         Width           =   1050
      End
      Begin VB.Label lblReqType 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ประเภทการขอซื้อ/จ้าง"
         Height          =   195
         Left            =   420
         TabIndex        =   18
         Top             =   1830
         Width           =   1515
      End
      Begin VB.Label lblSubject 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000009&
         BackStyle       =   0  'Transparent
         Caption         =   "เรื่องขออนุมัติซื้อ/จ้าง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   510
         TabIndex        =   17
         Top             =   705
         Width           =   1440
      End
      Begin VB.Label lblF102No 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000009&
         BackStyle       =   0  'Transparent
         Caption         =   "ใบขอเบิกเลขที่"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   930
         TabIndex        =   16
         Top             =   1455
         Width           =   1020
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
         Left            =   4350
         TabIndex        =   11
         Top             =   1080
         Width           =   180
      End
      Begin VB.Label lblF101No 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000009&
         BackStyle       =   0  'Transparent
         Caption         =   "ใบขอซื้อ/ขอจ้างเลขที่"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   525
         TabIndex        =   8
         Top             =   330
         Width           =   1425
      End
      Begin VB.Label lblDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000009&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่ใบขอซื้อ/ขอจ้าง"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   0
         Left            =   570
         TabIndex        =   6
         Top             =   1080
         Width           =   1380
      End
   End
   Begin VB.CommandButton cmdChoose 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   75
      TabIndex        =   3
      Top             =   6465
      Width           =   1300
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   7400
      TabIndex        =   4
      Top             =   6465
      Width           =   1300
   End
   Begin GridEX20.GridEX grdData 
      Height          =   3660
      Left            =   75
      TabIndex        =   2
      Top             =   2745
      Width           =   8625
      _ExtentX        =   15214
      _ExtentY        =   6456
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
      FormatStyle(1)  =   "frmEMSSA45.frx":0000
      FormatStyle(2)  =   "frmEMSSA45.frx":015C
      FormatStyle(3)  =   "frmEMSSA45.frx":020C
      FormatStyle(4)  =   "frmEMSSA45.frx":02C0
      FormatStyle(5)  =   "frmEMSSA45.frx":0398
      FormatStyle(6)  =   "frmEMSSA45.frx":0450
      FormatStyle(7)  =   "frmEMSSA45.frx":0530
      ImageCount      =   0
      PrinterProperties=   "frmEMSSA45.frx":0550
   End
End
Attribute VB_Name = "frmEMSSA45"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSSA45"
Private Const SCREEN_ID = "EMSSA45"
Private Const TITLE_NAME = "ค้นหาเอกสาร พ.1-01"

Private Enum GCOL
   C_F101_NO
   C_F101_DATE
   C_REQ_TYPE
   C_SUBJECT
   C_VAT_TYPE
   C_EXPECT_PRICE
   C_F101_ID
   C_ORG_ID
   C_COUNT
End Enum

Private Const CA_F101_DATE_FROM As Integer = 0
Private Const CA_F101_DATE_TO As Integer = 1

Private Const CBO_REQ_TYPE_REC_PAY As Integer = 0
Private Const CBO_REQ_TYPE_STOCK As Integer = 1
Private Const CBO_REQ_TYPE_ALL As Integer = 2

Private Const CBO_REQ_STATUS_OPEN As Integer = 0
Private Const CBO_REQ_STATUS_REQUEST As Integer = 1
Private Const CBO_REQ_STATUS_REQUEST_RESERVE As Integer = 2
Private Const CBO_REQ_STATUS_RESERVED As Integer = 3
Private Const CBO_REQ_STATUS_APPROVE As Integer = 4
Private Const CBO_REQ_STATUS_CLOSE As Integer = 5
Private Const CBO_REQ_STATUS_REQUEST_SPEND As Integer = 6
Private Const CBO_REQ_STATUS_SPENT As Integer = 7
Private Const CBO_REQ_STATUS_ALL As Integer = 8

Private Const CBO_DOC_STATUS_NO As Integer = 0
Private Const CBO_DOC_STATUS_YES As Integer = 1
Private Const CBO_DOC_STATUS_ALL As Integer = 2

Private mCArray As CgrdArray
Private mCGridEx As CGridEX

Private mSelected As Boolean
Private mF101ID As String
Private mF101No As String
Private mFlagForF128 As Boolean
Private mFlagForF122 As Boolean
Private mProcureMethod As String


'###############################################
'##                                              Property                                                    ##
'###############################################

Public Property Let P_FLAG_FOR_F128(value As Boolean)
   mFlagForF128 = value
End Property

Public Property Let P_FLAG_FOR_F122(value As Boolean)
   mFlagForF122 = value
End Property

Public Property Get P_SELECTED() As Boolean
   P_SELECTED = mSelected
End Property

Public Property Get P_F101_ID() As String
   P_F101_ID = mF101ID
End Property

Public Property Get P_F101_NO() As String
   P_F101_NO = mF101No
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
  
   If Not ListF101 Then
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

Private Sub cboReqStatus_Click()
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
   Call gErrhandler.LogError(MODULE_NAME, "cboReqStatus_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboReqType_Click()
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
   Call gErrhandler.LogError(MODULE_NAME, "cboReqType_Click")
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

Private Sub txtF101No_Change()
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
   Call gErrhandler.LogError(MODULE_NAME, "txtF101No_Change")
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

Private Sub txtSubject_Change()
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
   Call gErrhandler.LogError(MODULE_NAME, "txtSubject_Change")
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
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ใบขอซื้อ/ขอจ้าง", 20, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ใบขอซื้อ/ขอจ้าง", 18, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทการขอซื้อ/ขอจ้าง", 25, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เรื่องขออนุมัติซื้อ/จ้าง", 25, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภท Vat", 30, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วงเงิน", 17, jgexAlignRight)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "F101_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ORG_ID", 0, jgexAlignCenter, , , False)
   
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
   
   txtF101No.MaxLength = 20
   txtSubject.MaxLength = 50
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
   txtF101No.tabIndex = Index
   Index = Index + 1
   txtSubject.tabIndex = Index
   Index = Index + 1
   mskDate(CA_F101_DATE_FROM).tabIndex = Index
   Index = Index + 1
   cmdDate(CA_F101_DATE_FROM).tabIndex = Index
   Index = Index + 1
   mskDate(CA_F101_DATE_TO).tabIndex = Index
   Index = Index + 1
   cmdDate(CA_F101_DATE_TO).tabIndex = Index
   Index = Index + 1
   txtF102No.tabIndex = Index
   Index = Index + 1
   cboReqType.tabIndex = Index
   Index = Index + 1
   cboReqStatus.tabIndex = Index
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
'   Screen.MousePointer = vbDefault
   
   mSelected = False
   cmdChoose.Enabled = False
   
   cboReqType.Clear
   cboReqType.AddItem F101_REQ_TYPE_REC_PAY_DESC
   cboReqType.AddItem F101_REQ_TYPE_STOCK_DESC
   cboReqType.AddItem ALL_DESC
   cboReqType.listindex = CBO_REQ_TYPE_ALL
   
   cboReqStatus.Clear
   cboReqStatus.AddItem REQ_STATUS_OPEN_DESC
   cboReqStatus.AddItem REQ_STATUS_REQUEST_DESC
   cboReqStatus.AddItem REQ_STATUS_REQUEST_RESERVE_DESC
   cboReqStatus.AddItem REQ_STATUS_RESERVED_DESC
   cboReqStatus.AddItem REQ_STATUS_APPROVE_DESC
   cboReqStatus.AddItem REQ_STATUS_CLOSE_DESC
   cboReqStatus.AddItem REQ_STATUS_REQUEST_SPEND_DESC
   cboReqStatus.AddItem REQ_STATUS_SPENT_DESC
   cboReqStatus.AddItem ALL_DESC
   cboReqStatus.listindex = CBO_REQ_STATUS_ALL
   
   cboDocStatus.Clear
   cboDocStatus.AddItem E10_DOC_STATUS_NO_DESC
   cboDocStatus.AddItem E10_DOC_STATUS_YES_DESC
   cboDocStatus.AddItem ALL_DESC
   cboDocStatus.listindex = CBO_DOC_STATUS_ALL
   
   If mFlagForF128 Or mFlagForF122 Then
      cboReqStatus.listindex = CBO_REQ_STATUS_RESERVED
      cboReqStatus.Enabled = False
      cboDocStatus.listindex = CBO_DOC_STATUS_NO
      cboDocStatus.Enabled = False
   End If
   
   If mFlagForF128 Then
      mProcureMethod = PROCURE_METHOD_DEAL
   ElseIf mFlagForF122 Then
      mProcureMethod = PROCURE_METHOD_QUATATION
   End If
   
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
      If obj.Enabled Then
         If TypeOf obj Is SmartTextBox Then
            obj.Text = ""
            obj.tag = ""
         ElseIf TypeOf obj Is MaskEdBox Then
            obj.Text = ClearMskEd(obj)
            obj.tag = ""
         End If
      End If
   Next
   
   cboReqType.listindex = CBO_REQ_TYPE_ALL
   
   If Not (mFlagForF128 Or mFlagForF122) Then
      cboReqStatus.listindex = CBO_REQ_STATUS_ALL
      cboDocStatus.listindex = CBO_DOC_STATUS_ALL
   End If
   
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
   
   mF101ID = mCArray(grdData.row, GCOL.C_F101_ID)
   mF101No = mCArray(grdData.row, GCOL.C_F101_NO)
   mSelected = True
   
   Me.Hide
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ChooseClick")
   Err.Raise gErrhandler.LastErrNo, "ChooseClick", gErrhandler.LastErrMsg
End Sub

Private Function EncodeReqType(Index As Integer) As String
On Error GoTo ErrHandle
   
   Select Case Index
      Case CBO_REQ_TYPE_REC_PAY
         EncodeReqType = F101_REQ_TYPE_REC_PAY
      Case CBO_REQ_TYPE_STOCK
         EncodeReqType = F101_REQ_TYPE_STOCK
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EncodeReqType")
   Err.Raise gErrhandler.LastErrNo, "EncodeReqType", gErrhandler.LastErrMsg
End Function

Private Function EncodeReqStatus(Index As Integer) As String
On Error GoTo ErrHandle
   
   Select Case Index
      Case CBO_REQ_STATUS_OPEN
         EncodeReqStatus = REQ_STATUS_OPEN
      Case CBO_REQ_STATUS_REQUEST
         EncodeReqStatus = REQ_STATUS_REQUEST
      Case CBO_REQ_STATUS_REQUEST_RESERVE
         EncodeReqStatus = REQ_STATUS_REQUEST_RESERVE
      Case CBO_REQ_STATUS_RESERVED
         EncodeReqStatus = REQ_STATUS_RESERVED
      Case CBO_REQ_STATUS_APPROVE
         EncodeReqStatus = REQ_STATUS_APPROVE
      Case CBO_REQ_STATUS_CLOSE
         EncodeReqStatus = REQ_STATUS_CLOSE
      Case CBO_REQ_STATUS_REQUEST_SPEND
         EncodeReqStatus = REQ_STATUS_REQUEST_SPEND
      Case CBO_REQ_STATUS_SPENT
         EncodeReqStatus = REQ_STATUS_SPENT
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EncodeReqStatus")
   Err.Raise gErrhandler.LastErrNo, "EncodeReqStatus", gErrhandler.LastErrMsg
End Function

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

Private Function DecodeReqType(value As String) As String
On Error GoTo ErrHandle
   
   Select Case value
      Case F101_REQ_TYPE_REC_PAY
         DecodeReqType = F101_REQ_TYPE_REC_PAY_DESC
      Case F101_REQ_TYPE_STOCK
         DecodeReqType = F101_REQ_TYPE_STOCK_DESC
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DecodeReqType")
   Err.Raise gErrhandler.LastErrNo, "DecodeReqType", gErrhandler.LastErrMsg
End Function

Private Function DecodeVatType(value As String) As String
On Error GoTo ErrHandle
   
   Select Case value
      Case VAT_TYPE_INCLUDE_VAT
         DecodeVatType = VAT_TYPE_INCLUDE_VAT_DESC
      Case VAT_TYPE_EXCLUDE_VAT
         DecodeVatType = VAT_TYPE_EXCLUDE_VAT_DESC
      Case VAT_TYPE_NO_VAT
         DecodeVatType = VAT_TYPE_NO_VAT_DESC
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DecodeVatType")
   Err.Raise gErrhandler.LastErrNo, "DecodeVatType", gErrhandler.LastErrMsg
End Function

Private Function ValidateCondition() As Boolean
On Error GoTo ErrHandle
   
   Dim enErrType As Enum_ErrorType
   
   ValidateCondition = False
   
   If Len(txtF101No.Text) = 0 _
   And Len(txtSubject.Text) = 0 _
   And mskDate(CA_F101_DATE_FROM).Text = gConstMskDate _
   And mskDate(CA_F101_DATE_TO).Text = gConstMskDate _
   And Len(txtF102No.Text) = 0 _
   And cboReqType.listindex = CBO_REQ_TYPE_ALL _
   And cboReqStatus.listindex = CBO_REQ_STATUS_ALL _
   And cboDocStatus.listindex = CBO_DOC_STATUS_ALL Then
      MsgBox GetMsg(Require_Condition), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtF101No.Enabled And txtF101No.Visible Then
         txtF101No.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtF101No.Text, lblF101No.Caption, 1, 20, False, False) Then
      mLock.UnlockUI
      If txtF101No.Enabled And txtF101No.Visible Then
         txtF101No.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtSubject.Text, lblSubject.Caption, 1, 50, False, False) Then
      mLock.UnlockUI
      If txtSubject.Enabled And txtSubject.Visible Then
         txtSubject.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date_FromTo_Ex(mskDate(CA_F101_DATE_FROM), mskDate(CA_F101_DATE_TO), "วันที่ใบขอซื้อ/ขอจ้าง (จาก)", "วันที่ใบขอซื้อ/ขอจ้าง (ถึง)", False, False, False, enErrType) Then
      mLock.UnlockUI
      Select Case enErrType
         Case ERR_TYPE_FROM
            If mskDate(CA_F101_DATE_FROM).Enabled And mskDate(CA_F101_DATE_FROM).Visible Then
               mskDate(CA_F101_DATE_FROM).SetFocus
            End If
         Case ERR_TYPE_TO
            If mskDate(CA_F101_DATE_TO).Enabled And mskDate(CA_F101_DATE_TO).Visible Then
               mskDate(CA_F101_DATE_TO).SetFocus
            End If
      End Select
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtF102No.Text, lblF102No.Caption, 1, 20, False, False) Then
      mLock.UnlockUI
      If txtF102No.Enabled And txtF102No.Visible Then
         txtF102No.SetFocus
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

Private Function ListF101() As Boolean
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
   Dim strF101No As String
   Dim strF101DateFrom As String
   Dim strF101DateTo As String
   Dim strSubject As String
   Dim strF102No As String
   Dim strReqType As String
   Dim strReqStatus As String
   Dim strDocStatus As String
   
   ListF101 = False
   
   strServiceName = "E10_LstF101"
   
   mCArray.Clear
   mCGridEx.Rebind

   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   strOrgID = gUser.ORG_ID
   strF101No = txtF101No.Text
   strF101DateFrom = DateDMY2YMD(mskDate(CA_F101_DATE_FROM).Text)
   strF101DateTo = DateDMY2YMD(mskDate(CA_F101_DATE_TO).Text)
   strSubject = txtSubject.Text
   strF102No = txtF102No.Text
   strReqType = EncodeReqType(cboReqType.listindex)
   strReqStatus = EncodeReqStatus(cboReqStatus.listindex)
   strDocStatus = EncodeDocStatus(cboDocStatus.listindex)
   
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", strOrgID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "F101_NO", strF101No) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "F101_DATE_FROM", strF101DateFrom) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "F101_DATE_TO", strF101DateTo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "SUBJECT", strSubject) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "F102_NO", strF102No) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "REQ_TYPE", strReqType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "REQ_STATUS", strReqStatus) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "DOC_STATUS", strDocStatus) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "PROCURE_METHOD", mProcureMethod) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "F122_FLAG", IIf(mFlagForF122, "Y", IIf(mFlagForF128, "R", "N"))) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, lngSout, lngRetCode, strRetMsg) Then GoTo BEFORE_EXIT
   
   lngRowCount = val(SASDGetValue(gSaSc, lngSout, "ROW_COUNT"))
   lngColCount = val(SASDGetValue(gSaSc, lngSout, "COL_COUNT"))
   
   ReDim strData(GCOL.C_COUNT) As String
   Set cls = New clsPipeData
   
   With cls
      If Not .init(gSaSc, ColumnPipe, lngRowCount, GCOL.C_COUNT, lngSout) Then
         GoTo BEFORE_EXIT
      End If
            
      Call .SetValue(GCOL.C_F101_ID, "F101_ID")
      Call .SetValue(GCOL.C_ORG_ID, "ORG_ID")
      Call .SetValue(GCOL.C_F101_NO, "F101_NO")
      Call .SetValue(GCOL.C_F101_DATE, "F101_DATE")
      Call .SetValue(GCOL.C_REQ_TYPE, "REQ_TYPE")
      Call .SetValue(GCOL.C_SUBJECT, "SUBJECT")
      Call .SetValue(GCOL.C_VAT_TYPE, "VAT_TYPE")
      Call .SetValue(GCOL.C_EXPECT_PRICE, "EXPECT_PRICE")
      
      For i = 1 To lngRowCount
         strData(GCOL.C_F101_ID) = .GetValue(GCOL.C_F101_ID)
         strData(GCOL.C_ORG_ID) = .GetValue(GCOL.C_ORG_ID)
         strData(GCOL.C_F101_NO) = .GetValue(GCOL.C_F101_NO)
         strData(GCOL.C_F101_DATE) = ThaiDate(.GetValue(GCOL.C_F101_DATE))
         strData(GCOL.C_REQ_TYPE) = DecodeReqType(.GetValue(GCOL.C_REQ_TYPE))
         strData(GCOL.C_SUBJECT) = .GetValue(GCOL.C_SUBJECT)
         strData(GCOL.C_VAT_TYPE) = DecodeVatType(.GetValue(GCOL.C_VAT_TYPE))
         strData(GCOL.C_EXPECT_PRICE) = Format_Number(.GetValue(GCOL.C_EXPECT_PRICE))
         
         If Not mCArray.Add(strData) Then
            GoTo BEFORE_EXIT
         End If
      Next i
   End With
   
   mCGridEx.Rebind
   
   ListF101 = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "ListF101")
   Err.Raise gErrhandler.LastErrNo, "ListF101", gErrhandler.LastErrMsg
End Function
