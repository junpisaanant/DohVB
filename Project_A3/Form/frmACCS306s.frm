VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS306s 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ข้อมูลเช็ค"
   ClientHeight    =   7035
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   11115
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7035
   ScaleWidth      =   11115
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   9755
      TabIndex        =   21
      Top             =   6600
      Width           =   1300
   End
   Begin VB.CommandButton cmdChoose 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   60
      TabIndex        =   20
      Top             =   6600
      Width           =   1300
   End
   Begin VB.Frame fraCondition 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   2055
      Left            =   60
      TabIndex        =   0
      Top             =   0
      Width           =   11000
      Begin VB.ComboBox cboBookBank 
         Height          =   315
         ItemData        =   "frmACCS306s.frx":0000
         Left            =   1905
         List            =   "frmACCS306s.frx":000D
         Style           =   2  'Dropdown List
         TabIndex        =   23
         Top             =   690
         Width           =   6150
      End
      Begin VB.CommandButton cmdClear 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   315
         Left            =   9330
         TabIndex        =   5
         Top             =   690
         Width           =   1500
      End
      Begin VB.CommandButton cmdDate 
         Height          =   315
         Index           =   0
         Left            =   3030
         Style           =   1  'Graphical
         TabIndex        =   4
         TabStop         =   0   'False
         Top             =   1080
         Width           =   375
      End
      Begin VB.CommandButton cmdDate 
         Height          =   315
         Index           =   1
         Left            =   5010
         Style           =   1  'Graphical
         TabIndex        =   3
         TabStop         =   0   'False
         Top             =   1080
         Width           =   375
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   315
         Left            =   9330
         TabIndex        =   2
         Top             =   315
         Width           =   1500
      End
      Begin VB.CommandButton cmdOrg 
         Caption         =   "..."
         Height          =   315
         Left            =   2595
         TabIndex        =   1
         TabStop         =   0   'False
         Top             =   315
         Width           =   375
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   315
         Index           =   0
         Left            =   1905
         TabIndex        =   6
         Top             =   1080
         Width           =   1100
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
         Left            =   3885
         TabIndex        =   7
         Top             =   1080
         Width           =   1100
         _ExtentX        =   1931
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtOrgName 
         Height          =   315
         Left            =   3000
         TabIndex        =   8
         TabStop         =   0   'False
         Top             =   315
         Width           =   5055
         _ExtentX        =   8916
         _ExtentY        =   556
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
      Begin MSMask.MaskEdBox mskOrgCode 
         Height          =   315
         Left            =   1905
         TabIndex        =   9
         Top             =   315
         Width           =   660
         _ExtentX        =   1164
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtChequeNo 
         Height          =   315
         Left            =   6480
         TabIndex        =   10
         Top             =   1080
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   16777215
         DisableForeColor=   0
         InputStyle      =   1
         MaxValue        =   9999999
         MaxLength       =   8
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
         Id              =   ""
         FixLength       =   -1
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
      Begin EMS.SmartTextBox txtPayee 
         Height          =   315
         Left            =   1905
         TabIndex        =   11
         Top             =   1470
         Width           =   3555
         _ExtentX        =   6271
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   16777215
         DisableForeColor=   0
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
      Begin EMS.SmartTextBox txtReqNo 
         Height          =   315
         Left            =   6480
         TabIndex        =   12
         Top             =   1470
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   16777215
         DisableForeColor=   0
         MaxLength       =   10
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
         Id              =   ""
         FixLength       =   -1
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
      Begin VB.Label lblReqNo 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "เลขที่ฏีกา"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   5760
         TabIndex        =   19
         Top             =   1500
         Width           =   645
      End
      Begin VB.Label lblChequeNo 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "เลขที่เช็ค"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   5760
         TabIndex        =   18
         Top             =   1080
         Width           =   645
      End
      Begin VB.Label lblDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่เช็ค"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   0
         Left            =   1245
         TabIndex        =   17
         Top             =   1080
         Width           =   600
      End
      Begin VB.Label lblDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   1
         Left            =   3645
         TabIndex        =   16
         Top             =   1080
         Width           =   180
      End
      Begin VB.Label lblBookBank 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "บัญชีธนาคาร"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   945
         TabIndex        =   15
         Top             =   690
         Width           =   900
      End
      Begin VB.Label lblOrg 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "หน่วยงาน"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   1155
         TabIndex        =   14
         Top             =   315
         Width           =   690
      End
      Begin VB.Label lblPayee 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "สั่งจ่าย"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   1410
         TabIndex        =   13
         Top             =   1470
         Width           =   435
      End
   End
   Begin GridEX20.GridEX grdData 
      Height          =   4455
      Left            =   60
      TabIndex        =   22
      Top             =   2100
      Width           =   10995
      _ExtentX        =   19394
      _ExtentY        =   7858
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
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmACCS306s.frx":00C8
      FormatStyle(2)  =   "frmACCS306s.frx":0224
      FormatStyle(3)  =   "frmACCS306s.frx":02D4
      FormatStyle(4)  =   "frmACCS306s.frx":0388
      FormatStyle(5)  =   "frmACCS306s.frx":0460
      FormatStyle(6)  =   "frmACCS306s.frx":0518
      ImageCount      =   0
      PrinterProperties=   "frmACCS306s.frx":05F8
   End
End
Attribute VB_Name = "frmACCS306s"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS306s"
Private Const SCREEN_ID = "ACCS306s"
Private Const TITLE_NAME = "ข้อมูลเช็ค"

Private Enum GCOL
   C_SEQUENCE
   C_CHEQUE_NO
   C_CHEQUE_DATE
   C_REQ_NO
   C_PAYEE
   C_CHEQUE_AMT
   C_STATUS_DESC
   C_CHEQUE_ID
   C_COUNT
End Enum

Private Const CA_CHEQUE_DATE_FROM = 0
Private Const CA_CHEQUE_DATE_TO = 1

Private mCArray As CgrdArray
Private mCGridEX As CGridEX

Private mcArrayBookBank As CgrdArray

Private mLockedOrg As Boolean
Private mSelected As Boolean
Private mChequeID As String
Private mChequeNo As String
Private mPayee As String
Private mChequeAmount As String

'###############################################
'##                                              Property                                                    ##
'###############################################

Public Property Let P_LOCKED_ORG(value As Boolean)
   mLockedOrg = value
End Property

Public Property Get P_SELECTED() As Boolean
   P_SELECTED = mSelected
End Property

Public Property Get P_CHEQUE_ID() As String
   P_CHEQUE_ID = mChequeID
End Property

Public Property Get P_CHEQUE_NO() As String
   P_CHEQUE_NO = mChequeNo
End Property

Public Property Get P_PAYEE() As String
   P_PAYEE = mPayee
End Property

Public Property Get P_CHEQUE_AMT() As String
   P_CHEQUE_AMT = mChequeAmount
End Property


'###############################################
'##                                          Form Event                                                  ##
'###############################################

Private Sub Form_Load()
On Error GoTo ErrHandle

   Set mLock = New clsLockUI
   Call mLock.Init(Me)

   Call InitForm_Style(Me, blnSetGrid:=True)
   Call InitialGrid
   Call SetControlProperty
   Call SetTabIndex
   Call InitialData

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   Err.Raise gErrhandler.LastErrNo, "Form_Load", gErrhandler.LastErrMsg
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
   
   If Not ListCheque Then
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
   
   Call ClearCondition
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

Private Sub cmdOrg_Click()
On Error GoTo ErrHandle
   
   Call OnCmdOrgClick(mskOrgCode, txtOrgName)
   
   Call LoadCboBookBank(cboBookBank, mcArrayBookBank, "", mskOrgCode.tag, , False)
   If cboBookBank.ListCount <> 0 Then
      cboBookBank.Enabled = True
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrg_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDate_Click(index As Integer)
On Error GoTo ErrHandle
   
   Call ClickCalendar(mskDate(index))
   
   mLock.UnlockUI
   If mskDate(index).Enabled Then
      mskDate(index).SetFocus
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

Private Sub cboBookBank_Click()
On Error GoTo ErrHandle
   
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboBookBank_Change")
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

Private Sub mskDate_Change(index As Integer)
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

Private Sub mskDate_GotFocus(index As Integer)
On Error GoTo ErrHandle
   
   Call SetHighLightMaskEdBox(mskDate(index))
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode_Change()
On Error GoTo ErrHandle
   
   txtOrgName.Text = ""
   mskOrgCode.tag = ""
   
   cboBookBank.Clear
   cboBookBank.Enabled = False
   
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightMaskEdBox(mskOrgCode)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Dim clsOrg As clsOrg
   
   If KeyAscii <> vbKeyReturn Then
      GoTo BEFORE_EXIT
   End If
   
   If Not GetOrg_Acc(clsOrg, mskOrgCode) Then
      mLock.UnlockUI
      If mskOrgCode.Enabled Then
         mskOrgCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   mskOrgCode.Text = clsOrg.ORG_FULLCODE
   txtOrgName.Text = clsOrg.ORG_NAME
   mskOrgCode.tag = clsOrg.ORG_ID
   
   Call LoadCboBookBank(cboBookBank, mcArrayBookBank, "", mskOrgCode.tag, , False)
   If cboBookBank.ListCount <> 0 Then
      cboBookBank.Enabled = True
   End If
   
BEFORE_EXIT:
   Set clsOrg = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtChequeNo_Change()
On Error GoTo ErrHandle
   
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtChequeNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtChequeNo_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtChequeNo)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtChequeNo_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPayee_Change()
On Error GoTo ErrHandle
   
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPayee_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPayee_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtPayee)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPayee_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtReqNo_Change()
On Error GoTo ErrHandle
   
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtReqNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtReqNo_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtReqNo)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtReqNo_GotFocus")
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

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับ", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่เช็ค", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่เช็ค", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ฎีกา", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สั่งจ่าย", 6, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงิน", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 3, jgexAlignCenter)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "CHEQUE_ID", 0, jgexAlignCenter, , , False)

   m_TotalWidth = 22

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   Call mCArray.Init(GCOL.C_COUNT)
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

   Dim i As Integer
   
   Call ResetControlProperty(Me)
   
   For i = 0 To cmdDate.count - 1
      cmdDate(i).Picture = LoadResPicture("CALENDAR", 0)
   Next i
   
   txtChequeNo.InputStyle = eNumberOnly
   
   txtChequeNo.alignment = vbLeftJustify
   
   txtChequeNo.maxLength = 8
   txtPayee.maxLength = 100
   txtReqNo.maxLength = 10

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetControlProperty")
   Err.Raise gErrhandler.LastErrNo, "SetControlProperty", gErrhandler.LastErrMsg
End Sub

Private Sub SetTabIndex()
On Error GoTo ErrHandle
   
   Dim index As Integer
   
   index = 0
   mskOrgCode.tabIndex = index
   index = index + 1
   cmdOrg.tabIndex = index
   index = index + 1
   cboBookBank.tabIndex = index
   index = index + 1
   mskDate(CA_CHEQUE_DATE_FROM).tabIndex = index
   index = index + 1
   cmdDate(CA_CHEQUE_DATE_FROM).tabIndex = index
   index = index + 1
   mskDate(CA_CHEQUE_DATE_TO).tabIndex = index
   index = index + 1
   cmdDate(CA_CHEQUE_DATE_TO).tabIndex = index
   index = index + 1
   txtChequeNo.tabIndex = index
   index = index + 1
   txtPayee.tabIndex = index
   index = index + 1
   txtReqNo.tabIndex = index
   index = index + 1
   cmdSearch.tabIndex = index
   index = index + 1
   cmdClear.tabIndex = index
   index = index + 1
   grdData.tabIndex = index
   index = index + 1
   cmdChoose.tabIndex = index
   index = index + 1
   cmdExit.tabIndex = index
   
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
   
   mskOrgCode.Text = Format_Org(gUser.ORG_FULLCODE)
   txtOrgName.Text = gUser.ORG_NAME
   mskOrgCode.tag = gUser.ORG_ID
   
   If gUser.ORG_CENTER = gOrgCenter.Org_Center_Y_Code Then
      If mLockedOrg Then
         mskOrgCode.Enabled = False
         cmdOrg.Enabled = False
      Else
         mskOrgCode.Enabled = True
         cmdOrg.Enabled = True
      End If
   Else
      mskOrgCode.Enabled = False
      cmdOrg.Enabled = False
   End If
   
   Call LoadCboBookBank(cboBookBank, mcArrayBookBank, "", mskOrgCode.tag)
   cmdChoose.Enabled = False
   cboBookBank.Enabled = True
   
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
         If obj.name = txtOrgName.name And mskOrgCode.Enabled = False Then
            ' Do Nothing
         Else
            obj.Text = ""
            obj.tag = ""
         End If
      ElseIf TypeOf obj Is MaskEdBox Then
         If obj.name = mskOrgCode.name And mskOrgCode.Enabled = False Then
            ' Do Nothing
         Else
            obj.Text = ClearMskEd(obj)
            obj.tag = ""
         End If
      ElseIf TypeOf obj Is ComboBox Then
         obj.listindex = -1
      End If
   Next
   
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
   mChequeID = mCArray(grdData.Row, GCOL.C_CHEQUE_ID)
   mChequeNo = mCArray(grdData.Row, GCOL.C_CHEQUE_NO)
   mPayee = mCArray(grdData.Row, GCOL.C_PAYEE)
   mChequeAmount = Format_Number(mCArray(grdData.Row, GCOL.C_CHEQUE_AMT))
   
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
   
   If mskOrgCode.Text = gConstOrgFormat _
   And cboBookBank.listindex <= 0 _
   And mskDate(CA_CHEQUE_DATE_FROM).Text = gConstMskDate _
   And mskDate(CA_CHEQUE_DATE_TO).Text = gConstMskDate _
   And Len(txtChequeNo.Text) = 0 _
   And Len(txtPayee.Text) = 0 _
   And Len(txtReqNo.Text) = 0 Then
      MsgBox GetMsg(Require_Condition), vbExclamation, MSG_TITLE_EXCLAMATION
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Org_Ex(mskOrgCode, txtOrgName, lblOrg.Caption, True) Then
      mLock.UnlockUI
      If mskOrgCode.Enabled Then
         mskOrgCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If cboBookBank.ListCount = 0 Then
      Call LoadCboBookBank(cboBookBank, mcArrayBookBank, "", mskOrgCode.tag, , False)
      If cboBookBank.ListCount <> 0 Then
         cboBookBank.Enabled = True
      End If
   End If
   
   If Not AccValidate_Date_FromTo_Ex(mskDate(CA_CHEQUE_DATE_FROM), mskDate(CA_CHEQUE_DATE_TO), "วันที่เช็ค (จาก)", "วันที่เช็ค (ถึง)", False, False, False, enErrType) Then
      mLock.UnlockUI
      Select Case enErrType
         Case ERR_TYPE_FROM
            If mskDate(CA_CHEQUE_DATE_FROM).Enabled Then
               mskDate(CA_CHEQUE_DATE_FROM).SetFocus
            End If
         Case ERR_TYPE_TO
            If mskDate(CA_CHEQUE_DATE_TO).Enabled Then
               mskDate(CA_CHEQUE_DATE_TO).SetFocus
            End If
      End Select
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtChequeNo.Text, lblChequeNo.Caption, 7, 8, False, True) Then
      If txtChequeNo.Enabled Then
         txtChequeNo.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtReqNo.Text, lblReqNo.Caption, 10, 10, False, True) Then
      If txtReqNo.Enabled Then
         txtReqNo.SetFocus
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

Private Function ListCheque() As Boolean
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

   ListCheque = False
   
   strServiceName = "A3_LstCheque"
   
   mCArray.Clear
   mCGridEX.Rebind

   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", mskOrgCode.tag) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "BOOK_BANK_ID", mcArrayBookBank(cboBookBank.listindex + 1, COL_BOOK_BANK.BOOK_BANK_ID)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "FROM_CQ_DATE", DateDMY2YMD(mskDate(CA_CHEQUE_DATE_FROM).Text)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "TO_CQ_DATE", DateDMY2YMD(mskDate(CA_CHEQUE_DATE_TO).Text)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "FROM_CQ_NO", txtChequeNo.Text) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "PAYEE", txtPayee.Text) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "REQ_NO", txtReqNo.Text) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "STAGE", CHEQUE_STAGE_ALL) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "STATUS", CHEQUE_STATUS_A) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "ORDER_BY", CHEQUE_ORDER_BY_1) Then
      GoTo BEFORE_EXIT
   End If
   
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
      If Not .Init(gSaSc, columnpipe, lngRowCount, GCOL.C_COUNT, lngSout) Then
         GoTo BEFORE_EXIT
      End If
      
      Call .SetValue(GCOL.C_CHEQUE_ID, "CHEQUE_ID")
      Call .SetValue(GCOL.C_CHEQUE_NO, "CHEQUE_NO")
      Call .SetValue(GCOL.C_CHEQUE_DATE, "CHEQUE_DATE")
      Call .SetValue(GCOL.C_REQ_NO, "REQ_NO")
      Call .SetValue(GCOL.C_PAYEE, "PAYEE")
      Call .SetValue(GCOL.C_CHEQUE_AMT, "CHEQUE_AMT")
      Call .SetValue(GCOL.C_STATUS_DESC, "STATUS_DESC")
   
      For i = 1 To lngRowCount
         strData(GCOL.C_SEQUENCE) = i
         strData(GCOL.C_CHEQUE_ID) = .GetValue(GCOL.C_CHEQUE_ID)
         strData(GCOL.C_CHEQUE_NO) = .GetValue(GCOL.C_CHEQUE_NO)
         strData(GCOL.C_CHEQUE_DATE) = ThaiDate(.GetValue(GCOL.C_CHEQUE_DATE))
         strData(GCOL.C_REQ_NO) = .GetValue(GCOL.C_REQ_NO)
         strData(GCOL.C_PAYEE) = .GetValue(GCOL.C_PAYEE)
         strData(GCOL.C_CHEQUE_AMT) = Format_Number(.GetValue(GCOL.C_CHEQUE_AMT))
         strData(GCOL.C_STATUS_DESC) = .GetValue(GCOL.C_STATUS_DESC)
         
         If Not mCArray.Add(strData) Then
            GoTo BEFORE_EXIT
         End If
      Next i
   End With
   
   mCGridEX.Rebind
   
   ListCheque = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "ListCheque")
   Err.Raise gErrhandler.LastErrNo, "ListCheque", gErrhandler.LastErrMsg
End Function
