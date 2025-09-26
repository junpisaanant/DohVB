VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS406s 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ค้นหาเอกสารตัดทะเบียนคุมสินทรัพย์ กลุ่มเครื่องใช้สำนักงาน [ACCS406s]"
   ClientHeight    =   6825
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   10470
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6825
   ScaleWidth      =   10470
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   1245
      Left            =   60
      TabIndex        =   2
      Top             =   0
      Width           =   10275
      Begin VB.ComboBox cboDocStatus 
         Height          =   315
         Left            =   1320
         Style           =   2  'Dropdown List
         TabIndex        =   20
         Top             =   720
         Width           =   2650
      End
      Begin VB.CommandButton cmdDatePeriod 
         Height          =   315
         Index           =   102
         Left            =   8280
         Style           =   1  'Graphical
         TabIndex        =   8
         TabStop         =   0   'False
         Top             =   375
         Width           =   375
      End
      Begin VB.CommandButton cmdDatePeriod 
         Height          =   315
         Index           =   104
         Left            =   8280
         Style           =   1  'Graphical
         TabIndex        =   7
         TabStop         =   0   'False
         Top             =   720
         Width           =   375
      End
      Begin VB.CommandButton cmdDatePeriod 
         Height          =   315
         Index           =   103
         Left            =   6400
         Style           =   1  'Graphical
         TabIndex        =   6
         TabStop         =   0   'False
         Top             =   720
         Width           =   375
      End
      Begin VB.CommandButton cmdDatePeriod 
         Height          =   315
         Index           =   101
         Left            =   6400
         Style           =   1  'Graphical
         TabIndex        =   5
         TabStop         =   0   'False
         Top             =   375
         Width           =   375
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   375
         Left            =   8900
         TabIndex        =   4
         Top             =   315
         Width           =   1230
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   375
         Left            =   8900
         TabIndex        =   3
         Top             =   720
         Width           =   1230
      End
      Begin EMS.SmartTextBox txtDoc_id 
         Height          =   315
         Left            =   1320
         TabIndex        =   9
         Top             =   375
         Width           =   2650
         _ExtentX        =   4683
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
         Index           =   101
         Left            =   5230
         TabIndex        =   10
         Top             =   375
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
         Index           =   103
         Left            =   5230
         TabIndex        =   11
         Top             =   720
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
         Index           =   102
         Left            =   7110
         TabIndex        =   12
         Top             =   375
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
         Index           =   104
         Left            =   7110
         TabIndex        =   13
         Top             =   720
         Width           =   1140
         _ExtentX        =   2011
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "สถานะ"
         Height          =   195
         Left            =   745
         TabIndex        =   21
         Top             =   780
         Width           =   465
      End
      Begin VB.Label Label113 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   1
         Left            =   6870
         TabIndex        =   18
         Top             =   435
         Width           =   180
      End
      Begin VB.Label Label112 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   1
         Left            =   6870
         TabIndex        =   17
         Top             =   780
         Width           =   180
      End
      Begin VB.Label Label106 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่จำหน่าย"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   1
         Left            =   4240
         TabIndex        =   16
         Top             =   780
         Width           =   885
      End
      Begin VB.Label Label104 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่ พ.1-26"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   1
         Left            =   4300
         TabIndex        =   15
         Top             =   435
         Width           =   825
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "เลขที่ พ.1-26"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   340
         TabIndex        =   14
         Top             =   435
         Width           =   870
      End
   End
   Begin VB.CommandButton cmdEnd 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   9105
      TabIndex        =   1
      Top             =   6375
      Width           =   1230
   End
   Begin VB.CommandButton cmdChoose 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   60
      TabIndex        =   0
      Top             =   6375
      Width           =   1230
   End
   Begin GridEX20.GridEX grdData 
      Height          =   5025
      Left            =   60
      TabIndex        =   19
      Top             =   1290
      Width           =   10275
      _ExtentX        =   18124
      _ExtentY        =   8864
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
      FormatStyle(1)  =   "frmACCS406s.frx":0000
      FormatStyle(2)  =   "frmACCS406s.frx":015C
      FormatStyle(3)  =   "frmACCS406s.frx":020C
      FormatStyle(4)  =   "frmACCS406s.frx":02C0
      FormatStyle(5)  =   "frmACCS406s.frx":0398
      FormatStyle(6)  =   "frmACCS406s.frx":0450
      FormatStyle(7)  =   "frmACCS406s.frx":0530
      ImageCount      =   0
      PrinterProperties=   "frmACCS406s.frx":0550
   End
End
Attribute VB_Name = "frmACCS406s"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS406s"
Private Const SCREEN_ID = "ACCS406s"
Private Const TITLE_NAME = "ค้นหาเอกสารตัดทะเบียนคุมสินทรัพย์ กลุ่มเครื่องใช้สำนักงาน"

Private Enum GCOL
   doc_no
   DOC_DATE
   DISPOSAL_DATE
   DOC_STATUS
   Remark
   CUT_ASSET_DOC_ID
   C_COUNT
End Enum

Private Const CA_CHEQUE_DATE_FROM = 0
Private Const CA_CHEQUE_DATE_TO = 1

Private mCArray As CgrdArray
Private mCGridEX As CGridEX

Private mcArrayBookBank As CgrdArray

Private mLockedOrg As Boolean
Private mSelected As Boolean
Private mDocNo As String
Private mDocID As String
Private mDoc_date As String
Private mDisposal_date As String
Private mRemark As String


'###############################################
'##                                              Property                                                    ##
'###############################################

Public Property Let P_LOCKED_ORG(value As Boolean)
   mLockedOrg = value
End Property

Public Property Get P_SELECTED() As Boolean
   P_SELECTED = mSelected
End Property

Public Property Get P_DOC_NO() As String
   P_DOC_NO = mDocNo
End Property

Public Property Get P_DOC_ID() As String
   P_DOC_ID = mDocID
End Property

Public Property Get P_DOC_DATE() As String
   P_DOC_DATE = mDoc_date
End Property

Public Property Get P_DISPOSAL_DATE() As String
   P_DISPOSAL_DATE = mDisposal_date
End Property

Public Property Get P_REMARK() As String
   P_REMARK = mRemark
End Property

Private Sub cboDocStatus_Click()
On Error GoTo ErrHandle
   
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboDocStatus_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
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

Private Sub cmdDatePeriod_Click(Index As Integer)
On Error GoTo ErrHandle
   
   Call ClickCalendar(mskDate(Index))
   
   mLock.UnlockUI
   If mskDate(Index).Enabled Then
      mskDate(Index).SetFocus
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDatePeriod_Click")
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
   
   If Not ValidateCondition Then GoTo BEFORE_EXIT
   If Not ListAssetDoc Then GoTo BEFORE_EXIT
   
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


Private Sub cmdDatePeriodPeriod_Click(Index As Integer)
On Error GoTo ErrHandle
   
   Call ClickCalendar(mskDate(Index))
   
   mLock.UnlockUI
   If mskDate(Index).Enabled Then
      mskDate(Index).SetFocus
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDatePeriodPeriod_Click")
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

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ พ. 1-26", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ พ. 1-26", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่จำหน่าย", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเหตุ", 7, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ID", 0, jgexAlignCenter, , , False)

   m_TotalWidth = 22

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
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
   

      cmdDatePeriod(101).Picture = LoadResPicture("CALENDAR", 0)
      cmdDatePeriod(102).Picture = LoadResPicture("CALENDAR", 0)
      cmdDatePeriod(103).Picture = LoadResPicture("CALENDAR", 0)
      cmdDatePeriod(104).Picture = LoadResPicture("CALENDAR", 0)


   txtDoc_id.maxLength = 20
   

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
   txtDoc_id.tabIndex = Index
   Index = Index + 1
   cboDocStatus.tabIndex = Index
   Index = Index + 1
   
   mskDate(101).tabIndex = Index
   Index = Index + 1
   cmdDatePeriod(101).tabIndex = Index
   Index = Index + 1
   
   mskDate(102).tabIndex = Index
   Index = Index + 1
   cmdDatePeriod(102).tabIndex = Index
   Index = Index + 1
   
   mskDate(103).tabIndex = Index
   Index = Index + 1
   cmdDatePeriod(103).tabIndex = Index
   Index = Index + 1
   
   mskDate(104).tabIndex = Index
   Index = Index + 1
   cmdDatePeriod(104).tabIndex = Index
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
   
   Me.Caption = TITLE_NAME & " [" & SCREEN_ID & "]"
   Screen.MousePointer = vbDefault
   
   mSelected = False
   
   cmdChoose.Enabled = False
   
   cboDocStatus.Clear
   cboDocStatus.AddItem ("ทั้งหมด")
   cboDocStatus.AddItem ("สร้างเอกสาร")
   cboDocStatus.AddItem ("ส่งชำระเงิน")
   cboDocStatus.AddItem ("ชำระเงินบางส่วน")
   cboDocStatus.AddItem ("ชำระเงินครบแล้ว")
   cboDocStatus.AddItem ("ยืนยันข้อมูลแล้ว")
   cboDocStatus.AddItem ("ยกเลิกผลการขายทอดตลาด")
   cboDocStatus.listindex = 0

   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitialData")
   Err.Raise gErrhandler.LastErrNo, "InitialData", gErrhandler.LastErrMsg
End Sub

Private Sub ClearCondition()
On Error GoTo ErrHandle
   
 txtDoc_id.Text = ""
 mskDate(101).Text = gConstMskDate
 mskDate(102).Text = gConstMskDate
 mskDate(103).Text = gConstMskDate
 mskDate(104).Text = gConstMskDate
 cboDocStatus.listindex = 0
   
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
   mDocNo = mCArray(grdData.row, GCOL.doc_no)
   mDocID = mCArray(grdData.row, GCOL.CUT_ASSET_DOC_ID)
   mDoc_date = mCArray(grdData.row, GCOL.DOC_DATE)
   mDisposal_date = mCArray(grdData.row, GCOL.DISPOSAL_DATE)
   mRemark = mCArray(grdData.row, GCOL.Remark)
   
   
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
   
    If mskDate(102).Text = gConstMskDate Then mskDate(102).Text = mskDate(101).Text
    
   If Not AccValidate_Date_FromTo_Ex(mskDate(101), mskDate(102), "วันที่ พ.1-26" & "(จาก)", "วันที่ พ.1-26" & "(ถึง)", False, False, False, enErrType) Then
      mLock.UnlockUI
      Select Case enErrType
         Case ERR_TYPE_FROM
            If mskDate(101).Enabled Then
               mskDate(101).SetFocus
            End If
         Case ERR_TYPE_TO
            If mskDate(102).Enabled Then
               mskDate(102).SetFocus
            End If
      End Select
      GoTo BEFORE_EXIT
   End If
                  
   If mskDate(104).Text = gConstMskDate Then mskDate(104).Text = mskDate(103).Text
   
   If Not AccValidate_Date_FromTo_Ex(mskDate(103), mskDate(104), "วันที่จำหน่าย" & "(จาก)", "วันที่จำหน่าย" & "(ถึง)", False, False, False, enErrType) Then
   mLock.UnlockUI
   Select Case enErrType
      Case ERR_TYPE_FROM
         If mskDate(103).Enabled Then
            mskDate(103).SetFocus
         End If
      Case ERR_TYPE_TO
         If mskDate(104).Enabled Then
            mskDate(104).SetFocus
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

Private Function ListAssetDoc() As Boolean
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
   Dim sDocStatus  As String

   ListAssetDoc = False
   
   strServiceName = "A4_SrhAssetDoc"
   
   mCArray.Clear
   mCGridEX.Rebind
   
   sDocStatus = ""
   Select Case cboDocStatus.listindex
    Case 1: sDocStatus = "O"
    Case 2: sDocStatus = "S"
    Case 3: sDocStatus = "P"
    Case 4: sDocStatus = "C"
    Case 5: sDocStatus = "A"
    Case 6: sDocStatus = "X"
   End Select

   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "DOC_NO", txtDoc_id.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "DOC_STATUS", sDocStatus) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "SERVICE_OPTION", "O") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "FROM_DOC_DATE", DateDMY2YMD(mskDate(101).Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "TO_DOC_DATE", DateDMY2YMD(mskDate(102).Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "FROM_DISPOSAL_DATE", DateDMY2YMD(mskDate(103).Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "TO_DISPOSAL_DATE", DateDMY2YMD(mskDate(104).Text)) Then GoTo BEFORE_EXIT
   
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

      Call .SetValue(GCOL.doc_no, "DOC_NO")
      Call .SetValue(GCOL.DOC_DATE, "DOC_DATE")
      Call .SetValue(GCOL.CUT_ASSET_DOC_ID, "CUT_ASSET_DOC_ID")
      Call .SetValue(GCOL.DISPOSAL_DATE, "DISPOSAL_DATE")
      Call .SetValue(GCOL.Remark, "REMARK")
      Call .SetValue(GCOL.DOC_STATUS, "DOC_STATUS")

      For i = 1 To lngRowCount
         strData(GCOL.doc_no) = .GetValue(GCOL.doc_no)
         strData(GCOL.DOC_DATE) = ThaiDate(.GetValue(GCOL.DOC_DATE))
         strData(GCOL.DISPOSAL_DATE) = ThaiDate(.GetValue(GCOL.DISPOSAL_DATE))
         strData(GCOL.CUT_ASSET_DOC_ID) = .GetValue(GCOL.CUT_ASSET_DOC_ID)
         strData(GCOL.Remark) = .GetValue(GCOL.Remark)
         strData(GCOL.DOC_STATUS) = .GetValue(GCOL.DOC_STATUS)

         If Not mCArray.Add(strData) Then
            GoTo BEFORE_EXIT
         End If
      Next i
   End With
   
   mCGridEX.Rebind
   
   ListAssetDoc = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "ListAssetDoc")
   Err.Raise gErrhandler.LastErrNo, "ListAssetDoc", gErrhandler.LastErrMsg
End Function

Private Sub txtDoc_id_Change()
On Error GoTo ErrHandle
   
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDoc_id_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

