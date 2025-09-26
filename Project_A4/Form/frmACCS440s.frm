VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS440s 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "ค้นหาข้อมูล ตัดทะเบียนคุมสินทรัพย์ กลุ่มครุภัณฑ์สำรวจ [frmACCS440s]"
   ClientHeight    =   6585
   ClientLeft      =   2760
   ClientTop       =   3750
   ClientWidth     =   10350
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6585
   ScaleWidth      =   10350
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdChoose 
      Caption         =   "เลือก"
      Height          =   395
      Left            =   10
      TabIndex        =   18
      Top             =   6140
      Width           =   1230
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ปิด"
      Height          =   395
      Left            =   9055
      TabIndex        =   17
      Top             =   6140
      Width           =   1230
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   1400
      Left            =   10
      TabIndex        =   0
      Top             =   30
      Width           =   10275
      Begin VB.ComboBox cboDocStatus 
         Height          =   315
         Left            =   1320
         Style           =   2  'Dropdown List
         TabIndex        =   21
         Top             =   705
         Width           =   2550
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   395
         Left            =   8880
         TabIndex        =   6
         Top             =   760
         Width           =   1230
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   395
         Left            =   8880
         TabIndex        =   5
         Top             =   320
         Width           =   1230
      End
      Begin VB.CommandButton cmdDate 
         Height          =   315
         Index           =   0
         Left            =   6330
         Style           =   1  'Graphical
         TabIndex        =   4
         TabStop         =   0   'False
         Top             =   360
         Width           =   375
      End
      Begin VB.CommandButton cmdDate 
         Height          =   315
         Index           =   2
         Left            =   6330
         Style           =   1  'Graphical
         TabIndex        =   3
         TabStop         =   0   'False
         Top             =   705
         Width           =   375
      End
      Begin VB.CommandButton cmdDate 
         Height          =   315
         Index           =   3
         Left            =   8280
         Style           =   1  'Graphical
         TabIndex        =   2
         TabStop         =   0   'False
         Top             =   705
         Width           =   375
      End
      Begin VB.CommandButton cmdDate 
         Height          =   315
         Index           =   1
         Left            =   8280
         Style           =   1  'Graphical
         TabIndex        =   1
         TabStop         =   0   'False
         Top             =   360
         Width           =   375
      End
      Begin EMS.SmartTextBox txtDocNo 
         Height          =   315
         Left            =   1320
         TabIndex        =   7
         Top             =   360
         Width           =   2520
         _ExtentX        =   4445
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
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
         Left            =   5160
         TabIndex        =   8
         Top             =   360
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
         Index           =   2
         Left            =   5160
         TabIndex        =   9
         Top             =   705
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
         Left            =   7110
         TabIndex        =   10
         Top             =   360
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
         Index           =   3
         Left            =   7110
         TabIndex        =   11
         Top             =   705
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
         Left            =   735
         TabIndex        =   20
         Top             =   765
         Width           =   465
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "เลขที่ พ.1-26"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   330
         TabIndex        =   16
         Top             =   420
         Width           =   870
      End
      Begin VB.Label Label104 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่ พ.1-26"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   1
         Left            =   4215
         TabIndex        =   15
         Top             =   420
         Width           =   825
      End
      Begin VB.Label Label106 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่จำหน่าย"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   1
         Left            =   4155
         TabIndex        =   14
         Top             =   765
         Width           =   885
      End
      Begin VB.Label Label112 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   1
         Left            =   6840
         TabIndex        =   13
         Top             =   765
         Width           =   180
      End
      Begin VB.Label Label113 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   1
         Left            =   6840
         TabIndex        =   12
         Top             =   420
         Width           =   180
      End
   End
   Begin GridEX20.GridEX grdData 
      Height          =   4665
      Left            =   10
      TabIndex        =   19
      Top             =   1460
      Width           =   10275
      _ExtentX        =   18124
      _ExtentY        =   8229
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
      FormatStyle(1)  =   "frmACCS440s.frx":0000
      FormatStyle(2)  =   "frmACCS440s.frx":015C
      FormatStyle(3)  =   "frmACCS440s.frx":020C
      FormatStyle(4)  =   "frmACCS440s.frx":02C0
      FormatStyle(5)  =   "frmACCS440s.frx":0398
      FormatStyle(6)  =   "frmACCS440s.frx":0450
      FormatStyle(7)  =   "frmACCS440s.frx":0530
      ImageCount      =   0
      PrinterProperties=   "frmACCS440s.frx":0550
   End
End
Attribute VB_Name = "frmACCS440s"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS440s"
Private Const SCREEN_ID = "ACCS440s"
Private Const TITLE_NAME = "ค้นหาข้อมูล ตัดทะเบียนคุมสินทรัพย์ กลุ่มครุภัณฑ์สำรวจ"

Private Enum GCOL
   C_DOC_NO
   C_DOC_DATE
   C_DISPOSAL_DATE
   C_BIDDER_NAME
   C_DOC_STATUS
   C_CUT_SURVEY_DOC_ID
   C_COUNT
End Enum

Private mCArray As CgrdArray
Private mCGridEX As CGridEX

Private mLockedOrg As Boolean
Private mSelected As Boolean
Private mDocNo As String
Private mDocID As String
Private mDoc_date As String
Private mDisposal_date As String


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

   If Not A4_LstCutSurveyDoc Then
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

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ พ. 1-26", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ พ. 1-26", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่จำหน่าย", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อผู้ประมูลได้", 6, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ID", 0, jgexAlignCenter, , , False)

   m_TotalWidth = 20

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

   cmdDate(0).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(1).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(2).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(3).Picture = LoadResPicture("CALENDAR", 0)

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
   cboDocStatus.tabIndex = Index
   Index = Index + 1
   mskDate(0).tabIndex = Index
   Index = Index + 1
   cmdDate(0).tabIndex = Index
   Index = Index + 1
   mskDate(1).tabIndex = Index
   Index = Index + 1
   cmdDate(1).tabIndex = Index
   Index = Index + 1
   mskDate(2).tabIndex = Index
   Index = Index + 1
   cmdDate(2).tabIndex = Index
   Index = Index + 1
   mskDate(3).tabIndex = Index
   Index = Index + 1
   cmdDate(3).tabIndex = Index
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

   txtDocNo.Text = ""
   cboDocStatus.listindex = 0
   mskDate(0).Text = gConstMskDate
   mskDate(1).Text = gConstMskDate
   mskDate(2).Text = gConstMskDate
   mskDate(3).Text = gConstMskDate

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
   mDocNo = mCArray(grdData.row, GCOL.C_DOC_NO)
   mDocID = mCArray(grdData.row, GCOL.C_CUT_SURVEY_DOC_ID)
   mDoc_date = mCArray(grdData.row, GCOL.C_DOC_DATE)
   mDisposal_date = mCArray(grdData.row, GCOL.C_DISPOSAL_DATE)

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

   If Not AccValidate_Date_FromTo_Ex(mskDate(0), mskDate(1), "วันที่ พ.1-26" & "(จาก)", "วันที่ พ.1-26" & "(ถึง)", False, False, False, enErrType) Then
      mLock.UnlockUI
      Call CtrlSetFocusFromTo(mskDate(0), mskDate(1), enErrType)
      GoTo BEFORE_EXIT
   End If

   If Not AccValidate_Date_FromTo_Ex(mskDate(2), mskDate(3), "วันที่จำหน่าย" & "(จาก)", "วันที่จำหน่าย" & "(ถึง)", False, False, False, enErrType) Then
      mLock.UnlockUI
      Call CtrlSetFocusFromTo(mskDate(2), mskDate(3), enErrType)
      GoTo BEFORE_EXIT
   End If

   ValidateCondition = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateCondition")
   Err.Raise gErrhandler.LastErrNo, "ValidateCondition", gErrhandler.LastErrMsg
End Function

Private Function A4_LstCutSurveyDoc() As Boolean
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

   A4_LstCutSurveyDoc = False

   strServiceName = "A4_LstCutSurveyDoc"

   mCArray.Clear
   mCGridEX.Rebind

   lngSin = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If

   sDocStatus = ""
   Select Case cboDocStatus.listindex
    Case 1: sDocStatus = "O"
    Case 2: sDocStatus = "S"
    Case 3: sDocStatus = "P"
    Case 4: sDocStatus = "C"
    Case 5: sDocStatus = "A"
    Case 6: sDocStatus = "X"
   End Select

   If Not SASDAddVar(gSaSc, lngSin, "DOC_NO", txtDocNo.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "DOC_STATUS", sDocStatus) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "DOC_DATE_FR", DateDMY2YMD(mskDate(0).Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "DOC_DATE_TO", DateDMY2YMD(mskDate(1).Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "DISPOSAL_DATE_FR", DateDMY2YMD(mskDate(2).Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "DISPOSAL_DATE_TO", DateDMY2YMD(mskDate(3).Text)) Then GoTo BEFORE_EXIT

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

      Call .SetValue(GCOL.C_DOC_NO, "DOC_NO")
      Call .SetValue(GCOL.C_DOC_DATE, "DOC_DATE")
      Call .SetValue(GCOL.C_CUT_SURVEY_DOC_ID, "CUT_SURVEY_DOC_ID")
      Call .SetValue(GCOL.C_DISPOSAL_DATE, "DISPOSAL_DATE")
      Call .SetValue(GCOL.C_BIDDER_NAME, "BIDDER_NAME")
      Call .SetValue(GCOL.C_DOC_STATUS, "DOC_STATUS")

      For i = 1 To lngRowCount
        strData(GCOL.C_CUT_SURVEY_DOC_ID) = .GetValue(GCOL.C_CUT_SURVEY_DOC_ID)
        strData(GCOL.C_DOC_NO) = .GetValue(GCOL.C_DOC_NO)
        strData(GCOL.C_DOC_DATE) = ThaiDate(.GetValue(GCOL.C_DOC_DATE))
        strData(GCOL.C_DISPOSAL_DATE) = ThaiDate(.GetValue(GCOL.C_DISPOSAL_DATE))
        strData(GCOL.C_BIDDER_NAME) = .GetValue(GCOL.C_BIDDER_NAME)
        strData(GCOL.C_DOC_STATUS) = .GetValue(GCOL.C_DOC_STATUS)

        If Not mCArray.Add(strData) Then
           GoTo BEFORE_EXIT
        End If
      Next i
   End With

   mCGridEX.Rebind

   A4_LstCutSurveyDoc = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "A4_LstCutSurveyDoc")
   Err.Raise gErrhandler.LastErrNo, "A4_LstCutSurveyDoc", gErrhandler.LastErrMsg
End Function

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

