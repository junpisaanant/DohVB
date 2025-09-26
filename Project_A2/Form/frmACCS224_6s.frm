VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS224_6s 
   BackColor       =   &H80000014&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   6585
   ClientLeft      =   105
   ClientTop       =   675
   ClientWidth     =   9735
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6585
   ScaleWidth      =   9735
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   1485
      Left            =   30
      TabIndex        =   3
      Top             =   30
      Width           =   9675
      Begin VB.CommandButton cmdClear 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   375
         Left            =   8250
         TabIndex        =   6
         Top             =   720
         Width           =   1275
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   0
         Left            =   3225
         Style           =   1  'Graphical
         TabIndex        =   5
         TabStop         =   0   'False
         Top             =   1050
         Width           =   375
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   1
         Left            =   5580
         Style           =   1  'Graphical
         TabIndex        =   4
         TabStop         =   0   'False
         Top             =   1050
         Width           =   375
      End
      Begin EMS.SmartTextBox txtDocNo 
         Height          =   315
         Left            =   4470
         TabIndex        =   8
         Top             =   690
         Width           =   3465
         _ExtentX        =   6112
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
         Height          =   300
         Index           =   0
         Left            =   2100
         TabIndex        =   9
         Top             =   1050
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         AllowPrompt     =   -1  'True
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   1
         Left            =   4470
         TabIndex        =   10
         Top             =   1050
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         AllowPrompt     =   -1  'True
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtOrgName 
         Height          =   315
         Left            =   2880
         TabIndex        =   15
         Top             =   330
         Width           =   5055
         _ExtentX        =   8916
         _ExtentY        =   556
         BackColor       =   14737632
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
      Begin EMS.SmartTextBox txtOrgCode 
         Height          =   315
         Left            =   2100
         TabIndex        =   16
         TabStop         =   0   'False
         Top             =   330
         Width           =   735
         _ExtentX        =   1296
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
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   375
         Left            =   8250
         TabIndex        =   7
         Top             =   300
         Width           =   1275
      End
      Begin EMS.SmartTextBox txtBudgetYear 
         Height          =   315
         Left            =   2100
         TabIndex        =   17
         Top             =   690
         Width           =   735
         _ExtentX        =   1296
         _ExtentY        =   556
         Alignment       =   2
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
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ปีงบประมาณที่ประกาศขาย"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   180
         TabIndex        =   18
         Top             =   750
         Width           =   1815
      End
      Begin VB.Label lblLocation 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "หน่วยงาน"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   1305
         TabIndex        =   14
         Top             =   390
         Width           =   690
      End
      Begin VB.Label lbl 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "เลขที่ใบประกาศ"
         Height          =   195
         Left            =   3255
         TabIndex        =   13
         Top             =   750
         Width           =   1125
      End
      Begin VB.Label lblStartDate 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "วันที่เอกสาร"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   1155
         TabIndex        =   12
         Top             =   1103
         Width           =   840
      End
      Begin VB.Label lblEndDate 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ถึงวันที่"
         Height          =   195
         Left            =   3885
         TabIndex        =   11
         Top             =   1110
         Width           =   495
      End
   End
   Begin VB.CommandButton cmdSelect 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   30
      TabIndex        =   1
      Top             =   6140
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   8370
      TabIndex        =   0
      Top             =   6140
      Width           =   1335
   End
   Begin GridEX20.GridEX grdData 
      Height          =   4575
      Left            =   30
      TabIndex        =   2
      Top             =   1530
      Width           =   9675
      _ExtentX        =   17066
      _ExtentY        =   8070
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      PreviewRowLines =   3
      TabKeyBehavior  =   1
      HeaderStyle     =   2
      MethodHoldFields=   -1  'True
      SelectionStyle  =   1
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      ItemCount       =   1
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      FormatStylesCount=   7
      FormatStyle(1)  =   "frmACCS224_6s.frx":0000
      FormatStyle(2)  =   "frmACCS224_6s.frx":00E0
      FormatStyle(3)  =   "frmACCS224_6s.frx":023C
      FormatStyle(4)  =   "frmACCS224_6s.frx":02EC
      FormatStyle(5)  =   "frmACCS224_6s.frx":03A0
      FormatStyle(6)  =   "frmACCS224_6s.frx":0478
      FormatStyle(7)  =   "frmACCS224_6s.frx":0530
      ImageCount      =   0
      PrinterProperties=   "frmACCS224_6s.frx":0550
   End
End
Attribute VB_Name = "frmACCS224_6s"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmACCS224_6s"
Private Const SCREEN_ID = "ACCS224_6s"
Private Const TITLE_NAME = "ข้อมูลใบประกาศขายทอดตลาด"

Private Enum COL
   DOC_BUDGET_YEAR
   doc_date
   doc_no
   DOH_NO
   CREDITOR_NAME
   ANN_ERN_AMT
   DISPOSAL_ID
   PART_DISPOSAL_ID
   CUT_OFF_EQ_DOC_ID
   CUT_BUILD_DOC_ID
   CUT_SURVEY_DOC_ID
   OFF_DISPOSAL_ID
   SURVEY_DISPOSAL_ID
   CREDITOR_ID
   DOH_ID
   count
End Enum

Private mCGridEx As CGridEX
Private mCArray As CgrdArray
Private mLock As ClsLockUI
Private bFromLoad As Boolean
Private mDocNo As String
Private mCancel As Boolean
Private mRevenueTypeId As String
Private mBudgetYear As String
Private mDisposalId As String
Private mPartDisposalId As String
Private mCutOffEqDocId As String
Private mCutBuildDocId As String
Private mCutSurveyDocId As String
Private mOffDisposalId As String
Private mSurveyDisposalId As String
Private mDohId As String
Private mDohNo As String
Private mBailType As String
Private mErnAmt As String
Private mCreditorName As String
Private mCreditorId As String

Public Property Let pBudgetYear(sVal As String)
   mBudgetYear = sVal
End Property

Public Property Get pPayAmt() As String
   pPayAmt = mErnAmt
End Property

Public Property Let pBailType(sVal As String)
   mBailType = sVal
End Property

Public Property Get pBudgetYear() As String
   pBudgetYear = mBudgetYear
End Property

Public Property Get pDisposalId() As String
   pDisposalId = mDisposalId
End Property

Public Property Get pDohID() As String
   pDohID = mDohId
End Property

Public Property Get pDohNo() As String
   pDohNo = mDohNo
End Property

Public Property Get pPartDisposalId() As String
   pPartDisposalId = mPartDisposalId
End Property

Public Property Get pCutOffEqDocId() As String
   pCutOffEqDocId = mCutOffEqDocId
End Property

Public Property Get pCutBuildDocId() As String
   pCutBuildDocId = mCutBuildDocId
End Property

Public Property Get pCutSurveyDocId() As String
   pCutSurveyDocId = mCutSurveyDocId
End Property

Public Property Get pOffDisposalId() As String
   pOffDisposalId = mOffDisposalId
End Property

Public Property Get pSurveyDisposalId() As String
   pSurveyDisposalId = mSurveyDisposalId
End Property

Public Property Get pDocNo() As String
   pDocNo = mDocNo
End Property

Public Property Let pRevenueTypeId(sVal As String)
   mRevenueTypeId = sVal
End Property

Public Property Get pCancel() As Boolean
   pCancel = mCancel
End Property

Public Property Get pCreditorName() As String
   pCreditorName = mCreditorName
End Property

Public Property Get pCreditorId() As String
   pCreditorId = mCreditorId
End Property

'================================= Sub Program =================================

Private Sub DoExit()
On Error GoTo ErrHandle

   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEx = New CGridEX
Set mCArray = New CgrdArray

Dim bHaveColName As Boolean

   If mBailType = "CE" Or mBailType = "CB" Then
      bHaveColName = True
   Else
      bHaveColName = False
   End If
   
   Call Grid_Init_Default(grdData, True, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ปีงบประมาณที่ประกาศขาย", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ใบประกาศ ", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ใบประกาศ", 2, jgexAlignLeft)
   If mBailType = "EQ" Then
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขเครื่องจักรกล", 2, jgexAlignCenter)
   Else
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขเครื่องจักรกล", 0, jgexAlignCenter, , , False)
   End If
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อผู้ประกัน", 3, jgexAlignLeft, , , bHaveColName)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินมัดจำ", 2, jgexAlignRight)
   
   If bHaveColName Then
      m_TotalWidth = 10
   Else
      m_TotalWidth = 7
   End If
   
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)
   Call mCArray.Init(COL.count)
   Call mCGridEx.InitObject(grdData, mCArray, , False)

   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub cmdClear_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call ClearField
   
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

Private Sub ClearGrid()
On Error GoTo ErrHandle
   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEx.Rebind
   End If
   cmdSelect.Enabled = False
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Sub

Private Sub ClearField()
On Error GoTo ErrHandle
Dim ctrl As control
   
   For Each ctrl In Me.Controls
      Call ClearControlData(ctrl)
   Next ctrl
   
   Call ClearGrid
   Call SetDefaultControl
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
   Dim errType As Enum_ErrorType
   
   If Not AccValidate_Lengh(txtBudgetYear.Text, "ปีงบประมาณ", 4, 4, True) Then
      mLock.UnlockUI
      txtBudgetYear.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If CInt(txtBudgetYear.Text) > CInt(mBudgetYear) Then
      MsgBox "ปีงบประมาณที่ประกาศขายต้องไม่มากกว่าปีงบประมาณที่ลงบัญชีออกใบเสร็จฯ", vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      txtBudgetYear.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtDocNo.Text, "เลขที่ พ.126", 1, 40) Then
      mLock.UnlockUI
      txtDocNo.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date_FromTo(mskDate(0).Text, mskDate(1).Text, "วันที่เอกสาร", "ถึงวันที่", , , , errType) Then
      mLock.UnlockUI
      If errType = ERR_TYPE_FROM Then
         mskDate(0).SetFocus
      Else
         mskDate(1).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
      
   ValidateData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not ValidateData Then GoTo BEFORE_EXIT
   cmdSelect.Enabled = A2_LstDisposalDoc
   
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

Private Sub cmdSelect_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call SelectData
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSelect_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New ClsLockUI
   Call mLock.Init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Call InitForm_Style(Me, True, True, True)
   Me.Caption = TITLE_NAME & " [" & SCREEN_ID & "]"

   Call CenterForm(Me)
   Call SetUi
   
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

Private Sub SetUi()
On Error GoTo ErrHandle
   
   Dim i As Integer
   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray
   
   mCancel = True
   
   For i = 0 To cmdDate.count - 1
      cmdDate(i).Picture = LoadResPicture("CALENDAR", 0)
   Next

   Call initGrid
   i = 0
   
   Call SetSmartTextBoxProperty(txtOrgCode, i, True, , , Align_Center)
   Call SetSmartTextBoxProperty(txtOrgName, i, True)
   Call SetSmartTextBoxProperty(txtBudgetYear, i, True, eNumberOnly, 4, Align_Center)
   Call SetSmartTextBoxProperty(txtDocNo, i, , , 20)
   Call SetCtrlProperty(mskDate(0), i)
   Call SetCtrlProperty(cmdDate(0), i)
   Call SetCtrlProperty(mskDate(1), i)
   Call SetCtrlProperty(cmdDate(1), i)
   
   Call SetCtrlProperty(cmdSearch, i)
   Call SetCtrlProperty(cmdClear, i)
   Call SetCtrlProperty(grdData, i)
   Call SetCtrlProperty(cmdSelect, i)
   Call SetCtrlProperty(cmdExit, i)
   
   Call SetDefaultControl
   cmdSelect = False
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetUI")
   err.Raise gErrhandler.LastErrNo, "SetUI", gErrhandler.LastErrMsg
End Sub

Private Sub cmdDate_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskDate(Index))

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

Private Sub cmdExit_Click()
On Error GoTo ErrHandle

   Call DoExit

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_DblClick()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call SelectData
   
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

Private Sub txtBudgetYear_Change()
On Error GoTo ErrHandle

   Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtBudgetYear_Change")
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

Private Sub SelectData()
On Error GoTo ErrHandle
   Dim row As Long
   
   row = grdData.row
   
   If row < 1 Or mCArray.ItemCount <= 0 Then GoTo BEFORE_EXIT
   mDocNo = mCArray(row, COL.doc_no)
   mDisposalId = mCArray(row, COL.DISPOSAL_ID)
   mPartDisposalId = mCArray(row, COL.PART_DISPOSAL_ID)
   mCutOffEqDocId = mCArray(row, COL.CUT_OFF_EQ_DOC_ID)
   mCutBuildDocId = mCArray(row, COL.CUT_BUILD_DOC_ID)
   mOffDisposalId = mCArray(row, COL.OFF_DISPOSAL_ID)
   mBudgetYear = mCArray(row, COL.DOC_BUDGET_YEAR)
   mErnAmt = mCArray(row, COL.ANN_ERN_AMT)
   mCreditorName = mCArray(row, COL.CREDITOR_NAME)
   mCreditorId = mCArray(row, COL.CREDITOR_ID)
   mCutSurveyDocId = mCArray(row, COL.CUT_SURVEY_DOC_ID)
   mSurveyDisposalId = mCArray(row, COL.SURVEY_DISPOSAL_ID)
   mDohId = mCArray(row, COL.DOH_ID)
   mDohNo = mCArray(row, COL.DOH_NO)
   mCancel = False
   Me.Hide
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectData")
   err.Raise gErrhandler.LastErrNo, "SelectData", gErrhandler.LastErrMsg
End Sub

Private Function A2_LstDisposalDoc() As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim rowcount As Long
   Dim sData As String
   Dim i As Long
   Dim pCode As String
   Dim cls As clsPipeData
   Dim pData() As String
   Dim dohId As String
   
   A2_LstDisposalDoc = False
   pSASD = gSaSc.SASDAlloc
   mCArray.Clear
   If Not AddVar(pSASD) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A2_LstDisposalDoc", pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then
      mLock.UnlockUI
      If ChkSetFocus(txtDocNo) Then txtDocNo.SetFocus
      GoTo BEFORE_EXIT
   End If

   rowcount = val(gSaSc.SASDGetValue(rcode, "ROW_COUNT"))
   Set cls = New clsPipeData
   Call cls.Init(gSaSc, ColumnPipe, rowcount, COL.count, rcode)
   Call cls.SetValue(COL.DOC_BUDGET_YEAR, "DOC_BUDGET_YEAR")
   Call cls.SetValue(COL.doc_date, "DOC_DATE")
   Call cls.SetValue(COL.doc_no, "DOC_NO")
   Call cls.SetValue(COL.ANN_ERN_AMT, "ANN_ERN_AMT")
   Call cls.SetValue(COL.DISPOSAL_ID, "DISPOSAL_ID")
   Call cls.SetValue(COL.PART_DISPOSAL_ID, "PART_DISPOSAL_ID")
   Call cls.SetValue(COL.CUT_OFF_EQ_DOC_ID, "CUT_OFF_EQ_DOC_ID")
   Call cls.SetValue(COL.CUT_BUILD_DOC_ID, "CUT_BUILD_DOC_ID")
   Call cls.SetValue(COL.OFF_DISPOSAL_ID, "OFF_DISPOSAL_ID")
   Call cls.SetValue(COL.CREDITOR_ID, "CREDITOR_ID")
   Call cls.SetValue(COL.CUT_SURVEY_DOC_ID, "CUT_SURVEY_DOC_ID")
   Call cls.SetValue(COL.SURVEY_DISPOSAL_ID, "SURVEY_DISPOSAL_ID")
   Call cls.SetValue(COL.CREDITOR_NAME, "CREDITOR_NAME")
   Call cls.SetValue(COL.DOH_ID, "DOH_ID")
   Call cls.SetValue(COL.DOH_NO, "DOH_NO")
   
   For i = 0 To rowcount - 1
      ReDim pData(0 To COL.count) As String
      pData(COL.DOC_BUDGET_YEAR) = cls.GetValue(COL.DOC_BUDGET_YEAR)
      pData(COL.doc_date) = ThaiDate(cls.GetValue(COL.doc_date))
      pData(COL.doc_no) = cls.GetValue(COL.doc_no)
      pData(COL.ANN_ERN_AMT) = Format_Money(cls.GetValue(COL.ANN_ERN_AMT))
      pData(COL.DISPOSAL_ID) = cls.GetValue(COL.DISPOSAL_ID)
      pData(COL.PART_DISPOSAL_ID) = cls.GetValue(COL.PART_DISPOSAL_ID)
      pData(COL.CUT_OFF_EQ_DOC_ID) = cls.GetValue(COL.CUT_OFF_EQ_DOC_ID)
      pData(COL.CUT_BUILD_DOC_ID) = cls.GetValue(COL.CUT_BUILD_DOC_ID)
      pData(COL.OFF_DISPOSAL_ID) = cls.GetValue(COL.OFF_DISPOSAL_ID)
      pData(COL.CREDITOR_ID) = cls.GetValue(COL.CREDITOR_ID)
      pData(COL.CUT_SURVEY_DOC_ID) = cls.GetValue(COL.CUT_SURVEY_DOC_ID)
      pData(COL.SURVEY_DISPOSAL_ID) = cls.GetValue(COL.SURVEY_DISPOSAL_ID)
      pData(COL.CREDITOR_NAME) = cls.GetValue(COL.CREDITOR_NAME)
      dohId = cls.GetValue(COL.DOH_ID)
'      pData(COL.DOH_ID) = cls.GetValue(COL.DOH_ID)
      If dohId = "" Then
          pData(COL.DOH_ID) = ""
          pData(COL.DOH_NO) = Format_Machine(cls.GetValue(COL.DOH_NO))
          pData(COL.DOH_NO) = ""
      Else
          pData(COL.DOH_ID) = dohId
          pData(COL.DOH_NO) = Format_Machine(cls.GetValue(COL.DOH_NO))
      End If
      
      mCArray.Add pData
   Next i
      
   A2_LstDisposalDoc = True
   
BEFORE_EXIT:
   mCGridEx.Rebind
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "A2_LstDisposalDoc")
   err.Raise gErrhandler.LastErrNo, "A2_LstDisposalDoc", gErrhandler.LastErrMsg
End Function

Private Function AddVar(pSASD As Long) As Boolean
On Error GoTo ErrHandle

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", txtBudgetYear.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BAIL_TYPE", mBailType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_NO", txtDocNo.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_DATE_FR", DateDMY2YMD(mskDate(0).Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_DATE_TO", DateDMY2YMD(mskDate(1).Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "OUTPUT_OPTION", "L") Then GoTo BEFORE_EXIT

   AddVar = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddVar")
   err.Raise gErrhandler.LastErrNo, "AddVar", gErrhandler.LastErrMsg
End Function

Private Sub SetDefaultControl()
On Error GoTo ErrHandle
   
   txtOrgCode.Text = Format_Org(gUser.org_fullcode)
   txtOrgName.Text = gUser.org_name
   txtBudgetYear.Text = mBudgetYear
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetDefaultControl")
   err.Raise gErrhandler.LastErrNo, "SetDefaultControl", gErrhandler.LastErrMsg
End Sub
