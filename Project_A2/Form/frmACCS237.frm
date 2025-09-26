VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS237 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "แก้ไข / ยกเลิกการยึดเงินประกันสัญญา [ACCS269]"
   ClientHeight    =   5505
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   9585
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5505
   ScaleWidth      =   9585
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdSelect 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   100
      TabIndex        =   13
      Top             =   5080
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   8205
      TabIndex        =   12
      Top             =   5080
      Width           =   1335
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Caption         =   "แก้ไข"
      Height          =   5060
      Left            =   0
      TabIndex        =   0
      Top             =   30
      Width           =   9585
      Begin VB.Frame Frame3 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงื่อนไขการค้นหา"
         Height          =   1185
         Left            =   60
         TabIndex        =   2
         Top             =   30
         Width           =   9435
         Begin VB.CommandButton cmdClear 
            Caption         =   "ล้างเงื่อนไข"
            Height          =   345
            Left            =   8040
            TabIndex        =   11
            Top             =   660
            Width           =   1215
         End
         Begin VB.CommandButton cmdSearch 
            Caption         =   "ค้นหา"
            Height          =   345
            Left            =   8040
            TabIndex        =   10
            Top             =   270
            Width           =   1215
         End
         Begin VB.CommandButton cmdDate 
            Height          =   315
            Index           =   1
            Left            =   6240
            Style           =   1  'Graphical
            TabIndex        =   8
            TabStop         =   0   'False
            Top             =   660
            Width           =   375
         End
         Begin VB.CommandButton cmdDate 
            Height          =   315
            Index           =   0
            Left            =   3540
            Style           =   1  'Graphical
            TabIndex        =   6
            TabStop         =   0   'False
            Top             =   660
            Width           =   375
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   315
            Index           =   0
            Left            =   2430
            TabIndex        =   7
            Top             =   660
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            AllowPrompt     =   -1  'True
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   315
            Index           =   1
            Left            =   5130
            TabIndex        =   9
            Top             =   660
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            AllowPrompt     =   -1  'True
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtDocNo 
            Height          =   315
            Left            =   2430
            TabIndex        =   14
            Top             =   300
            Width           =   2205
            _ExtentX        =   3889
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
         Begin VB.Label Label15 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ถึงวันที่"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   4575
            TabIndex        =   5
            Top             =   720
            Width           =   495
         End
         Begin VB.Label Label14 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "วันที่บันทึกยึดเงิน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1135
            TabIndex        =   4
            Top             =   720
            Width           =   1230
         End
         Begin VB.Label Label13 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "เลขที่ใบเสร็จรับเงิน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1000
            TabIndex        =   3
            Top             =   360
            Width           =   1365
         End
      End
      Begin GridEX20.GridEX grdData 
         Height          =   3750
         Left            =   60
         TabIndex        =   1
         Top             =   1230
         Width           =   9465
         _ExtentX        =   16695
         _ExtentY        =   6615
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
         FormatStyle(1)  =   "frmACCS237.frx":0000
         FormatStyle(2)  =   "frmACCS237.frx":015C
         FormatStyle(3)  =   "frmACCS237.frx":020C
         FormatStyle(4)  =   "frmACCS237.frx":02C0
         FormatStyle(5)  =   "frmACCS237.frx":0398
         FormatStyle(6)  =   "frmACCS237.frx":0450
         FormatStyle(7)  =   "frmACCS237.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmACCS237.frx":0550
      End
   End
End
Attribute VB_Name = "frmACCS237"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmACCS237"
Private Const SCREEN_ID = "ACCS237"
Private Const TITLE_NAME = "ค้นหาการยึดเงินประกันตัวลูกจ้าง"

Private Enum COL
   C_DOC_DATE
   C_DOC_NO
   C_EMP_AMT
   C_CF_EMP_AMT
   C_BALANCE_AMT
   C_REC_NAME
   C_REC_POS
   C_EMP_BAIL_RE_DATE
   C_REMARK
   C_EMP_BAIL_ID
   C_EMP_BAIL_RE_ID
   C_CREATE_USER
   C_CREATE_DATETIME
   C_UPDATE_USER
   C_UPDATE_DATETIME
   C_EMP_BAIL_FLAG
   C_STATUS
   C_EMP_SEND_FLAG
   C_A3_CHEQUE_ID
   C_CHEQUE_NO
   C_CHEQUE_DATE
   C_PAYEE
   C_BOOK_BANK_NAME
   C_CHEQUE_AMT
   C_EMP_BUDGET_YEAR
   C_REF_BUDGET_YEAR
   C_COUNT
End Enum

Private mLock As ClsLockUI
Private iMode As Enum_ScrMode


Private mGridEX As CGridEX
Private mArray As CgrdArray

'-----------------------## input ##--------------------------
Private mEmpBBID As String
Private mOrgID As String
Private mBudgetYear As String
Private mCancel As Boolean

'------------------------## output ##--------------------------
Private mEmpBailReDate As String
Private mEmpAmt As String
Private mRecordName As String
Private mRecordPos As String
Private mRemark As String
Private mDocDate As String
Private mDocNo As String
Private mBalanceAmt As String
Private mEmpId As String
Private mEmpReId As String
Private mAmt As String
Private mCreateUser As String
Private mCreateDate As String
Private mUpdateUser As String
Private mUpdateDate As String
Private mEmpBailFlag As String
Private mStatus As String
Private mEmpSendFlag As String
Private mA3ChequeID As String
Private mChequeNo As String
Private mChequeDate As String
Private mPayee As String
Private mBookBankName As String
Private mChequeAmt As String
Private mEmpBudgetYear As String
Private mRefBudgetYear As String

Public Property Get pEmpBailFlag() As String
   pEmpBailFlag = mEmpBailFlag
End Property
Public Property Get pStatus() As String
   pStatus = mStatus
End Property
Public Property Get pEmpSendFlag() As String
   pEmpSendFlag = mEmpSendFlag
End Property
Public Property Get pA3ChequeID() As String
   pA3ChequeID = mA3ChequeID
End Property
Public Property Get pChequeNo() As String
   pChequeNo = mChequeNo
End Property
Public Property Get pChequeDate() As String
   pChequeDate = mChequeDate
End Property
Public Property Get pPayee() As String
   pPayee = mPayee
End Property
Public Property Get pBookbankName() As String
   pBookbankName = mBookBankName
End Property
Public Property Get pChequeAmt() As String
   pChequeAmt = mChequeAmt
End Property
Public Property Get pEmpId() As String
   pEmpId = mEmpId
End Property
Public Property Get pEmpReId() As String
   pEmpReId = mEmpReId
End Property
Public Property Get pEmpBailReDate() As String
   pEmpBailReDate = mEmpBailReDate
End Property
Public Property Get pEmpAmt() As String
   pEmpAmt = mEmpAmt
End Property
Public Property Get pRecoreName() As String
   pRecoreName = mRecordName
End Property
Public Property Get pRecorePos() As String
   pRecorePos = mRecordPos
End Property
Public Property Get pRemark() As String
   pRemark = mRemark
End Property
Public Property Get pDocDate() As String
   pDocDate = mDocDate
End Property
Public Property Get pDocNo() As String
   pDocNo = mDocNo
End Property
Public Property Get pBalanceAmt() As String
   pBalanceAmt = mBalanceAmt
End Property
Public Property Get pAmt() As String
   pAmt = mAmt
End Property
Public Property Get pCreateUser() As String
   pCreateUser = mCreateUser
End Property
Public Property Get pCreateDate() As String
   pCreateDate = mCreateDate
End Property
Public Property Get pUpdateUser() As String
   pUpdateUser = mUpdateUser
End Property
Public Property Get pUpdateDate() As String
   pUpdateDate = mUpdateDate
End Property
Public Property Get pCancel() As Boolean
   pCancel = mCancel
End Property
Public Property Get pEmpBudgetYear() As String
   pEmpBudgetYear = mEmpBudgetYear
End Property
Public Property Get pRefBudgetYear() As String
   pRefBudgetYear = mRefBudgetYear
End Property

'----------------------------## input ##------------------------

Public Property Let pBudgetYear(val As String)
   mBudgetYear = val
End Property
Public Property Let pOrgId(val As String)
   mOrgID = val
End Property
Public Property Let pEmpBbId(val As String)
   mEmpBBID = val
End Property


Private Sub ClearGrid()
On Error GoTo ErrHandle
   
   If mArray.ItemCount > 0 Then
      mArray.Clear
      mGridEX.Rebind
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
   Dim ctl As control
   
   For Each ctl In Me.Controls
         Call ClearControlData(ctl)
   Next ctl
   
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub



Private Sub cmdClear_Click()
On Error GoTo ErrHandle
   Call ClearField
   If txtDocNo.Visible And txtDocNo.Enabled Then
      txtDocNo.SetFocus
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdClear_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
   
   If Not AccValidate_Lengh(txtDocNo.Text, "เลขที่ใบเสร็จรับเงิน", 1, 20, False) Then
      mLock.UnlockUI
      If txtDocNo.Visible And txtDocNo.Enabled Then
         txtDocNo.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date_FromTo_Ex(mskDate(0), mskDate(1), "", "") Then
      mLock.UnlockUI
      If mskDate(0).Visible And mskDate(1).Enabled Then
         mskDate(0).SetFocus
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

Private Function A2_LstEmployeeBailRefund() As Boolean
On Error GoTo ErrHandle
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim cls As clsPipeData
   Dim i As Long
   Dim rowcount As Long
   Dim pData() As String
      
   A2_LstEmployeeBailRefund = False
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mOrgID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EMP_BB_ID", mEmpBBID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "OUTPUT_OPTION", "L") Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "EMP_BAIL_RE_DATE_FROM", DateDMY2YMD(mskDate(0).Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EMP_BAIL_RE_DATE_TO", DateDMY2YMD(mskDate(1).Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REF_DOC_NO", txtDocNo.Text) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "A2_LstEmployeeBailRefund", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   mArray.Clear
   rowcount = val(gSaSc.SASDGetValue(rcode, "ROW_COUNT"))
   Set cls = New clsPipeData
   If Not cls.Init(gSaSc, columnpipe, rowcount, COL.C_COUNT, rcode) Then GoTo BEFORE_EXIT
   
   Call cls.SetValue(COL.C_DOC_DATE, "DOC_DATE")
   Call cls.SetValue(COL.C_DOC_NO, "DOC_NO")
   Call cls.SetValue(COL.C_EMP_AMT, "EMP_AMT")
   Call cls.SetValue(COL.C_CF_EMP_AMT, "CF_EMP_AMT")
   Call cls.SetValue(COL.C_BALANCE_AMT, "BALANCE_AMT")
   Call cls.SetValue(COL.C_REC_NAME, "REC_NAME")
   Call cls.SetValue(COL.C_REC_POS, "REC_POS")
   Call cls.SetValue(COL.C_EMP_BAIL_RE_DATE, "EMP_BAIL_RE_DATE")
   Call cls.SetValue(COL.C_REMARK, "REMARK")
   Call cls.SetValue(COL.C_EMP_BAIL_ID, "EMP_BAIL_ID")
   Call cls.SetValue(COL.C_EMP_BAIL_RE_ID, "EMP_BAIL_RE_ID")
   Call cls.SetValue(COL.C_CREATE_USER, "CREATE_USER")
   Call cls.SetValue(COL.C_CREATE_DATETIME, "CREATE_DATETIME")
   Call cls.SetValue(COL.C_UPDATE_USER, "UPDATE_USER")
   Call cls.SetValue(COL.C_UPDATE_DATETIME, "UPDATE_DATETIME")
   Call cls.SetValue(COL.C_EMP_BAIL_FLAG, "EMP_BAIL_FLAG")
   Call cls.SetValue(COL.C_STATUS, "STATUS")
   Call cls.SetValue(COL.C_EMP_SEND_FLAG, "EMP_SEND_FLAG")
   Call cls.SetValue(COL.C_A3_CHEQUE_ID, "A3_CHEQUE_ID")
   Call cls.SetValue(COL.C_CHEQUE_NO, "CHEQUE_NO")
   Call cls.SetValue(COL.C_CHEQUE_DATE, "CHEQUE_DATE")
   Call cls.SetValue(COL.C_PAYEE, "PAYEE")
   Call cls.SetValue(COL.C_BOOK_BANK_NAME, "BOOK_BANK_NAME")
   Call cls.SetValue(COL.C_CHEQUE_AMT, "CHEQUE_AMT")
   Call cls.SetValue(COL.C_EMP_BUDGET_YEAR, "EMP_BUDGET_YEAR")
   Call cls.SetValue(COL.C_REF_BUDGET_YEAR, "REF_BUDGET_YEAR")
   
   For i = 1 To rowcount
      ReDim pData(0 To COL.C_COUNT) As String
      pData(COL.C_DOC_DATE) = ThaiDate(cls.GetValue(COL.C_DOC_DATE))
      pData(COL.C_DOC_NO) = cls.GetValue(COL.C_DOC_NO)
      pData(COL.C_EMP_AMT) = Format_Money(cls.GetValue(COL.C_EMP_AMT))
      pData(COL.C_CF_EMP_AMT) = Format_Money(cls.GetValue(COL.C_CF_EMP_AMT))
      pData(COL.C_BALANCE_AMT) = Format_Money(cls.GetValue(COL.C_BALANCE_AMT))
      pData(COL.C_REC_NAME) = cls.GetValue(COL.C_REC_NAME)
      pData(COL.C_REC_POS) = cls.GetValue(COL.C_REC_POS)
      pData(COL.C_EMP_BAIL_RE_DATE) = ThaiDate(cls.GetValue(COL.C_EMP_BAIL_RE_DATE))
      pData(COL.C_REMARK) = cls.GetValue(COL.C_REMARK)
      pData(COL.C_EMP_BAIL_ID) = cls.GetValue(COL.C_EMP_BAIL_ID)
      pData(COL.C_EMP_BAIL_RE_ID) = cls.GetValue(COL.C_EMP_BAIL_RE_ID)
      pData(COL.C_CREATE_USER) = cls.GetValue(COL.C_CREATE_USER)
      pData(COL.C_CREATE_DATETIME) = ThaiDate(cls.GetValue(COL.C_CREATE_DATETIME))
      pData(COL.C_UPDATE_USER) = cls.GetValue(COL.C_UPDATE_USER)
      pData(COL.C_UPDATE_DATETIME) = ThaiDate(cls.GetValue(COL.C_UPDATE_DATETIME))
      pData(COL.C_EMP_BAIL_FLAG) = cls.GetValue(COL.C_EMP_BAIL_FLAG)
      pData(COL.C_STATUS) = cls.GetValue(COL.C_STATUS)
      pData(COL.C_EMP_SEND_FLAG) = cls.GetValue(COL.C_EMP_SEND_FLAG)
      pData(COL.C_A3_CHEQUE_ID) = cls.GetValue(COL.C_A3_CHEQUE_ID)
      pData(COL.C_CHEQUE_NO) = cls.GetValue(COL.C_CHEQUE_NO)
      pData(COL.C_CHEQUE_DATE) = ThaiDate(cls.GetValue(COL.C_CHEQUE_DATE))
      pData(COL.C_PAYEE) = cls.GetValue(COL.C_PAYEE)
      pData(COL.C_BOOK_BANK_NAME) = cls.GetValue(COL.C_BOOK_BANK_NAME)
      pData(COL.C_CHEQUE_AMT) = Format_Money(cls.GetValue(COL.C_CHEQUE_AMT))
      pData(COL.C_EMP_BUDGET_YEAR) = cls.GetValue(COL.C_EMP_BUDGET_YEAR)
      pData(COL.C_REF_BUDGET_YEAR) = cls.GetValue(COL.C_REF_BUDGET_YEAR)
      
      mArray.Add pData
   Next i
   
   A2_LstEmployeeBailRefund = True
   
BEFORE_EXIT:
   mGridEX.Rebind
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "A2_LstEmployeeBailRefund")
   err.Raise gErrhandler.LastErrNo, "A2_LstEmployeeBailRefund", gErrhandler.LastErrMsg
End Function

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
      
   If Not ValidateData Then GoTo BEFORE_EXIT
   If Not A2_LstEmployeeBailRefund Then GoTo BEFORE_EXIT
   
   cmdSelect.Enabled = True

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
   Call SelectData
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdSelect_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
   Dim i As Integer
   Set mLock = New ClsLockUI
   Call mLock.Init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call InitForm_Style(Me, True, True)
   
   Call SetUI
   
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

Private Sub SetUI()
On Error GoTo ErrHandle
Dim i As Integer
      
   Me.Caption = TITLE_NAME & Space(1) & "[" & SCREEN_ID & "]"
   Call initGrid
   
   For i = 0 To cmdDate.count - 1
      cmdDate(i).Picture = LoadResPicture("CALENDAR", 0)
   Next i
   
   i = 0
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
   
   cmdSelect.Enabled = False
   
   mCancel = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetUI")
   err.Raise gErrhandler.LastErrNo, "SetUI", gErrhandler.LastErrMsg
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

Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

   Set mGridEX = New CGridEX
   Set mArray = New CgrdArray

   Call Grid_Init_Default(grdData, True, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่รับเงิน", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ใบเสร็จรับเงิน", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินประกัน", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่ยึด", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินประกันคงเหลือ", 4, jgexAlignRight)

   m_TotalWidth = 15

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 480)

   Call mArray.Init(COL.C_COUNT)
   Call mGridEX.InitObject(grdData, mArray, , False)


   mGridEX.AutoSortColumn = False
   mGridEX.NotColumnResize = True
   grdData.AllowEdit = False
   grdData.ColumnAutoResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   err.Raise gErrhandler.LastErrNo, "InitgrdData", gErrhandler.LastErrMsg
End Sub

Private Sub SelectData()
On Error GoTo ErrHandle
   
   Dim Row As Long
   
   Row = grdData.Row
   
   If Row < 1 Or mArray.ItemCount <= 0 Then GoTo BEFORE_EXIT
   
   mEmpBailReDate = mArray(Row, COL.C_EMP_BAIL_RE_DATE)
   mEmpAmt = mArray(Row, COL.C_CF_EMP_AMT)
   mRecordName = mArray(Row, COL.C_REC_NAME)
   mRecordPos = mArray(Row, COL.C_REC_POS)
   mRemark = mArray(Row, COL.C_REMARK)
   mDocDate = mArray(Row, COL.C_DOC_DATE)
   mDocNo = mArray(Row, COL.C_DOC_NO)
   mBalanceAmt = mArray(Row, COL.C_BALANCE_AMT)
   mEmpId = mArray(Row, COL.C_EMP_BAIL_ID)
   mEmpReId = mArray(Row, COL.C_EMP_BAIL_RE_ID)
   mAmt = mArray(Row, COL.C_EMP_AMT)
   mCreateUser = mArray(Row, COL.C_CREATE_USER)
   mCreateDate = mArray(Row, COL.C_CREATE_DATETIME)
   mUpdateUser = mArray(Row, COL.C_UPDATE_USER)
   mUpdateDate = mArray(Row, COL.C_UPDATE_DATETIME)
   mEmpBailFlag = mArray(Row, COL.C_EMP_BAIL_FLAG)
   mStatus = mArray(Row, COL.C_STATUS)
   mEmpSendFlag = mArray(Row, COL.C_EMP_SEND_FLAG)
   mA3ChequeID = mArray(Row, COL.C_A3_CHEQUE_ID)
   mChequeNo = mArray(Row, COL.C_CHEQUE_NO)
   mChequeDate = mArray(Row, COL.C_CHEQUE_DATE)
   mPayee = mArray(Row, COL.C_PAYEE)
   mBookBankName = mArray(Row, COL.C_BOOK_BANK_NAME)
   mChequeAmt = mArray(Row, COL.C_CHEQUE_AMT)
   mEmpBudgetYear = mArray(Row, COL.C_EMP_BUDGET_YEAR)
   mRefBudgetYear = mArray(Row, COL.C_REF_BUDGET_YEAR)

   mCancel = False
   Me.Hide
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectData")
   err.Raise gErrhandler.LastErrNo, "SelectData", gErrhandler.LastErrMsg
End Sub

Private Sub grdData_DblClick()
On Error GoTo ErrHandle
   Call SelectData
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

