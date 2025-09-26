VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS234 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "แก้ไข / ยกเลิกการยึดเงินประกันสัญญา [ACCS269]"
   ClientHeight    =   6495
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   10260
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6495
   ScaleWidth      =   10260
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdSelect 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   150
      TabIndex        =   15
      Top             =   6030
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   8910
      TabIndex        =   14
      Top             =   6030
      Width           =   1335
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Caption         =   "แก้ไข"
      Height          =   5925
      Left            =   0
      TabIndex        =   0
      Top             =   30
      Width           =   10245
      Begin VB.Frame Frame3 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงื่อนไขการค้นหา"
         Height          =   1545
         Left            =   90
         TabIndex        =   2
         Top             =   30
         Width           =   10065
         Begin VB.ComboBox cboBailFlag 
            Height          =   315
            Left            =   5760
            Style           =   2  'Dropdown List
            TabIndex        =   18
            Top             =   660
            Width           =   2295
         End
         Begin VB.CommandButton cmdClear 
            Caption         =   "ล้างเงื่อนไข"
            Height          =   375
            Left            =   8670
            TabIndex        =   13
            Top             =   690
            Width           =   1215
         End
         Begin VB.CommandButton cmdSearch 
            Caption         =   "ค้นหา"
            Height          =   375
            Left            =   8670
            TabIndex        =   12
            Top             =   270
            Width           =   1215
         End
         Begin VB.CommandButton cmdDate 
            Height          =   315
            Index           =   1
            Left            =   6900
            Style           =   1  'Graphical
            TabIndex        =   10
            TabStop         =   0   'False
            Top             =   1050
            Width           =   375
         End
         Begin VB.CommandButton cmdDate 
            Height          =   315
            Index           =   0
            Left            =   2580
            Style           =   1  'Graphical
            TabIndex        =   8
            TabStop         =   0   'False
            Top             =   1050
            Width           =   375
         End
         Begin VB.ComboBox cboBailType 
            Height          =   315
            Left            =   1470
            Style           =   2  'Dropdown List
            TabIndex        =   7
            Top             =   270
            Width           =   4365
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   315
            Index           =   0
            Left            =   1470
            TabIndex        =   9
            Top             =   1050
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
            Left            =   5760
            TabIndex        =   11
            Top             =   1050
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
            Left            =   1470
            TabIndex        =   16
            Top             =   660
            Width           =   2715
            _ExtentX        =   4789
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
         Begin VB.Label Label17 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ประเภทรายการ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   4545
            TabIndex        =   17
            Top             =   720
            Width           =   1155
         End
         Begin VB.Label Label15 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ถึงวันที่"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   5205
            TabIndex        =   6
            Top             =   1103
            Width           =   495
         End
         Begin VB.Label Label14 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "วันที่บันทึกยึดเงิน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   180
            TabIndex        =   5
            Top             =   1103
            Width           =   1230
         End
         Begin VB.Label Label13 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "เลขที่เอกสารอ้างอิง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   120
            TabIndex        =   4
            Top             =   720
            Width           =   1290
         End
         Begin VB.Label Label12 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ประเภท"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   855
            TabIndex        =   3
            Top             =   330
            Width           =   555
         End
      End
      Begin GridEX20.GridEX grdData 
         Height          =   4170
         Left            =   90
         TabIndex        =   1
         Top             =   1650
         Width           =   10065
         _ExtentX        =   17754
         _ExtentY        =   7355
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
         FormatStyle(1)  =   "frmACCS234.frx":0000
         FormatStyle(2)  =   "frmACCS234.frx":015C
         FormatStyle(3)  =   "frmACCS234.frx":020C
         FormatStyle(4)  =   "frmACCS234.frx":02C0
         FormatStyle(5)  =   "frmACCS234.frx":0398
         FormatStyle(6)  =   "frmACCS234.frx":0450
         FormatStyle(7)  =   "frmACCS234.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmACCS234.frx":0550
      End
   End
End
Attribute VB_Name = "frmACCS234"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmACCS234"
Private Const SCREEN_ID = "ACCS234"
Private Const TITLE_NAME = "ค้นหาการยึด / คืนเงินประกันสัญญา / เงินหลักประกันสู้ราคาขายทอดตลาด"


Private Enum OPT_INDEX
   CF = 0
   RP
End Enum
Private Enum COL
   CRT_BAIL_RE_DATE
   REF_DOC_NO
   BAIL_TYPE_DESC
   RCP_CRT_AMT
   CRT_AMT
   BAIL_FLAG_NAME
   REC_NAME
   REC_POS
   doc_date
   Remark
   BALANCE_AMT
   doc_no
   BAIL_TYPE
   CRT_BAIL_ID
   CRT_BAIL_RE_ID
   A3_CHEQUE_ID
   CHEQUE_NO
   CHEQUE_DATE
   PAYEE
   BOOK_BANK_NAME
   CHEQUE_AMT
   BAIL_FLAG
   CRT_SEND_FLAG
   count
End Enum
Private mLock As ClsLockUI
Private iMode As Enum_ScrMode


Private mGridEX As CGridEX
Private mArray As CgrdArray
Private mCrtlId As String
Private mOrgID As String
Private mBudgetYear As String
Private mCancel As Boolean

Private mCrtBailReDate As String
Private mCrtAmt As String
Private mRecordName As String
Private mRecordPos As String
Private mRemark As String
Private mRefDocNo As String
Private mDocDate As String
Private mDocNo As String
Private mBailTypeDest As String
Private mBalanceAmt As String
Private mRcpCrtAmt As String
Private mCrtBailId As String
Private mCrtBailReId As String
Private mBailFlag As String
Private mA3ChequeId As String
Private mChequeNo As String
Private mChequDate As String
Private mPayee As String
Private mBookBankName As String
Private mChequeAmt As String
Private mSendFlag As String

Public Property Get pRcpCrtAmt() As String
   pRcpCrtAmt = mRcpCrtAmt
End Property

Public Property Get pSendFlag() As String
   pSendFlag = mSendFlag
End Property

Public Property Get pBailFlag() As String
   pBailFlag = mBailFlag
End Property

Public Property Get pA3ChequeId() As String
   pA3ChequeId = mA3ChequeId
End Property

Public Property Get pChequeNo() As String
   pChequeNo = mChequeNo
End Property

Public Property Get pChequDate() As String
   pChequDate = mChequDate
End Property

Public Property Get pPayee() As String
   pPayee = mPayee
End Property

Public Property Get pBookBankNane() As String
   pBookBankNane = mBookBankName
End Property

Public Property Get pChequeAmt() As String
   pChequeAmt = mChequeAmt
End Property

Public Property Get pCrtBailId() As String
   pCrtBailId = mCrtBailId
End Property

Public Property Get pCrtBailReid() As String
   pCrtBailReid = mCrtBailReId
End Property

Public Property Get pCrtBailReDate() As String
   pCrtBailReDate = mCrtBailReDate
End Property

Public Property Get pCrtAm() As String
   pCrtAm = mCrtAmt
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

Public Property Get pRefDocNo() As String
   pRefDocNo = mRefDocNo
End Property

Public Property Get pDocDate() As String
   pDocDate = mDocDate
End Property

Public Property Get pDocNo() As String
   pDocNo = mDocNo
End Property

Public Property Get pBailTypeDesc() As String
   pBailTypeDesc = mBailTypeDest
End Property

Public Property Get pBalanceAmt() As String
   pBalanceAmt = mBalanceAmt
End Property

Public Property Get pCancel() As Boolean
   pCancel = mCancel
End Property

Public Property Let pBudgetYear(val As String)
   mBudgetYear = val
End Property

Public Property Let pOrgId(val As String)
   mOrgID = val
End Property

Public Property Let pCrtId(val As String)
   mCrtlId = val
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
   cboBailType.listindex = 0
   cboBailFlag.listindex = 0
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub cboBailFlag_Click()
On Error GoTo ErrHandle

   Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboBailFlag_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboBailType_Click()
On Error GoTo ErrHandle
   Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboBailType_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdClear_Click()
On Error GoTo ErrHandle
   Call ClearField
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
   
   If Not AccValidate_Lengh(txtDocNo.Text, "เลขที่เอกสารอ้างอิง", 1, 40, False) Then
      mLock.UnlockUI
      txtDocNo.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date_FromTo_Ex(mskDate(0), mskDate(1), "", "") Then
      mLock.UnlockUI
      mskDate(0).SetFocus
      GoTo BEFORE_EXIT
   End If
   ValidateData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Function A2_LstCreditorBailRefund() As Boolean
On Error GoTo ErrHandle
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim cls As clsPipeData
   Dim i As Long
   Dim RowCount As Long
   Dim pData() As String
   Dim sBailType As String
   Dim sBailFlag As String
   
''  = "ทั้งหมด"
'E = เงินประกันสัญญาขายทอดตลาดเครื่องจักร
'p = เงินประกันสัญญาขายทอดตลาดพัสดุ
'A = เงินประกันสัญยาอื่นๆ
   
   Select Case cboBailType.listindex
      Case 0: sBailType = ""
      Case 1: sBailType = "EQ"
      Case 2: sBailType = "PT"
      Case 3: sBailType = "AT"
      Case 4: sBailType = "CE"
      Case 5: sBailType = "CB"
      Case 6: sBailType = "SV"
   End Select
   
'RP = คืนเงินประกัน
'CF = ยึดเงินประกัน

   Select Case cboBailFlag.listindex
      Case 0: sBailFlag = ""
      Case 1: sBailFlag = "RP"
      Case 2: sBailFlag = "CF"
   End Select

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mOrgID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CREDITOR_ID", mCrtlId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "OUTPUT_OPTION", "L") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BAIL_FLAG", sBailFlag) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "CRT_BAIL_RE_DATE_FROM", DateDMY2YMD(mskDate(0).Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CRT_BAIL_RE_DATE_TO", DateDMY2YMD(mskDate(1).Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REF_DOC_NO", txtDocNo.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BAIL_TYPE", sBailType) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "A2_LstCreditorBailRefund", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   mArray.Clear
   RowCount = val(gSaSc.SASDGetValue(rcode, "ROW_COUNT"))
   Set cls = New clsPipeData
   If Not cls.Init(gSaSc, ColumnPipe, RowCount, COL.count, rcode) Then GoTo BEFORE_EXIT
   
   Call cls.SetValue(COL.doc_date, "DOC_DATE")
   Call cls.SetValue(COL.doc_no, "DOC_NO")
   Call cls.SetValue(COL.BAIL_TYPE, "BAIL_TYPE")
   Call cls.SetValue(COL.BAIL_TYPE_DESC, "BAIL_TYPE_DESC")
   Call cls.SetValue(COL.REF_DOC_NO, "REF_DOC_NO")
   Call cls.SetValue(COL.RCP_CRT_AMT, "RCP_CRT_AMT")
   Call cls.SetValue(COL.CRT_AMT, "CRT_AMT")
   Call cls.SetValue(COL.BALANCE_AMT, "BALANCE_AMT")
   Call cls.SetValue(COL.REC_NAME, "REC_NAME")
   Call cls.SetValue(COL.REC_POS, "REC_POS")
   Call cls.SetValue(COL.CRT_BAIL_RE_DATE, "CRT_BAIL_RE_DATE")
   Call cls.SetValue(COL.Remark, "REMARK")
   Call cls.SetValue(COL.CRT_BAIL_ID, "CRT_BAIL_ID")
   Call cls.SetValue(COL.CRT_BAIL_RE_ID, "CRT_BAIL_RE_ID")
      
   Call cls.SetValue(COL.A3_CHEQUE_ID, "A3_CHEQUE_ID")
   Call cls.SetValue(COL.CHEQUE_NO, "CHEQUE_NO")
   Call cls.SetValue(COL.CHEQUE_DATE, "CHEQUE_DATE")
   Call cls.SetValue(COL.PAYEE, "PAYEE")
   Call cls.SetValue(COL.BOOK_BANK_NAME, "BOOK_BANK_NAME")
   Call cls.SetValue(COL.CHEQUE_AMT, "CHEQUE_AMT")
   Call cls.SetValue(COL.BAIL_FLAG, "BAIL_FLAG")
   Call cls.SetValue(COL.CRT_SEND_FLAG, "CRT_SEND_FLAG")
   
   For i = 1 To RowCount
      ReDim pData(0 To COL.count) As String
      pData(COL.doc_date) = ThaiDate(cls.GetValue(COL.doc_date))
      pData(COL.doc_no) = cls.GetValue(COL.doc_no)
      pData(COL.BAIL_TYPE) = cls.GetValue(COL.BAIL_TYPE)
      pData(COL.BAIL_TYPE_DESC) = cls.GetValue(COL.BAIL_TYPE_DESC)
      pData(COL.REF_DOC_NO) = cls.GetValue(COL.REF_DOC_NO)
      pData(COL.RCP_CRT_AMT) = Format_Money(cls.GetValue(COL.RCP_CRT_AMT))
      pData(COL.CRT_AMT) = Format_Money(cls.GetValue(COL.CRT_AMT))
      pData(COL.BALANCE_AMT) = Format_Money(cls.GetValue(COL.BALANCE_AMT))
      pData(COL.REC_NAME) = cls.GetValue(COL.REC_NAME)
      pData(COL.REC_POS) = cls.GetValue(COL.REC_POS)
      pData(COL.CRT_BAIL_RE_DATE) = ThaiDate(cls.GetValue(COL.CRT_BAIL_RE_DATE))
      pData(COL.Remark) = cls.GetValue(COL.Remark)
      pData(COL.CRT_BAIL_ID) = cls.GetValue(COL.CRT_BAIL_ID)
      pData(COL.CRT_BAIL_RE_ID) = cls.GetValue(COL.CRT_BAIL_RE_ID)
      
      pData(COL.A3_CHEQUE_ID) = cls.GetValue(COL.A3_CHEQUE_ID)
      pData(COL.CHEQUE_NO) = cls.GetValue(COL.CHEQUE_NO)
      pData(COL.CHEQUE_DATE) = ThaiDate(cls.GetValue(COL.CHEQUE_DATE))
      pData(COL.PAYEE) = cls.GetValue(COL.PAYEE)
      pData(COL.BOOK_BANK_NAME) = cls.GetValue(COL.BOOK_BANK_NAME)
      pData(COL.CHEQUE_AMT) = Format_Money(cls.GetValue(COL.CHEQUE_AMT))
      pData(COL.BAIL_FLAG) = cls.GetValue(COL.BAIL_FLAG)
      pData(COL.CRT_SEND_FLAG) = cls.GetValue(COL.CRT_SEND_FLAG)
      
      If pData(COL.BAIL_FLAG) = "RP" Then
         pData(COL.BAIL_FLAG_NAME) = "คืนเงินประกัน"
      Else
         pData(COL.BAIL_FLAG_NAME) = "ยึดเงินประกัน"
      End If
      
      mArray.Add pData
   Next i
   A2_LstCreditorBailRefund = True
BEFORE_EXIT:
   mGridEX.Rebind
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "A2_LstCreditorBailRefund")
   err.Raise gErrhandler.LastErrNo, "A2_LstCreditorBailRefund", gErrhandler.LastErrMsg
End Function

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
      
   If Not ValidateData Then GoTo BEFORE_EXIT
   If Not A2_LstCreditorBailRefund Then GoTo BEFORE_EXIT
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
   
'E = เงินประกันสัญญาขายทอดตลาดเครื่องจักร
'p = เงินประกันสัญญาขายทอดตลาดพัสดุ
'A = เงินประกันสัญยาอื่นๆ
   mCancel = True
   cboBailType.Clear
   cboBailType.AddItem "ทั้งหมด"
   cboBailType.AddItem "เงินหลักประกันสู้ราคาขายทอดตลาด เครื่องจักร"
   cboBailType.AddItem "เงินหลักประกันสู้ราคาขายทอดตลาด พัสดุชำรุด"
   cboBailType.AddItem "เงินประกันสัญญาอื่นๆ"
   cboBailType.AddItem "เงินหลักประกันสู้ราคาขายทอดตลาด ครุภัณฑ์สำนักงาน"
   cboBailType.AddItem "เงินหลักประกันสู้ราคาขายทอดตลาด อาคาร / สำนักงาน"
   cboBailType.AddItem "เงินหลักประกันสู้ราคาขายทอดตลาด ครุภัณฑ์สำรวจ"
   cboBailType.listindex = 0
   
'RP = คืนเงินประกัน
'CF = ยึดเงินประกัน
   cboBailFlag.Clear
   cboBailFlag.AddItem "ทั้งหมด"
   cboBailFlag.AddItem "คืนเงินประกัน"
   cboBailFlag.AddItem "ยึดเงินประกัน"
   cboBailFlag.listindex = 0



   For i = 0 To cmdDate.count - 1
      cmdDate(i).Picture = LoadResPicture("CALENDAR", 0)
   Next i
   
   i = 0
   Call SetCtrlProperty(cboBailType, i)
   Call SetSmartTextBoxProperty(txtDocNo, i, , , 40)
   Call SetCtrlProperty(cboBailFlag, i)
   Call SetCtrlProperty(mskDate(0), i)
   Call SetCtrlProperty(cmdDate(0), i)
   Call SetCtrlProperty(mskDate(1), i)
   Call SetCtrlProperty(cmdDate(1), i)
   Call SetCtrlProperty(cmdSearch, i)
   Call SetCtrlProperty(cmdClear, i)
   Call SetCtrlProperty(grdData, i)
   Call SetCtrlProperty(cmdSelect, i)
   Call SetCtrlProperty(cmdExit, i)
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetUI")
   err.Raise gErrhandler.LastErrNo, "SetUI", gErrhandler.LastErrMsg
End Sub

Private Sub cmdOK_Click()
On Error GoTo ErrHandle
    
    Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdOK_Click")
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

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่รับเงิน", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่เอกสารอ้างอิง", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภท", 7, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เงินประกัน", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เงินที่ยึด/คืน", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทรายการ", 4, jgexAlignLeft)

   m_TotalWidth = 26

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 480)

   Call mArray.Init(COL.count)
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
   mBailFlag = mArray(Row, COL.BAIL_FLAG)
   mCrtBailReDate = mArray(Row, COL.CRT_BAIL_RE_DATE)
   mCrtAmt = mArray(Row, COL.CRT_AMT)
   mRecordName = mArray(Row, COL.REC_NAME)
   mRecordPos = mArray(Row, COL.REC_POS)
   mRemark = mArray(Row, COL.Remark)
   mRefDocNo = mArray(Row, COL.REF_DOC_NO)
   mDocDate = mArray(Row, COL.doc_date)
   mDocNo = mArray(Row, COL.doc_no)
   mRcpCrtAmt = mArray(Row, COL.RCP_CRT_AMT)
   
   mBailTypeDest = mArray(Row, COL.BAIL_TYPE_DESC)
   mBalanceAmt = mArray(Row, COL.BALANCE_AMT)
   mCrtBailId = mArray(Row, COL.CRT_BAIL_ID)
   mCrtBailReId = mArray(Row, COL.CRT_BAIL_RE_ID)
   
   mA3ChequeId = mArray(Row, COL.A3_CHEQUE_ID)
   mChequeNo = mArray(Row, COL.CHEQUE_NO)
   mChequDate = mArray(Row, COL.CHEQUE_DATE)
   mPayee = mArray(Row, COL.PAYEE)
   mBookBankName = mArray(Row, COL.BOOK_BANK_NAME)
   mChequeAmt = mArray(Row, COL.CHEQUE_AMT)
   mSendFlag = mArray(Row, COL.CRT_SEND_FLAG)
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

