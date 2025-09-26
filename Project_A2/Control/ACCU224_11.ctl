VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.UserControl ACCU224_11 
   ClientHeight    =   7770
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   13065
   LockControls    =   -1  'True
   ScaleHeight     =   7770
   ScaleWidth      =   13065
   Begin VB.Frame Frame 
      BackColor       =   &H00E8EFE0&
      Height          =   4530
      Index           =   5
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   11400
      Begin VB.Frame Frame13 
         BackColor       =   &H00E8EFE0&
         Caption         =   "รายละเอียดการชำระ"
         Height          =   3795
         Left            =   135
         TabIndex        =   20
         Top             =   180
         Width           =   7485
         Begin VB.CommandButton cmdDateBS 
            Height          =   300
            Left            =   4020
            Style           =   1  'Graphical
            TabIndex        =   35
            TabStop         =   0   'False
            Top             =   480
            Width           =   375
         End
         Begin VB.OptionButton optSeq2 
            BackColor       =   &H00E8EFE0&
            Caption         =   "งวดที่ 2"
            Height          =   196
            Left            =   3120
            TabIndex        =   33
            Top             =   1290
            Width           =   945
         End
         Begin VB.OptionButton optSeq1 
            BackColor       =   &H00E8EFE0&
            Caption         =   "งวดที่ 1"
            Height          =   196
            Left            =   2010
            TabIndex        =   32
            Top             =   1290
            Width           =   945
         End
         Begin VB.ComboBox cboBookBank 
            Height          =   315
            Left            =   2010
            Style           =   2  'Dropdown List
            TabIndex        =   30
            Top             =   840
            Width           =   5235
         End
         Begin EMS.SmartTextBox txtTotalPayAmt 
            Height          =   315
            Left            =   2010
            TabIndex        =   21
            TabStop         =   0   'False
            Top             =   1965
            Visible         =   0   'False
            Width           =   2025
            _extentx        =   3572
            _extenty        =   556
            alignment       =   1
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            enabled         =   0   'False
            maxvalue        =   0
            maxlength       =   0
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "ACCU224_11.ctx":0000
         End
         Begin EMS.SmartTextBox txtPayAmt 
            Height          =   315
            Left            =   2010
            TabIndex        =   22
            Top             =   1590
            Width           =   2025
            _extentx        =   3572
            _extenty        =   556
            alignment       =   1
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            maxvalue        =   0
            maxlength       =   0
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "ACCU224_11.ctx":002C
         End
         Begin MSMask.MaskEdBox mskDateBS 
            Height          =   300
            Left            =   2880
            TabIndex        =   36
            Top             =   480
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
         Begin VB.Label Label4 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่เงินเข้าบัญชีตาม bank statement"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   210
            TabIndex        =   34
            Top             =   510
            Width           =   2595
         End
         Begin VB.Label Label3 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "งวดที่"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   1110
            TabIndex        =   31
            Top             =   1290
            Width           =   795
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ดอกเบี้ยของบัญชีธนาคาร"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   90
            TabIndex        =   29
            Top             =   900
            Width           =   1815
         End
         Begin VB.Label lblPayment_Frame5 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "จำนวนเงินดอกเบี้ย"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Index           =   8
            Left            =   555
            TabIndex        =   26
            Top             =   1665
            Width           =   1350
         End
         Begin VB.Label lblTotal_Frame5 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "รวมทั้งสิ้น"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   222
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Index           =   2
            Left            =   1125
            TabIndex        =   25
            Top             =   2025
            Visible         =   0   'False
            Width           =   780
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "บาท"
            Height          =   195
            Index           =   12
            Left            =   4095
            TabIndex        =   24
            Top             =   1650
            Width           =   285
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "บาท"
            Height          =   195
            Index           =   14
            Left            =   4095
            TabIndex        =   23
            Top             =   2010
            Visible         =   0   'False
            Width           =   285
         End
      End
      Begin VB.Frame Frame5 
         BackColor       =   &H00E8EFE0&
         Caption         =   "ชำระด้วย"
         Height          =   3795
         Left            =   7680
         TabIndex        =   1
         Top             =   180
         Width           =   3615
         Begin VB.ComboBox cboBank 
            Height          =   315
            Left            =   1020
            Style           =   2  'Dropdown List
            TabIndex        =   6
            Top             =   1290
            Width           =   2520
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Left            =   2160
            Style           =   1  'Graphical
            TabIndex        =   5
            TabStop         =   0   'False
            Top             =   2460
            Width           =   375
         End
         Begin VB.OptionButton optCash 
            BackColor       =   &H00E8EFE0&
            Caption         =   "เงินสด"
            Height          =   255
            Left            =   90
            TabIndex        =   4
            Top             =   270
            Width           =   855
         End
         Begin VB.OptionButton optCheqe 
            BackColor       =   &H00E8EFE0&
            Caption         =   " เช็ค"
            Height          =   255
            Left            =   90
            TabIndex        =   3
            Top             =   585
            Value           =   -1  'True
            Width           =   825
         End
         Begin VB.ComboBox cboRvChequeType 
            Height          =   315
            Left            =   1020
            Style           =   2  'Dropdown List
            TabIndex        =   2
            Top             =   900
            Width           =   2175
         End
         Begin EMS.SmartTextBox txtRvChequeBrance 
            Height          =   315
            Left            =   1020
            TabIndex        =   7
            Top             =   1680
            Width           =   2490
            _extentx        =   4392
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            maxvalue        =   0
            maxlength       =   0
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "ACCU224_11.ctx":0058
         End
         Begin EMS.SmartTextBox txtRvChequeNo 
            Height          =   315
            Left            =   1020
            TabIndex        =   8
            Top             =   2070
            Width           =   2130
            _extentx        =   3757
            _extenty        =   556
            alignment       =   2
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            maxvalue        =   0
            maxlength       =   0
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "ACCU224_11.ctx":0084
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Left            =   1020
            TabIndex        =   9
            Top             =   2460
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
         Begin EMS.SmartTextBox txtTotCheque 
            Height          =   315
            Left            =   1020
            TabIndex        =   10
            TabStop         =   0   'False
            Top             =   2820
            Width           =   2130
            _extentx        =   3757
            _extenty        =   556
            alignment       =   1
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   12582912
            enabled         =   0   'False
            maxvalue        =   0
            maxlength       =   0
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "ACCU224_11.ctx":00B0
         End
         Begin EMS.SmartTextBox txtTotCash 
            Height          =   315
            Left            =   1020
            TabIndex        =   11
            TabStop         =   0   'False
            Top             =   270
            Width           =   2130
            _extentx        =   3757
            _extenty        =   556
            alignment       =   1
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   12582912
            enabled         =   0   'False
            maxvalue        =   0
            maxlength       =   0
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "ACCU224_11.ctx":00DC
         End
         Begin VB.Label lblRvChequeType 
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "ประเภทเช็ค"
            Height          =   195
            Left            =   75
            TabIndex        =   19
            Top             =   960
            Width           =   855
         End
         Begin VB.Label lblRvChequeBrance 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "สาขา"
            Height          =   195
            Left            =   600
            TabIndex        =   18
            Top             =   1740
            Width           =   330
         End
         Begin VB.Label lblRvChequeNo 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่เช็ค"
            Height          =   195
            Left            =   285
            TabIndex        =   17
            Top             =   2130
            Width           =   645
         End
         Begin VB.Label lblDate 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "ลงวันที่"
            Height          =   195
            Left            =   450
            TabIndex        =   16
            Top             =   2520
            Width           =   480
         End
         Begin VB.Label lblTotalCheque 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "จำนวนเงิน"
            Height          =   195
            Left            =   165
            TabIndex        =   15
            Top             =   2880
            Width           =   765
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "บาท"
            Height          =   195
            Index           =   1
            Left            =   3195
            TabIndex        =   14
            Top             =   2880
            Width           =   285
         End
         Begin VB.Label lblBank 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "เช็คธนาคาร"
            Height          =   195
            Left            =   105
            TabIndex        =   13
            Top             =   1350
            Width           =   825
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "บาท"
            Height          =   195
            Index           =   0
            Left            =   3195
            TabIndex        =   12
            Top             =   270
            Width           =   285
         End
      End
      Begin EMS.SmartTextBox txtDispenserName 
         Height          =   315
         Left            =   1230
         TabIndex        =   27
         Top             =   4065
         Width           =   10035
         _extentx        =   17701
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         maxvalue        =   0
         maxlength       =   0
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "ACCU224_11.ctx":0108
      End
      Begin VB.Label lblReceipt 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ได้รับเงินจาก"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Index           =   5
         Left            =   210
         TabIndex        =   28
         Top             =   4125
         Width           =   930
      End
   End
End
Attribute VB_Name = "ACCU224_11"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private mLock As ClsLockUI
Private Const MODULE_NAME = "ACCU224_11"
Private Const SCREEN_ID = "ACCU224_11"
Private Const TITLE_NAME = "ACCU224_11"
Private iMode  As Enum_ScrMode

Event InvlidPrecondition(ControlName As String)
Private mArrayBank As CgrdArray
Private mBudgetYear As String
Private mRevenueTypeId As String
Private mRefDocType As String
Private mVatFlag As Boolean
Private mOrgID As String
Private mRCode As String
Private mPayType As String
Private mSendFlag As String
Private mRcpNo As String
Private mRcpDate As String
Private mClsJourna As clsAccJournal
Private mClsRenter As clsRenter
Private mDocBudgetYear As String
Private mVatPercent As String
Private mArrayBookBank As CgrdArray
Private sBookBankId As String
Private dpsSeqNo As String

Public Property Let VatPercent(val As String)
   mVatPercent = val
End Property

Public Property Get rcpNo() As String
   rcpNo = mRcpNo
End Property

Public Property Let RcpDate(val As String)
   mRcpDate = val
End Property

Public Property Let SendFlag(val As String)
   mSendFlag = val
End Property

Public Property Let rcpNo(val As String)
   mRcpNo = val
End Property

Public Property Set ClsLockUI(val As ClsLockUI)
   Set mLock = val
End Property

Public Property Let VatFlag(val As Boolean)
   mVatFlag = val
End Property

Public Property Let budgetYear(val As String)
   mBudgetYear = val
   mDocBudgetYear = val
End Property

Public Property Let revenueTypeId(val As String)
    mRevenueTypeId = val
End Property

Public Property Get rcode() As Long
   rcode = mRCode
End Property

Public Property Get revenueTypeId() As String
   revenueTypeId = mRevenueTypeId
End Property

Private Sub EnableControl(bVal As Boolean)
On Error GoTo ErrHandle
         
   mskDateBS.Enabled = bVal
   cmdDateBS.Enabled = bVal
   txtDispenserName.Locked = Not bVal
   cboBookBank.Enabled = bVal
   txtPayAmt.Locked = Not bVal
   optSeq1.Enabled = bVal
   optSeq2.Enabled = bVal
   
   optCash.Enabled = bVal
   optCheqe.Enabled = False
   bVal = optCheqe.value And bVal
   cboRvChequeType.Enabled = False
   cboBank.Enabled = False
   txtRvChequeBrance.Locked = True
   txtRvChequeNo.Locked = True
   mskDate.Enabled = False
   cmdDate.Enabled = False
   
   If bVal = True Then
        cboBookBank.Clear
        Call LoadCboBookBank(cboBookBank, mArrayBookBank, "", , False)
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EnableCOntrol")
   err.Raise gErrhandler.LastErrNo, "EnableCOntrol", gErrhandler.LastErrMsg
End Sub

Public Function SetMode(sMode As Enum_ScrMode)
On Error GoTo ErrHandle

   iMode = sMode
   If sMode = Initial Then
      UserControl.Extender.TabStop = False
   Else
      UserControl.Extender.TabStop = True
   End If
   
   Select Case sMode
      Case Initial
         Call EnableControl(False)
         
      Case Add, edit
         
         Call EnableControl(True)
        cboBookBank.Clear
        Call LoadCboBookBank(cboBookBank, mArrayBookBank, "", , False)
        
      Case Ready
         
         Call EnableControl(False)
         
   End Select

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetMode")
   err.Raise gErrhandler.LastErrNo, "SetMode", gErrhandler.LastErrMsg
End Function

Public Function ClearField(Optional bClearHeader As Boolean = False)
On Error GoTo ErrHandle
   Dim ctrl As control
   
   
   For Each ctrl In UserControl.Controls
      Call ClearControlData(ctrl)
   Next ctrl

   optCash.value = True
   If bClearHeader Then SetDefaultControl
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function


Private Sub cboBookBank_Click()
On Error GoTo ErrHandle
   
'   sBookBankID = mArrayBookBank(cboBookBank.listindex + 1, COL_BOOK_BANK.BOOK_BANK_ID)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdAdd_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboBookBank_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   
   GoTo BEFORE_EXIT

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboBookBank_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboBookbank_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   
   GoTo BEFORE_EXIT

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboBookbank_KeyUp")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub cmdDateBS_Click()
On Error GoTo ErrHandle
   Call ClickCalendar(mskDateBS)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDateBS_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If

End Sub

Private Sub mskDate_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightMaskEdBox(mskDate)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub optCash_Click()
On Error GoTo ErrHandle
   
   Call OnOptMoneyTypeChange(iMode = Add)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "optCash_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub optCheqe_Click()
On Error GoTo ErrHandle
   Call OnOptMoneyTypeChange(iMode = Add)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "optCheqe_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub OnOptMoneyTypeChange(bVal As Boolean)
On Error GoTo ErrHandle
Dim sColor As String
   If optCash.value Then
      sColor = vbBlack
   ElseIf optCheqe.value Then
      sColor = &HFF0000
   End If
      
   lblRvChequeBrance.ForeColor = sColor
   lblDate.ForeColor = sColor
   lblRvChequeType.ForeColor = sColor
   lblBank.ForeColor = sColor
   lblRvChequeNo.ForeColor = sColor
   lblDate.ForeColor = sColor
   lblTotalCheque.ForeColor = sColor
   
   bVal = optCheqe.value And bVal
   
   cboRvChequeType.Enabled = bVal
   cboBank.Enabled = bVal
   txtRvChequeBrance.Locked = Not bVal
   txtRvChequeNo.Locked = Not bVal
   mskDate.Enabled = False
   cmdDate.Enabled = False
   mskDateBS.Enabled = bVal
   cmdDateBS.Enabled = bVal
   Call CLearCashField
   Call CLearChequeField
   Call OnMoneyChange
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OnOptMoneyTypeChange")
   err.Raise gErrhandler.LastErrNo, "OnOptMoneyTypeChange", gErrhandler.LastErrMsg
End Sub

Private Sub optSeq1_Click()
On Error GoTo ErrHandle
      If optSeq1.value = True Then
         dpsSeqNo = "1"
'      Else
         
      End If
               
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "optSeq1_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub optSeq2_Click()
On Error GoTo ErrHandle
      If optSeq2.value = True Then
         dpsSeqNo = "2"
'      Else
         
      End If
               
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "optSeq2_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPayAmt_Change()
On Error GoTo ErrHandle
   
   Call OnMoneyChange
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPayAmt_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'Private Sub txtVatAmt_Change()
'On Error GoTo ErrHandle
'   Call OnMoneyChange
'BEFORE_EXIT:
'   Exit Sub
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "txtVatAmt_Change")
'   MsgBox gErrhandler.LastErrMsg
'   If Not gErrhandler.WriteErrorStackTrace() Then
'      MsgBox gErrhandler.ErrorStack
'   End If
'End Sub


Private Sub UserControl_Initialize()
On Error GoTo ErrHandle

   Call SET_UI
   Call Init_Usercontrol_Style
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "UserControl_Initialize")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Public Sub Init_Usercontrol_Style()
On Error GoTo ErrHandle
Dim ctrl As control
   
   For Each ctrl In UserControl
      If TypeOf ctrl Is CommandButton Then
            ctrl.MousePointer = 99
            ctrl.MouseIcon = LoadResPicture(102, vbResIcon)
      End If
   Next ctrl
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Init_Usercontrol_Style")
   err.Raise gErrhandler.LastErrNo, "Init_Usercontrol_Style", gErrhandler.LastErrMsg
End Sub

Public Sub SetDefaultControl()
On Error GoTo ErrHandle
   
   cboBank.listindex = -1
   cboRvChequeType.listindex = -1
   optCash.value = True
   Call OnOptMoneyTypeChange(False)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetDefaultControl")
   err.Raise gErrhandler.LastErrNo, "SetDefaultControl", gErrhandler.LastErrMsg
End Sub

Public Sub InitControl(cbo As ComboBox, mArray As CgrdArray)
On Error GoTo ErrHandle
Dim i As Long
   cboBank.Clear
   cboBookBank.Clear
   
   Call CloneCGridArray(mArray, mArrayBank)
   Call CopyCombo(cbo, cboBank)
   
   cboRvChequeType.Clear
   cboRvChequeType.AddItem "เช็คที่สั่งจ่ายคลัง"
   cboRvChequeType.AddItem "เช็คต่างธนาคาร / สาขา"
   
'   mArrayBookBank.Clear
'   Call LoadCboBookBank(cboBookbank, mArrayBookBank, "", , False, , "Y")
'   For i = 1 To mArrayBookBank.ItemCount
'            cboBookBank.AddItem mArrayBookBank(i, COL_BOOK_BANK.BOOK_BANK_DESCRIPTION)
'   Next i
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitControl")
   err.Raise gErrhandler.LastErrNo, "InitControl", gErrhandler.LastErrMsg
End Sub

Private Sub SET_UI()
On Error GoTo ErrHandle
Dim i As Integer
   
   
   Set mArrayBank = New CgrdArray
   
   i = 0
   Call SetCtrlProperty(optCash, i)
   
   i = 0
   
   Call SetCtrlProperty(mskDateBS, i)
   Call SetCtrlProperty(cmdDateBS, i)
   Call SetCtrlProperty(cboBookBank, i)
   Call SetCtrlProperty(optSeq1, i)
   Call SetCtrlProperty(optSeq2, i)
   Call SetSmartTextBoxProperty(txtPayAmt, i, , eCurrency, 20)
    
   Call SetCtrlProperty(optCash, i)
   Call SetCtrlProperty(optCheqe, i)
   txtTotCash.TabIndex = i: i = i + 1: txtTotCash.InputStyle = eNormal: txtTotCash.alignment = vbRightJustify: txtTotCash.MaxLength = 0


   Call SetCtrlProperty(cboRvChequeType, i)
   Call SetCtrlProperty(cboBank, i)
   Call SetSmartTextBoxProperty(txtRvChequeBrance, i, , , 50)
   Call SetSmartTextBoxProperty(txtRvChequeNo, i, , eNumberOnly, 8, Align_Left)
   Call SetCtrlProperty(mskDate, i)
   Call SetCtrlProperty(cmdDate, i)
   txtTotCheque.TabIndex = i: i = i + 1: txtTotCheque.InputStyle = eNormal: txtTotCheque.alignment = vbRightJustify: txtTotCheque.MaxLength = 0
   Call SetSmartTextBoxProperty(txtDispenserName, i, , , 250)
     
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SET_UI")
   err.Raise gErrhandler.LastErrNo, "SET_UI", gErrhandler.LastErrMsg
End Sub

Public Sub UnloadControl()
On Error GoTo ErrHandle
   
   Set mLock = Nothing
   Set mArrayBank = Nothing
   Set mClsJourna = Nothing
   Set mClsRenter = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "UnloadControl")
   err.Raise gErrhandler.LastErrNo, "UnloadControl", gErrhandler.LastErrMsg
End Sub

Public Function Rebine(ByRef rcode As Long, ByRef pSASD As Long) As Boolean
On Error GoTo ErrHandle

   If Not A2_GetDepositReceipt(rcode, pSASD) Then GoTo BEFORE_EXIT
   
   Rebine = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Rebine")
   err.Raise gErrhandler.LastErrNo, "Rebine", gErrhandler.LastErrMsg
End Function


Public Function ValidateData() As Boolean
On Error GoTo ErrHandle
   
   
   cboBookBank.listindex = GetListIndexByText(cboBookBank)
   If Not AccValidate_Lengh(cboBookBank.Text, "ดอกเบี้ยของบัญชีธนาคาร", 1, 250, True) Then
         mLock.UnlockUI
         cboBookBank.SetFocus
         GoTo BEFORE_EXIT
   End If
   
   If optSeq1.value = False And optSeq2.value = False Then
      MsgBox GetMsg(Missing_Data, "งวดที่"), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date(mskDateBS.Text, "วันที่เงินเข้าบัญชีตาม bank statement", True) Then
      mLock.UnlockUI
      mskDateBS.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If StrToDbl(txtPayAmt.Text) <= 0 Then
      MsgBox GetMsg(Missing_Data, "จำนวนเงินดอกเบี้ย"), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      txtPayAmt.SetFocus
      GoTo BEFORE_EXIT
   End If
    
   If optCash.value Then GoTo NEXT_STEP
      
   If Not AccValidate_Lengh(cboRvChequeType.Text, "ประเภทเช็ค", 1, 250, True) Then
      mLock.UnlockUI
      If cboRvChequeType.Enabled Then cboRvChequeType.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   cboBank.listindex = GetListIndexByText(cboBank)
   If Not AccValidate_Lengh(cboBank.Text, "เช็คธนาคาร", 1, 250, True) Then
      mLock.UnlockUI
      cboBank.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtRvChequeBrance.Text, "สาขา", 1, 50, True) Then
      mLock.UnlockUI
      txtRvChequeBrance.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Not AccValidate_Lengh(txtRvChequeNo.Text, "เลขที่เช็ค", 7, 8, True) Then
      mLock.UnlockUI
      txtRvChequeNo.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date(mskDate.Text, "ลงวันที่", True) Then
      mLock.UnlockUI
      mskDate.SetFocus
      GoTo BEFORE_EXIT
   End If
   
NEXT_STEP:
   If Not AccValidate_Lengh(txtDispenserName.Text, "ได้รับเงินจาก", 1, 250, True) Then
      mLock.UnlockUI
      txtDispenserName.SetFocus
      GoTo BEFORE_EXIT
   End If
   ValidateData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub cmdDate_Click()
On Error GoTo ErrHandle
   Call ClickCalendar(mskDate)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDate_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub CLearCashField()
On Error GoTo ErrHandle
   txtTotCash.Text = ""
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CLearCashField")
   err.Raise gErrhandler.LastErrNo, "CLearCashField", gErrhandler.LastErrMsg
End Sub

Private Sub CLearChequeField()
On Error GoTo ErrHandle
   cboRvChequeType.listindex = -1
   cboBank.listindex = -1
   txtRvChequeBrance.Text = ""
   txtRvChequeNo.Text = ""
   mskDate.Text = ClearMskEd(mskDate)
   mskDateBS.Text = ClearMskEd(mskDateBS)
   txtTotCheque.Text = ""
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CLearChequeField")
   err.Raise gErrhandler.LastErrNo, "CLearChequeField", gErrhandler.LastErrMsg
End Sub

Private Function ShowLookUPAcc() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim sPayType As String

   If optCash.value Then
      sPayType = "CS"
   ElseIf optCheqe.value And cboRvChequeType.listindex <> 2 Then
      sPayType = "CQ"
   ElseIf optCheqe.value And cboRvChequeType.listindex = 2 Then
      sPayType = "TF"
   End If
   
   Set mClsJourna = New clsAccJournal
   
   Call mClsJourna.Initialize(A2_LstReceiptJR)
   Call mClsJourna.AddHeader(mBudgetYear, gUser.ORG_ID, mRcpDate, "", "EF18")
   
   pSASD = gSaSc.SASDAlloc
   cboBookBank.listindex = GetListIndexByText(cboBookBank)
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "LST_OPTION", "1") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REVENUE_TYPE_ID", mRevenueTypeId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DEPENSER_NAME", Trim$(txtDispenserName.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DPS_BOOK_BANK_ID", mArrayBookBank(cboBookBank.listindex + 1, COL_BOOK_BANK.BOOK_BANK_ID)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RCP_DATE", mRcpDate) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REF_DOC_DATE", DateDMY2YMD(mskDateBS.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RCP_AMT", Unformat_Money(txtTotalPayAmt.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mBudgetYear) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "PAY_TYPE", sPayType) Then GoTo BEFORE_EXIT
      
   If Not mClsJourna.AddVar_A2_LstReceiptJR(pSASD) Then GoTo BEFORE_EXIT
   
   If Not mClsJourna.ShowLookUpAccJR Then GoTo BEFORE_EXIT
   
   
   ShowLookUPAcc = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowLookUPAcc")
   err.Raise gErrhandler.LastErrNo, "ShowLookUPAcc", gErrhandler.LastErrMsg
End Function

Private Sub OnMoneyChange()
On Error GoTo ErrHandle
   
   txtTotalPayAmt.Text = Format_Money(CStr(StrToDbl(txtPayAmt.Text)))
   If optCash.value Then
      txtTotCash.Text = txtTotalPayAmt.Text
   ElseIf optCheqe.value Then
      txtTotCheque.Text = txtTotalPayAmt.Text
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OnMoneyChange")
   err.Raise gErrhandler.LastErrNo, "OnMoneyChange", gErrhandler.LastErrMsg
End Sub

Private Function AddVar_Ins(pSASD As Long) As Boolean
On Error GoTo ErrHandle
   Dim sPayType As String
   Dim sRvChequeType As String

   If optCash.value Then
      sPayType = "CS"
   ElseIf optCheqe.value And cboRvChequeType.listindex <> 2 Then
      sPayType = "CQ"
   ElseIf optCheqe.value And cboRvChequeType.listindex = 2 Then
      sPayType = "TF"
   End If

   Select Case cboRvChequeType.listindex
      Case 0: sRvChequeType = "I"
      Case 1: sRvChequeType = "O"
      Case 2: sRvChequeType = "T"
   End Select
   
   cboBank.listindex = GetListIndexByText(cboBank)
   cboBookBank.listindex = GetListIndexByText(cboBookBank)
   
   If Not SASDAddVar(gSaSc, pSASD, "REVENUE_TYPE_ID", mRevenueTypeId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_BUDGET_YEAR", mDocBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "PAY_TYPE", sPayType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RCP_AMT", Unformat_Money(txtPayAmt.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RCP_VAT_AMT", "0") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "STATUS", "Y") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "USER_NAME", gUserName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DISPENSER_NAME", Trim$(txtDispenserName.Text)) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "DPS_BOOK_BANK_ID", mArrayBookBank(cboBookBank.listindex + 1, COL_BOOK_BANK.BOOK_BANK_ID)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DPS_SEQ_NO", dpsSeqNo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "AWARE_DATE", DateDMY2YMD(mskDateBS.Text)) Then GoTo BEFORE_EXIT
   'Input Cheque
   If Not SASDAddVar(gSaSc, pSASD, "RV_CHEQUE_TYPE", sRvChequeType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RV_CHEQUE_NO", Trim$(txtRvChequeNo.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RV_CHEQUE_DATE", DateDMY2YMD(mskDate.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BANK_ID", mArrayBank(cboBank.listindex + 1, COL_BANK.C_BANK_ID)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RV_CHEQUE_BRANCE", Trim$(txtRvChequeBrance.Text)) Then GoTo BEFORE_EXIT

   If Not mClsJourna.AddVar_InsAcc(pSASD) Then GoTo BEFORE_EXIT
   
   AddVar_Ins = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddVar_Ins")
   err.Raise gErrhandler.LastErrNo, "AddVar_Ins", gErrhandler.LastErrMsg
End Function

Public Function A2_InsDepositReceipt(pSASD As Long, Optional serviceOption As String = "1") As Boolean
On Error GoTo ErrHandle
   Dim rcode As Long
   
   If serviceOption = "1" Then If Not ShowLookUPAcc Then GoTo BEFORE_EXIT
   If Not AddVar_Ins(pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", serviceOption) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A2_InsDepositReceipt", pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT
   
   If gSaSc.SASDGetValue(rcode, "CONF_FLAG") = "2" Then
      If MsgBox(gSaSc.SASDGetValue(rcode, "RET_MSG_TH"), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) <> vbYes Then GoTo BEFORE_EXIT
      A2_InsDepositReceipt = A2_InsDepositReceipt(pSASD, "2")
      GoTo BEFORE_EXIT
   End If
   If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   mRcpNo = gSaSc.SASDGetValue(rcode, "RCP_NO")
   
   A2_InsDepositReceipt = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "A2_InsDepositReceipt")
   err.Raise gErrhandler.LastErrNo, "A2_InsDepositReceipt", gErrhandler.LastErrMsg
End Function

Private Function A2_GetDepositReceipt(ByRef rcode As Long, ByRef pSASD As Long) As Boolean
On Error GoTo ErrHandle
   Dim Row As Long
   Dim rvChqType As String
   Dim sAddr As OrgAddressType
   Dim bankName As String
   Dim strBookBankFmt As String
   Dim strBookBankName As String
   Dim strBookBankNo As String
   Dim sDocOrgId As String
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CENTER", gUser.ORG_CENTER) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RCP_NO", mRcpNo) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A2_GetDepositReceipt", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   mRCode = rcode
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   mPayType = gSaSc.SASDGetValue(rcode, "PAY_TYPE")
   If mPayType = "CS" Then
      optCash.value = True
      Call CLearChequeField
   ElseIf mPayType = "CQ" Then
      optCheqe.value = True
      Call CLearCashField
   ElseIf mPayType = "TF" Then
      cboRvChequeType.Text = "เงินโอน"
      optCheqe.value = True
      Call CLearCashField
   End If
   
   sDocOrgId = gSaSc.SASDGetValue(rcode, "ORG_ID")
   
    cboBookBank.Clear
    Call LoadCboBookBank(cboBookBank, mArrayBookBank, "", sDocOrgId, False, , "Y")
   
   If gSaSc.SASDGetValue(rcode, "DPS_BOOK_BANK_ID") <> "" Then
      Row = mArrayBookBank.FindPattern(COL_BOOK_BANK.BOOK_BANK_ID, gSaSc.SASDGetValue(rcode, "DPS_BOOK_BANK_ID"))
      strBookBankName = gSaSc.SASDGetValue(rcode, "DPS_BOOK_BANK_NAME")
      strBookBankNo = gSaSc.SASDGetValue(rcode, "DPS_BOOK_BANK_NO")
      
      strBookBankFmt = strBookBankName & " " & "(" & Format_BookBankNo(IIf(strBookBankNo = "", "", strBookBankNo)) & ")"
      
      cboBookBank.Text = strBookBankFmt
      cboBookBank.listindex = GetListIndexByText(cboBookBank)
   Else
      cboBookBank.listindex = -1
   End If
   
   dpsSeqNo = gSaSc.SASDGetValue(rcode, "DPS_SEQ_NO")
   If dpsSeqNo = "1" Then
      optSeq1.value = True
      optSeq2.value = False
   Else
      optSeq1.value = False
      optSeq2.value = True
   End If
      
   txtPayAmt.Text = Format_Money(gSaSc.SASDGetValue(rcode, "RCP_AMT"))
   
   txtRvChequeNo.Text = gSaSc.SASDGetValue(rcode, "RV_CHEQUE_NO")
   mskDate.Text = IIf(gSaSc.SASDGetValue(rcode, "RV_CHEQUE_DATE") <> "", ThaiDate(gSaSc.SASDGetValue(rcode, "RV_CHEQUE_DATE")), gConstMskDate)
   mskDateBS.Text = ThaiDate(gSaSc.SASDGetValue(rcode, "AWARE_DATE"))
   bankName = gSaSc.SASDGetValue(rcode, "BANK_NAME")
   If bankName <> "" Then cboBank.Text = bankName
   cboBank.tag = gSaSc.SASDGetValue(rcode, "BANK_ID")
   txtRvChequeBrance.Text = gSaSc.SASDGetValue(rcode, "RV_CHEQUE_BRANCH")
   rvChqType = gSaSc.SASDGetValue(rcode, "RV_CHEQUE_TYPE")
      
   If rvChqType = "I" Then
      cboRvChequeType.Text = "เช็คที่สั่งจ่ายคลัง"
   ElseIf rvChqType = "O" Then
      cboRvChequeType.Text = "เช็คต่างธนาคาร / สาขา"
   ElseIf rvChqType = "T" Then
      cboRvChequeType.Text = "เงินโอน"
   End If
   txtDispenserName.Text = gSaSc.SASDGetValue(rcode, "DISPENSER_NAME")
        
   Call OnMoneyChange
   A2_GetDepositReceipt = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "A2_GetDepositReceipt")
   err.Raise gErrhandler.LastErrNo, "A2_GetDepositReceipt", gErrhandler.LastErrMsg
End Function


