VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.UserControl ACCU224_6 
   BackStyle       =   0  'Transparent
   ClientHeight    =   6450
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   12630
   LockControls    =   -1  'True
   ScaleHeight     =   6450
   ScaleWidth      =   12630
   Begin VB.Frame Frame 
      BackColor       =   &H00E8EFE0&
      Height          =   4530
      Index           =   2
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   11490
      Begin VB.Frame Frame5 
         BackColor       =   &H00E8EFE0&
         Caption         =   "ชำระด้วย"
         Height          =   3705
         Left            =   7710
         TabIndex        =   18
         Top             =   180
         Width           =   3585
         Begin VB.ComboBox cboBank 
            Height          =   315
            Left            =   1020
            Style           =   2  'Dropdown List
            TabIndex        =   23
            Top             =   1290
            Width           =   2490
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Left            =   2190
            Style           =   1  'Graphical
            TabIndex        =   22
            TabStop         =   0   'False
            Top             =   2430
            Width           =   375
         End
         Begin VB.OptionButton optCash 
            BackColor       =   &H00E8EFE0&
            Caption         =   "เงินสด"
            Height          =   255
            Left            =   90
            TabIndex        =   21
            Top             =   270
            Width           =   855
         End
         Begin VB.OptionButton optCheqe 
            BackColor       =   &H00E8EFE0&
            Caption         =   " เช็ค"
            Height          =   255
            Left            =   90
            TabIndex        =   20
            Top             =   585
            Value           =   -1  'True
            Width           =   825
         End
         Begin VB.ComboBox cboRvChequeType 
            Height          =   315
            Left            =   1020
            Style           =   2  'Dropdown List
            TabIndex        =   19
            Top             =   900
            Width           =   2175
         End
         Begin EMS.SmartTextBox txtRvChequeBrance 
            Height          =   315
            Left            =   1020
            TabIndex        =   24
            Top             =   1650
            Width           =   2460
            _ExtentX        =   4339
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
         Begin EMS.SmartTextBox txtRvChequeNo 
            Height          =   315
            Left            =   1020
            TabIndex        =   25
            Top             =   2040
            Width           =   2130
            _ExtentX        =   3757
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
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Left            =   1020
            TabIndex        =   26
            Top             =   2430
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
            TabIndex        =   27
            TabStop         =   0   'False
            Top             =   2790
            Width           =   2130
            _ExtentX        =   3757
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   12582912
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
               Size            =   9.75
               Charset         =   222
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin EMS.SmartTextBox txtTotCash 
            Height          =   315
            Left            =   1020
            TabIndex        =   28
            TabStop         =   0   'False
            Top             =   270
            Width           =   2130
            _ExtentX        =   3757
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   12582912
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
               Size            =   9.75
               Charset         =   222
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin VB.Label lblRvChequeType 
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "ประเภทเช็ค"
            Height          =   195
            Left            =   75
            TabIndex        =   36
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
            TabIndex        =   35
            Top             =   1710
            Width           =   330
         End
         Begin VB.Label lblRvChequeNo 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่เช็ค"
            Height          =   195
            Left            =   285
            TabIndex        =   34
            Top             =   2100
            Width           =   645
         End
         Begin VB.Label lblDate 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "ลงวันที่"
            Height          =   195
            Left            =   450
            TabIndex        =   33
            Top             =   2483
            Width           =   480
         End
         Begin VB.Label lblTotalCheque 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "จำนวนเงิน"
            Height          =   195
            Left            =   165
            TabIndex        =   32
            Top             =   2850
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
            TabIndex        =   31
            Top             =   2850
            Width           =   285
         End
         Begin VB.Label lblBank 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "เช็คธนาคาร"
            Height          =   195
            Left            =   105
            TabIndex        =   30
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
            TabIndex        =   29
            Top             =   330
            Width           =   285
         End
      End
      Begin VB.Frame fra 
         BackColor       =   &H00E8EFE0&
         Caption         =   "รายละเอียดการชำระ"
         Height          =   3700
         Left            =   120
         TabIndex        =   1
         Top             =   180
         Width           =   7545
         Begin EMS.ComboSelect cboCreditorName 
            Height          =   315
            Left            =   1905
            TabIndex        =   37
            Top             =   1105
            Width           =   3795
            _ExtentX        =   6694
            _ExtentY        =   556
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   222
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin VB.CommandButton cmdBailDocDate 
            Enabled         =   0   'False
            Height          =   300
            Left            =   3040
            Style           =   1  'Graphical
            TabIndex        =   4
            TabStop         =   0   'False
            Top             =   720
            Width           =   375
         End
         Begin VB.CommandButton cmdAddCreditor 
            Caption         =   "เพิ่มชื่อผู้ประกัน"
            Height          =   340
            Left            =   5805
            TabIndex        =   3
            TabStop         =   0   'False
            Top             =   1080
            Width           =   1425
         End
         Begin VB.CommandButton cmdBailDocNO 
            Caption         =   "..."
            Height          =   320
            Left            =   4260
            TabIndex        =   2
            Top             =   360
            Width           =   375
         End
         Begin EMS.SmartTextBox txtCreditorAddr 
            Height          =   735
            Left            =   1905
            TabIndex        =   5
            TabStop         =   0   'False
            Top             =   1500
            Width           =   5325
            _ExtentX        =   9393
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            MaxValue        =   0
            MaxLength       =   0
            MultiLine       =   -1  'True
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
         Begin EMS.SmartTextBox txtBailDocNo 
            Height          =   315
            Left            =   1905
            TabIndex        =   6
            Top             =   360
            Width           =   2325
            _ExtentX        =   4101
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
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
         Begin EMS.SmartTextBox txtRemark 
            Height          =   630
            Left            =   1905
            TabIndex        =   7
            Top             =   2670
            Width           =   5325
            _ExtentX        =   9393
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   0
            MultiLine       =   -1  'True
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
         Begin EMS.SmartTextBox txtPayAmt 
            Height          =   315
            Left            =   1905
            TabIndex        =   8
            TabStop         =   0   'False
            Top             =   2300
            Width           =   1995
            _ExtentX        =   3519
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
            Id              =   ""
            FixLength       =   0
            BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   222
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin MSMask.MaskEdBox mskBailDocDate 
            Height          =   315
            Left            =   1905
            TabIndex        =   9
            Top             =   720
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            AllowPrompt     =   -1  'True
            Enabled         =   0   'False
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtDocBgYear 
            Height          =   315
            Left            =   6435
            TabIndex        =   38
            TabStop         =   0   'False
            Top             =   2300
            Width           =   795
            _ExtentX        =   1402
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
            Id              =   ""
            FixLength       =   0
            BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   222
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin EMS.SmartTextBox txtDohNo 
            Height          =   315
            Left            =   5715
            TabIndex        =   40
            TabStop         =   0   'False
            Top             =   720
            Width           =   1515
            _ExtentX        =   2672
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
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
         Begin VB.Label lblDohNo 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเลขเครื่องจักรกล"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   4065
            TabIndex        =   41
            Top             =   780
            Width           =   1560
         End
         Begin VB.Label lblDocBgYear 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "ปีงบประมาณที่ประกาศขาย"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   222
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   4360
            TabIndex        =   39
            Top             =   2355
            Width           =   1980
         End
         Begin VB.Label lblTotal_Frame2 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเหตุ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1140
            TabIndex        =   15
            Top             =   2670
            Width           =   675
         End
         Begin VB.Label lblPayment_Frame2 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "จำนวนเงินหลักประกัน"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   255
            TabIndex        =   14
            Top             =   2360
            Width           =   1560
         End
         Begin VB.Label lblAddress_Frame2 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "ที่อยู่ผู้ประกัน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   915
            TabIndex        =   13
            Top             =   1500
            Width           =   900
         End
         Begin VB.Label lblDate_Frame2 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "ลงวันที่"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   1335
            TabIndex        =   12
            Top             =   780
            Width           =   480
         End
         Begin VB.Label lblInvoice_Frame2 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "สัญญา / ประกาศเลขที่"
            ForeColor       =   &H000000FF&
            Height          =   195
            Left            =   285
            TabIndex        =   11
            Top             =   420
            Width           =   1530
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "ชื่อผู้ประกัน"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   1020
            TabIndex        =   10
            Top             =   1165
            Width           =   795
         End
      End
      Begin EMS.SmartTextBox txtDispenserName 
         Height          =   315
         Left            =   1260
         TabIndex        =   16
         Top             =   4035
         Width           =   9735
         _ExtentX        =   17171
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
      Begin VB.Label lblReceipt 
         AutoSize        =   -1  'True
         BackColor       =   &H80000018&
         BackStyle       =   0  'Transparent
         Caption         =   "ได้รับเงินจาก"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Index           =   2
         Left            =   270
         TabIndex        =   17
         Top             =   4095
         Width           =   930
      End
   End
End
Attribute VB_Name = "ACCU224_6"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private mLock As ClsLockUI
Private Const MODULE_NAME = "ACCU224_5"
Private Const SCREEN_ID = "ACCU224_5"
Private Const TITLE_NAME = "ACCU224_5"
Private iMode  As Enum_ScrMode

Event InvlidPrecondition(ControlName As String)
Private mCreditor() As CreditorType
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
Private mBailType As String
Private sOffOrCut As String
Private mDohId As String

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
    
    Select Case mRevenueTypeId
      Case "8": mBailType = "EQ"
      Case "9": mBailType = "PT"
      Case "10": mBailType = "AT"
      Case "17": mBailType = "CE"
      Case "18": mBailType = "CB"
      Case "23": mBailType = "SV"
    End Select
    
End Property

Public Property Get rcode() As Long
   rcode = mRCode
End Property

Public Property Get revenueTypeId() As String
   revenueTypeId = mRevenueTypeId
End Property

Private Sub EnableControl(bVal As Boolean)
On Error GoTo ErrHandle
         
   txtBailDocNo.Locked = Not bVal
   cmdBailDocNO.Enabled = bVal And (mBailType <> "AT")
   mskBailDocDate.Enabled = bVal And (mBailType = "AT")
   cmdBailDocDate.Enabled = bVal And (mBailType = "AT")
   cmdBailDocDate.Visible = (mBailType = "AT")
   cmdAddCreditor.Enabled = bVal
   cboCreditorName.Enabled = bVal
   txtPayAmt.Enabled = bVal And (mBailType = "AT")
   txtRemark.Locked = Not bVal
   
   
   txtDispenserName.Locked = Not bVal
   optCash.Enabled = bVal
   optCheqe.Enabled = bVal
   bVal = optCheqe.value And bVal
   cboRvChequeType.Enabled = bVal
   cboBank.Enabled = bVal
   txtRvChequeBrance.Locked = Not bVal
   txtRvChequeNo.Locked = Not bVal
   mskDate.Enabled = bVal
   cmdDate.Enabled = bVal
   
   If mBailType <> "AT" Then
        lblDocBgYear.Visible = True
        txtDocBgYear.Visible = True
   Else
        lblDocBgYear.Visible = False
        txtDocBgYear.Visible = False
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

      Case Ready
         Call EnableControl(False)
         
   End Select

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetMode")
   err.Raise gErrhandler.LastErrNo, "SetMode", gErrhandler.LastErrMsg
End Function

Public Function ClearField(Optional bClearHeader As Boolean = False, Optional sRevenueTypeID As String = "")
On Error GoTo ErrHandle
   Dim ctrl As control
   
   
   For Each ctrl In UserControl.Controls
      If ctrl.name = txtBailDocNo.name Then
         If bClearHeader Then Call ClearControlData(ctrl)
      Else
         Call ClearControlData(ctrl)
      End If
   Next ctrl
   txtBailDocNo.tag = ""
   optCash.value = True
   
   If sRevenueTypeID = "8" Or sRevenueTypeID = "17" Or sRevenueTypeID = "18" Or sRevenueTypeID = "23" Then
      txtBailDocNo.Enabled = False
      lblInvoice_Frame2.ForeColor = CONST_TEXT_BLUE
   Else
      txtBailDocNo.Enabled = True
      lblInvoice_Frame2.ForeColor = CONST_TEXT_RED
   End If
         
   If sRevenueTypeID = "8" Then
      lblDohNo.Visible = True
      txtDohNo.Visible = True
   Else
      lblDohNo.Visible = False
      txtDohNo.Visible = False
   End If
   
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

Private Sub cboCreditorName_Change()
On Error GoTo ErrHandle
   If cboCreditorName.listindex >= 0 Then
      txtCreditorAddr.Text = mCreditor(cboCreditorName.listindex).ADdress
      cboCreditorName.tag = mCreditor(cboCreditorName.listindex).id
   Else
      txtCreditorAddr.Text = ""
      cboCreditorName.tag = ""
   End If
   
   txtDispenserName.Text = cboCreditorName.Text
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboCreditorName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboCreditorName_Click()
On Error GoTo ErrHandle
   If cboCreditorName.listindex < 0 Then
      txtCreditorAddr.Text = ""
      cboCreditorName.tag = ""
      GoTo BEFORE_EXIT
   End If
   
   txtCreditorAddr.Text = mCreditor(cboCreditorName.listindex).ADdress
   cboCreditorName.tag = mCreditor(cboCreditorName.listindex).id
   txtDispenserName.Text = cboCreditorName.Text
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboCreditorName_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdAddCreditor_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim frm As frmACCS224_6
   Set frm = New frmACCS224_6
   
   If (mBailType = "CE" And sOffOrCut = "A4") Or mBailType = "CB" Or (mBailType = "SV" And sOffOrCut = "A4") Then
      frm.pCreditorName = cboCreditorName.Text
   End If
   
   frm.Show vbModal
   
   If Not frm.pSave Then GoTo BEFORE_EXIT
   
   Call A2_LstCreditorCbo

   cboCreditorName.Text = frm.pCreditorName
   cboCreditorName.tag = frm.pCreditorId
   
BEFORE_EXIT:
   Set frmACCS224_6 = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   Set frmACCS224_6 = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAddCreditor_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdBailDocDate_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Call ClickCalendar(mskBailDocDate)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdBailDocDate_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub OnDocNoChange()
On Error GoTo ErrHandle
   txtBailDocNo.tag = ""
   txtDohNo.tag = ""
   mskBailDocDate.Text = ClearMskEd(mskBailDocDate)
   If mBailType <> "AT" Then
        txtPayAmt.Text = ""
        txtDocBgYear.Text = ""
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OnDocNoChange")
   err.Raise gErrhandler.LastErrNo, "OnDocNoChange", gErrhandler.LastErrMsg
End Sub

Private Sub cmdBailDocNO_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim frm As frmACCS224_6s
   Set frm = New frmACCS224_6s
   
   frm.pBailType = mBailType
   frm.pBudgetYear = mBudgetYear
   
   frm.Show vbModal
   
   If frm.pCancel Then GoTo BEFORE_EXIT
   
   sOffOrCut = ""
   txtBailDocNo.Text = frm.pDocNo
   If mBailType = "EQ" Then
      txtBailDocNo.tag = frm.pDisposalId
      If frm.pDohID = "" Then
        lblDohNo.Visible = False
        txtDohNo.Visible = False
        txtDohNo.Text = ""
        txtDohNo.tag = ""
        mDohId = ""
      Else
         lblDohNo.Visible = True
         txtDohNo.Visible = True
         txtDohNo.Text = frm.pDocNo
         mDohId = frm.pDohID
         txtDohNo.tag = mDohId
      End If
      
   ElseIf mBailType = "PT" Then
      txtBailDocNo.tag = frm.pPartDisposalId
   ElseIf mBailType = "CE" Then
      If frm.pOffDisposalId <> "" Then
         sOffOrCut = "E13"
         txtBailDocNo.tag = frm.pOffDisposalId
      Else
         sOffOrCut = "A4"
         txtBailDocNo.tag = frm.pCutOffEqDocId
      End If
   ElseIf mBailType = "CB" Then
      txtBailDocNo.tag = frm.pCutBuildDocId
   ElseIf mBailType = "SV" Then
        If frm.pSurveyDisposalId <> "" Then
         sOffOrCut = "E13"
         txtBailDocNo.tag = frm.pSurveyDisposalId
      Else
         sOffOrCut = "A4"
         txtBailDocNo.tag = frm.pCutSurveyDocId
      End If
   End If
      
   Call A2_LstDisposalDoc

BEFORE_EXIT:
   Set frm = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   Set frm = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdBailDocNO_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskBailDocDate_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskDate)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskBailDocDate_GotFocus")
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
   mskDate.Enabled = bVal
   cmdDate.Enabled = bVal
   Call CLearCashField
   Call CLearChequeField
   Call OnMoneyChange
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OnOptMoneyTypeChange")
   err.Raise gErrhandler.LastErrNo, "OnOptMoneyTypeChange", gErrhandler.LastErrMsg
End Sub

Private Sub txtBailDocNo_Change()
On Error GoTo ErrHandle
   Call OnDocNoChange
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtBailDocNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtBailDocNo_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If KeyAscii <> vbKeyReturn Or mBailType = "AT" Then GoTo BEFORE_EXIT
   
   If Not AccValidate_Lengh(txtBailDocNo.Text, lblInvoice_Frame2.Caption, 1, 40, True) Then
      mLock.UnlockUI
      If ChkSetFocus(txtBailDocNo) Then txtBailDocNo.SetFocus
      GoTo BEFORE_EXIT
   End If
   
      
   Call A2_LstDisposalDoc
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtBailDocNo_KeyPress")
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
      
   Call CloneCGridArray(mArray, mArrayBank)
   Call CopyCombo(cbo, cboBank)
   Call A2_LstCreditorCbo
   
   cboRvChequeType.Clear
   cboRvChequeType.AddItem "เช็คที่สั่งจ่ายคลัง"
   cboRvChequeType.AddItem "เช็คต่างธนาคาร / สาขา"
   
   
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
   Call SetCtrlProperty(cmdBailDocNO, i)
   
   i = 0
   Call SetSmartTextBoxProperty(txtBailDocNo, i, , , 40)
   Call SetCtrlProperty(cmdBailDocNO, i)
   Call SetCtrlProperty(mskBailDocDate, i)
   Call SetCtrlProperty(cmdBailDocDate, i)
   Call SetCtrlProperty(cboCreditorName, i)
   Call SetCtrlProperty(cmdAddCreditor, i)
   Call SetSmartTextBoxProperty(txtCreditorAddr, i, True, , 250)
   Call SetSmartTextBoxProperty(txtPayAmt, i, True, eCurrency)
   Call SetSmartTextBoxProperty(txtRemark, i, , , 250)
   
   
   Call SetCtrlProperty(optCash, i)
   Call SetCtrlProperty(optCheqe, i)
   txtTotCash.tabIndex = i: i = i + 1: txtTotCash.InputStyle = eNormal: txtTotCash.alignment = vbRightJustify: txtTotCash.MaxLength = 0

   Call SetCtrlProperty(cboRvChequeType, i)
   Call SetCtrlProperty(cboBank, i)
   Call SetSmartTextBoxProperty(txtRvChequeBrance, i, , , 50)
   Call SetSmartTextBoxProperty(txtRvChequeNo, i, , eNumberOnly, 8, Align_Left)
   Call SetCtrlProperty(mskDate, i)
   Call SetCtrlProperty(cmdDate, i)
   txtTotCheque.tabIndex = i: i = i + 1: txtTotCheque.InputStyle = eNormal: txtTotCheque.alignment = vbRightJustify: txtTotCheque.MaxLength = 0
   Call SetSmartTextBoxProperty(txtDispenserName, i, , , 250)
   
   If mRevenueTypeId = "17" Or mRevenueTypeId = "18" Then
      txtBailDocNo.Enabled = False
      lblInvoice_Frame2.ForeColor = CONST_TEXT_BLUE
   Else
      txtBailDocNo.Enabled = True
      lblInvoice_Frame2.ForeColor = CONST_TEXT_RED
   End If
     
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

   If Not A2_GetBailReceipt(rcode, pSASD) Then GoTo BEFORE_EXIT
   
   Rebine = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Rebine")
   err.Raise gErrhandler.LastErrNo, "Rebine", gErrhandler.LastErrMsg
End Function

Public Function ValidateData() As Boolean
On Error GoTo ErrHandle
   Dim errType As Enum_ErrorType
   
   
   If Not AccValidate_Lengh(Trim$(txtBailDocNo.Text), lblInvoice_Frame2.Caption, 1, 40, True) Then
      mLock.UnlockUI
      If ChkSetFocus(txtBailDocNo) Then txtBailDocNo.SetFocus
      GoTo BEFORE_EXIT
   End If
     
   If txtBailDocNo.tag = "" And mBailType <> "AT" Then
      If Not A2_LstDisposalDoc Then
      mLock.UnlockUI
      If ChkSetFocus(txtBailDocNo) Then txtBailDocNo.SetFocus
      GoTo BEFORE_EXIT
      End If
   End If
   
   If Not AccValidate_Date(mskBailDocDate.Text, "ลงวันที่(สัญญา / ประกาศเลขที่)", True) Then
      mLock.UnlockUI
      If ChkSetFocus(mskBailDocDate) Then mskBailDocDate.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date_Compare(ThaiDate(mRcpDate), mskBailDocDate.Text, "วันที่(ใบเสร็จ) ", "ลงวันที่(สัญญา / ประกาศเลขที่)", DATECMP_LESSER) Then
      RaiseEvent InvlidPrecondition("mskDate")
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(Trim$(cboCreditorName.Text), "ชื่อผู้ประกัน", 1, 100, True) Then
      mLock.UnlockUI
      cboCreditorName.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If StrToDbl(txtPayAmt.Text) <= 0 Then
      MsgBox GetMsg(Missing_Data, "จำนวนเงินหลักประกัน"), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If ChkSetFocus(txtPayAmt) Then txtPayAmt.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(Trim$(txtRemark.Text), "หมายเหตุ", 1, 250) Then
      mLock.UnlockUI
      txtRemark.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If mBailType = "CE" Or mBailType = "CB" Or mBailType = "SV" Then
      If cboCreditorName.tag = "" Then
         MsgBox "ชื่อผู้ประกันไม่อยู่ในทะเบียน กรุณาเพิ่มชื่อผู้ประกัน", vbExclamation, MSG_TITLE_EXCLAMATION
         mLock.UnlockUI
         If cmdAddCreditor.Visible And cmdAddCreditor.Enabled Then
            cmdAddCreditor.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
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
   txtTotCheque.Text = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CLearChequeField")
   err.Raise gErrhandler.LastErrNo, "CLearChequeField", gErrhandler.LastErrMsg
End Sub

Private Function ShowLookUpAcc() As Boolean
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
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "LST_OPTION", "1") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOH_ID", mDohId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REVENUE_TYPE_ID", mRevenueTypeId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DEPENSER_NAME", Trim$(txtDispenserName.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REF_DOC_NO", Trim$(txtBailDocNo.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RCP_DATE", mRcpDate) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RCP_AMT", Unformat_Money(txtPayAmt.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mBudgetYear) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "PAY_TYPE", sPayType) Then GoTo BEFORE_EXIT
      
   If Trim$(mskBailDocDate.Text) <> gConstMskDate Then
      If Not SASDAddVar(gSaSc, pSASD, "REF_DOC_DATE", DateDMY2YMD(Trim$(mskBailDocDate.Text))) Then GoTo BEFORE_EXIT
   End If
      
   If Not mClsJourna.AddVar_A2_LstReceiptJR(pSASD) Then GoTo BEFORE_EXIT
   
   If Not mClsJourna.ShowLookUpAccJR Then GoTo BEFORE_EXIT
   
   
   ShowLookUpAcc = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowLookUPAcc")
   err.Raise gErrhandler.LastErrNo, "ShowLookUPAcc", gErrhandler.LastErrMsg
End Function

Private Sub OnMoneyChange()
On Error GoTo ErrHandle
   
   'txtTotalPayAmt.Text = Format_Money(CStr(StrToDbl(txtPayAmt.Text) + StrToDbl(txtVatAmt.Text)))
   If optCash.value Then
      txtTotCash.Text = txtPayAmt.Text
   ElseIf optCheqe.value Then
      txtTotCheque.Text = txtPayAmt.Text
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
   
   If Not SASDAddVar(gSaSc, pSASD, "REVENUE_TYPE_ID", mRevenueTypeId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_BUDGET_YEAR", mDocBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "PAY_TYPE", sPayType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RCP_AMT", Unformat_Money(txtPayAmt.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RCP_VAT_AMT", Unformat_Money("0.00")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "STATUS", "Y") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "USER_NAME", gUserName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DISPENSER_NAME", Trim$(txtDispenserName.Text)) Then GoTo BEFORE_EXIT

   'Input Cheque
   If Not SASDAddVar(gSaSc, pSASD, "RV_CHEQUE_TYPE", sRvChequeType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RV_CHEQUE_NO", Trim$(txtRvChequeNo.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RV_CHEQUE_DATE", DateDMY2YMD(mskDate.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BANK_ID", mArrayBank(cboBank.listindex + 1, COL_BANK.C_BANK_ID)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RV_CHEQUE_BRANCE", Trim$(txtRvChequeBrance.Text)) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "BAIL_TYPE", mBailType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CREDITOR_ID", mCreditor(cboCreditorName.listindex).id) Then GoTo BEFORE_EXIT
   
   If mBailType = "EQ" Then
      If Not SASDAddVar(gSaSc, pSASD, "DISPOSAL_ID", txtBailDocNo.tag) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "DOH_ID", txtDohNo.tag) Then GoTo BEFORE_EXIT
   ElseIf mBailType = "PT" Then
      If Not SASDAddVar(gSaSc, pSASD, "PART_DISPOSAL_ID", txtBailDocNo.tag) Then GoTo BEFORE_EXIT
   ElseIf mBailType = "CE" Then
      If sOffOrCut = "A4" Then
        If Not SASDAddVar(gSaSc, pSASD, "CUT_OFF_EQ_DOC_ID", txtBailDocNo.tag) Then GoTo BEFORE_EXIT
      ElseIf sOffOrCut = "E13" Then
         If Not SASDAddVar(gSaSc, pSASD, "OFF_DISPOSAL_ID", txtBailDocNo.tag) Then GoTo BEFORE_EXIT
      End If
   ElseIf mBailType = "CB" Then
      If Not SASDAddVar(gSaSc, pSASD, "CUT_BUILD_DOC_ID", txtBailDocNo.tag) Then GoTo BEFORE_EXIT
   ElseIf mBailType = "SV" Then
      If sOffOrCut = "A4" Then
         If Not SASDAddVar(gSaSc, pSASD, "CUT_SURVEY_DOC_ID", txtBailDocNo.tag) Then GoTo BEFORE_EXIT
      ElseIf sOffOrCut = "E13" Then
         If Not SASDAddVar(gSaSc, pSASD, "SURVEY_DISPOSAL_ID", txtBailDocNo.tag) Then GoTo BEFORE_EXIT
      End If
   End If
   
   If Not SASDAddVar(gSaSc, pSASD, "BAIL_DOC_NO", txtBailDocNo.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BAIL_DOC_DATE", DateDMY2YMD(mskBailDocDate.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REMARK", txtRemark.Text) Then GoTo BEFORE_EXIT

   If Not mClsJourna.AddVar_InsAcc(pSASD) Then GoTo BEFORE_EXIT
   
   AddVar_Ins = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddVar_Ins")
   err.Raise gErrhandler.LastErrNo, "AddVar_Ins", gErrhandler.LastErrMsg
End Function

Public Function A2_InsBailReceipt(pSASD As Long) As Boolean
On Error GoTo ErrHandle
   Dim rcode As Long
   
   If Not ShowLookUpAcc Then GoTo BEFORE_EXIT
   If Not AddVar_Ins(pSASD) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A2_InsBailReceipt", pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   mRcpNo = gSaSc.SASDGetValue(rcode, "RCP_NO")
   
   A2_InsBailReceipt = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "A2_InsBailReceipt")
   err.Raise gErrhandler.LastErrNo, "A2_InsBailReceipt", gErrhandler.LastErrMsg
End Function

Private Function A2_LstCreditorCbo() As Boolean
On Error GoTo ErrHandle
   
   txtCreditorAddr.Text = ""
   Call LoadCboSelectCreditorName(cboCreditorName, mCreditor, , False)
   
A2_LstCreditorCbo = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "A2_LstCreditorCbo")
   err.Raise gErrhandler.LastErrNo, "A2_LstCreditorCbo", gErrhandler.LastErrMsg
End Function

Private Function A2_GetBailReceipt(ByRef rcode As Long, ByRef pSASD As Long) As Boolean
On Error GoTo ErrHandle
   Dim Row As Long
   Dim rvChqType As String
   Dim sAddr As OrgAddressType
   Dim bankName As String
   Dim gOffDisposalId As String
   Dim gSurveyDisposalId As String
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CENTER", gUser.ORG_CENTER) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RCP_NO", mRcpNo) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A2_GetBailReceipt", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   mRCode = rcode
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   sOffOrCut = ""
   mBailType = gSaSc.SASDGetValue(rcode, "BAIL_TYPE")
   txtBailDocNo.Text = gSaSc.SASDGetValue(rcode, "BAIL_DOC_NO")
   If mBailType = "EQ" Then
      txtBailDocNo.tag = gSaSc.SASDGetValue(rcode, "DISPOSAL_ID")
      txtDohNo.Text = Format_Machine(gSaSc.SASDGetValue(rcode, "DOH_NO"))
      txtDohNo.tag = gSaSc.SASDGetValue(rcode, "DOH_ID")
      If txtDohNo.tag = "" Then
         lblDohNo.Visible = False
         txtDohNo.Visible = False
      Else
         lblDohNo.Visible = True
         txtDohNo.Visible = True
      End If
      
   ElseIf mBailType = "PT" Then
      txtBailDocNo.tag = gSaSc.SASDGetValue(rcode, "PART_DISPOSAL_ID")
   ElseIf mBailType = "CE" Then
      gOffDisposalId = gSaSc.SASDGetValue(rcode, "OFF_DISPOSAL_ID")
      If gOffDisposalId <> "" Then
         sOffOrCut = "E13"
         txtBailDocNo.tag = gOffDisposalId
      Else
         sOffOrCut = "A4"
         txtBailDocNo.tag = gSaSc.SASDGetValue(rcode, "CUT_OFF_EQ_DOC_ID")
      End If
   ElseIf mBailType = "CB" Then
      txtBailDocNo.tag = gSaSc.SASDGetValue(rcode, "CUT_BUILD_DOC_ID")
      
    ElseIf mBailType = "SV" Then
      gSurveyDisposalId = gSaSc.SASDGetValue(rcode, "SURVEY_DISPOSAL_ID")
      If gSurveyDisposalId <> "" Then
         sOffOrCut = "E13"
         txtBailDocNo.tag = gSurveyDisposalId
      Else
         sOffOrCut = "A4"
         txtBailDocNo.tag = gSaSc.SASDGetValue(rcode, "CUT_SURVEY_DOC_ID")
      End If
   End If
   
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
   
   cboCreditorName.Text = gSaSc.SASDGetValue(rcode, "CREDITOR_NAME")
   txtCreditorAddr.Text = gSaSc.SASDGetValue(rcode, "CREDITOR_ADDR")
   'cboCreditorName.Text = gSaSc.SASDGetValue(rcode, "DOC_BUDGET_YEAR")
   mskBailDocDate.Text = ThaiDate(gSaSc.SASDGetValue(rcode, "BAIL_DOC_DATE"))
   txtRemark.Text = gSaSc.SASDGetValue(rcode, "REMARK")
   txtDocBgYear.Text = gSaSc.SASDGetValue(rcode, "DOC_BUDGET_YEAR")
   txtPayAmt.Text = Format_Money(gSaSc.SASDGetValue(rcode, "RCP_AMT"))
   
   txtRvChequeNo.Text = gSaSc.SASDGetValue(rcode, "RV_CHEQUE_NO")
   mskDate.Text = IIf(gSaSc.SASDGetValue(rcode, "RV_CHEQUE_DATE") <> "", ThaiDate(gSaSc.SASDGetValue(rcode, "RV_CHEQUE_DATE")), gConstMskDate)
   
   bankName = gSaSc.SASDGetValue(rcode, "BANK_NAME")
   If bankName <> "" Then cboBank.Text = bankName
'   cboBank.Text = gSaSc.SASDGetValue(rcode, "BANK_NAME")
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
   A2_GetBailReceipt = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "A2_GetBailReceipt")
   err.Raise gErrhandler.LastErrNo, "A2_GetBailReceipt", gErrhandler.LastErrMsg
End Function

Public Function OnListWarning(refDocNo As String, e13Flag As String, docId As String, dohId As String) As Boolean
On Error GoTo ErrHandle
   
   Call SetMode(Add)
   txtBailDocNo.Text = refDocNo
   txtBailDocNo.tag = docId
   If e13Flag = "Y" Then
         sOffOrCut = "E13"
   ElseIf (mRevenueTypeId = "17" Or mRevenueTypeId = "18" Or mRevenueTypeId = "23") And e13Flag = "N" Then
         sOffOrCut = "A4"
   End If
   mDohId = dohId
   
      
   Call A2_LstDisposalDoc

   OnListWarning = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OnListWarning")
   err.Raise gErrhandler.LastErrNo, "OnListWarning", gErrhandler.LastErrMsg
End Function

Private Function A2_LstDisposalDoc() As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   
   Dim sData As String
   Dim i As Long

   A2_LstDisposalDoc = False
      
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "OUTPUT_OPTION", "G") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BAIL_TYPE", mBailType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_NO", txtBailDocNo.Text) Then GoTo BEFORE_EXIT
   
   If mBailType = "CE" And (sOffOrCut = "A4" Or sOffOrCut = "E13") Then
      If Not SASDAddVar(gSaSc, pSASD, "CUT_OFF_EQ_DOC_ID", txtBailDocNo.tag) Then GoTo BEFORE_EXIT
      mDohId = ""
   ElseIf mBailType = "CB" Then
      If Not SASDAddVar(gSaSc, pSASD, "CUT_BUILD_DOC_ID", txtBailDocNo.tag) Then GoTo BEFORE_EXIT
      mDohId = ""
   ElseIf mBailType = "SV" And sOffOrCut = "A4" Then
      If Not SASDAddVar(gSaSc, pSASD, "CUT_SURVEY_DOC_ID", txtBailDocNo.tag) Then GoTo BEFORE_EXIT
      mDohId = ""
   ElseIf mBailType = "SV" And sOffOrCut = "E13" Then
      If Not SASDAddVar(gSaSc, pSASD, "SURVEY_DISPOSAL_ID", txtBailDocNo.tag) Then GoTo BEFORE_EXIT
      mDohId = ""
   ElseIf mBailType = "EQ" Then
      If Not SASDAddVar(gSaSc, pSASD, "DISPOSAL_ID", txtBailDocNo.tag) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "DOH_ID", mDohId) Then GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSaSc, "A2_LstDisposalDoc", pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode, , , , lblInvoice_Frame2.Caption) Then
      mLock.UnlockUI
      If ChkSetFocus(txtBailDocNo) Then txtBailDocNo.SetFocus
      GoTo BEFORE_EXIT
   End If

   
   txtBailDocNo.Text = gSaSc.SASDGetValue(rcode, "DOC_NO")
   
   mskBailDocDate.Text = IIf(gSaSc.SASDGetValue(rcode, "DOC_DATE") <> "", ThaiDate(gSaSc.SASDGetValue(rcode, "DOC_DATE")), gConstMskDate)
   txtPayAmt.Text = Format_Money(gSaSc.SASDGetValue(rcode, "ANN_ERN_AMT"))
   
   txtDohNo.Text = ""
   txtDohNo.tag = ""
   
   If mBailType = "EQ" Then
      txtBailDocNo.tag = gSaSc.SASDGetValue(rcode, "DISPOSAL_ID")
      txtDohNo.Text = Format_Machine(gSaSc.SASDGetValue(rcode, "DOH_NO"))
      mDohId = gSaSc.SASDGetValue(rcode, "DOH_ID")
      txtDohNo.tag = mDohId
      
      If mDohId = "" Then
        lblDohNo.Visible = False
        txtDohNo.Visible = False
        txtDohNo.Text = ""
        txtDohNo.tag = ""
        mDohId = ""
      Else
         lblDohNo.Visible = True
         txtDohNo.Visible = True
      End If
      
   ElseIf mBailType = "PT" Then
      txtBailDocNo.tag = gSaSc.SASDGetValue(rcode, "PART_DISPOSAL_ID")
   ElseIf mBailType = "CE" Then
      If sOffOrCut = "A4" Then
         txtBailDocNo.tag = gSaSc.SASDGetValue(rcode, "CUT_OFF_EQ_DOC_ID")
      Else
         txtBailDocNo.tag = gSaSc.SASDGetValue(rcode, "OFF_DISPOSAL_ID")
      End If
   ElseIf mBailType = "CB" Then
      txtBailDocNo.tag = gSaSc.SASDGetValue(rcode, "CUT_BUILD_DOC_ID")
   ElseIf mBailType = "SV" Then
      If sOffOrCut = "A4" Then
         txtBailDocNo.tag = gSaSc.SASDGetValue(rcode, "CUT_SURVEY_DOC_ID")
      Else
         txtBailDocNo.tag = gSaSc.SASDGetValue(rcode, "SURVEY_DISPOSAL_ID")
      End If
   End If
   
   cboCreditorName.Text = gSaSc.SASDGetValue(rcode, "CREDITOR_NAME")
   cboCreditorName.tag = gSaSc.SASDGetValue(rcode, "CREDITOR_ID")
   txtDocBgYear.Text = gSaSc.SASDGetValue(rcode, "DOC_BUDGET_YEAR")
   
   If (mBailType = "CE" And sOffOrCut = "A4") Or mBailType = "CB" Or (mBailType = "SV" And sOffOrCut = "A4") Then
      cboCreditorName.Enabled = False
   End If

   A2_LstDisposalDoc = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "A2_LstDisposalDoc")
   err.Raise gErrhandler.LastErrNo, "A2_LstDisposalDoc", gErrhandler.LastErrMsg
End Function

