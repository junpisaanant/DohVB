VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.UserControl ACCU224_8 
   BackStyle       =   0  'Transparent
   ClientHeight    =   9360
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   13155
   ScaleHeight     =   9360
   ScaleWidth      =   13155
   Begin VB.Frame Frame 
      BackColor       =   &H00E8EFE0&
      Height          =   4515
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   11400
      Begin VB.Frame Frame5 
         BackColor       =   &H00E8EFE0&
         Caption         =   "ชำระด้วย"
         Height          =   3615
         Left            =   7470
         TabIndex        =   20
         Top             =   210
         Width           =   3795
         Begin VB.OptionButton optTransfer 
            BackColor       =   &H00E8EFE0&
            Caption         =   "โอนเงิน"
            Height          =   255
            Left            =   2430
            TabIndex        =   46
            Top             =   645
            Width           =   855
         End
         Begin VB.ComboBox cboBookBank 
            Height          =   315
            Left            =   1020
            Style           =   2  'Dropdown List
            TabIndex        =   43
            Top             =   1680
            Width           =   2700
         End
         Begin VB.ComboBox cboBank 
            Height          =   315
            Left            =   1020
            Style           =   2  'Dropdown List
            TabIndex        =   25
            Top             =   1320
            Width           =   2700
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Left            =   2160
            Style           =   1  'Graphical
            TabIndex        =   24
            TabStop         =   0   'False
            Top             =   2760
            Width           =   375
         End
         Begin VB.OptionButton optCash 
            BackColor       =   &H00E8EFE0&
            Caption         =   "เงินสด"
            Height          =   255
            Left            =   270
            TabIndex        =   23
            Top             =   645
            Width           =   855
         End
         Begin VB.OptionButton optCheqe 
            BackColor       =   &H00E8EFE0&
            Caption         =   " เช็ค"
            Height          =   255
            Left            =   1440
            TabIndex        =   22
            Top             =   645
            Value           =   -1  'True
            Width           =   705
         End
         Begin VB.ComboBox cboRvChequeType 
            Height          =   315
            Left            =   1020
            Style           =   2  'Dropdown List
            TabIndex        =   21
            Top             =   960
            Width           =   2145
         End
         Begin EMS.SmartTextBox txtRvChequeBrance 
            Height          =   315
            Left            =   1020
            TabIndex        =   26
            Top             =   2040
            Width           =   2430
            _ExtentX        =   4286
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
            TabIndex        =   27
            Top             =   2400
            Width           =   2100
            _ExtentX        =   3704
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
            TabIndex        =   28
            Top             =   2760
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
         Begin EMS.SmartTextBox txtTotCash 
            Height          =   315
            Left            =   1410
            TabIndex        =   29
            TabStop         =   0   'False
            Top             =   240
            Width           =   1770
            _ExtentX        =   3122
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
         Begin EMS.SmartTextBox txtTotCheque 
            Height          =   315
            Left            =   1710
            TabIndex        =   47
            Top             =   3120
            Width           =   1620
            _ExtentX        =   2858
            _ExtentY        =   556
            Alignment       =   1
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
               Size            =   9.75
               Charset         =   222
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin VB.Label Label5 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "จำนวนเงินที่ชำระ"
            Height          =   195
            Left            =   90
            TabIndex        =   45
            Top             =   300
            Width           =   1215
         End
         Begin VB.Label lblBookBank 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "โอนเข้าบัญชี"
            Height          =   195
            Left            =   90
            TabIndex        =   44
            Top             =   1710
            Width           =   870
         End
         Begin VB.Label lblRvChequeType 
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "ประเภทเช็ค"
            Height          =   195
            Left            =   105
            TabIndex        =   37
            Top             =   1020
            Width           =   855
         End
         Begin VB.Label lblRvChequeBrance 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "สาขา"
            Height          =   195
            Left            =   630
            TabIndex        =   36
            Top             =   2100
            Width           =   330
         End
         Begin VB.Label lblRvChequeNo 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่เช็ค"
            Height          =   195
            Left            =   315
            TabIndex        =   35
            Top             =   2460
            Width           =   645
         End
         Begin VB.Label lblDate 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "ลงวันที่"
            Height          =   195
            Left            =   480
            TabIndex        =   34
            Top             =   2820
            Width           =   480
         End
         Begin VB.Label lblTotalCheque 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "ค่าธรรมเนียมธนาคาร"
            Height          =   195
            Left            =   105
            TabIndex        =   33
            Top             =   3180
            Width           =   1515
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "บาท"
            Height          =   195
            Index           =   1
            Left            =   3435
            TabIndex        =   32
            Top             =   3180
            Width           =   285
         End
         Begin VB.Label lblBank 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "เช็คธนาคาร"
            Height          =   195
            Left            =   135
            TabIndex        =   31
            Top             =   1380
            Width           =   825
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "บาท"
            Height          =   195
            Index           =   2
            Left            =   3285
            TabIndex        =   30
            Top             =   300
            Width           =   285
         End
      End
      Begin VB.Frame Frame11 
         BackColor       =   &H00E8EFE0&
         Caption         =   "รายละเอียดการชำระ"
         Height          =   3615
         Left            =   120
         TabIndex        =   1
         Top             =   210
         Width           =   7275
         Begin VB.CommandButton cmdDocNo 
            Caption         =   "..."
            Height          =   320
            Left            =   4050
            TabIndex        =   2
            Top             =   300
            Width           =   375
         End
         Begin EMS.SmartTextBox txtApproveAmt 
            Height          =   315
            Left            =   1650
            TabIndex        =   3
            TabStop         =   0   'False
            Top             =   1740
            Width           =   1755
            _ExtentX        =   3096
            _ExtentY        =   556
            Alignment       =   1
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
               Size            =   9.75
               Charset         =   222
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin EMS.SmartTextBox txtBorrowPos 
            Height          =   315
            Left            =   1650
            TabIndex        =   4
            TabStop         =   0   'False
            Top             =   1020
            Width           =   4820
            _ExtentX        =   8493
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
         Begin EMS.SmartTextBox txtDueDate 
            Height          =   315
            Left            =   1650
            TabIndex        =   5
            TabStop         =   0   'False
            Top             =   1380
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   556
            Alignment       =   2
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
         Begin EMS.SmartTextBox txtBorrowName 
            Height          =   315
            Left            =   1650
            TabIndex        =   6
            TabStop         =   0   'False
            Top             =   660
            Width           =   4820
            _ExtentX        =   8493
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
         Begin EMS.SmartTextBox txtBorrowDesc 
            Height          =   630
            Left            =   1650
            TabIndex        =   7
            TabStop         =   0   'False
            Top             =   2100
            Width           =   5415
            _ExtentX        =   9551
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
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
         Begin EMS.SmartTextBox txtDocDate 
            Height          =   315
            Left            =   5370
            TabIndex        =   8
            TabStop         =   0   'False
            Top             =   300
            Width           =   1095
            _ExtentX        =   1931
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
         Begin EMS.SmartTextBox txtDocNo 
            Height          =   315
            Left            =   1650
            TabIndex        =   9
            Top             =   300
            Width           =   2370
            _ExtentX        =   4180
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
         Begin EMS.SmartTextBox txtPayAmt 
            Height          =   315
            Left            =   1650
            TabIndex        =   10
            Top             =   2790
            Width           =   1755
            _ExtentX        =   3096
            _ExtentY        =   556
            Alignment       =   1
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
               Size            =   9.75
               Charset         =   222
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin EMS.SmartTextBox txtRemainAmt 
            Height          =   315
            Left            =   5370
            TabIndex        =   39
            TabStop         =   0   'False
            Top             =   1740
            Width           =   1695
            _ExtentX        =   2990
            _ExtentY        =   556
            Alignment       =   1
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
               Size            =   9.75
               Charset         =   222
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin EMS.SmartTextBox txtBorrowBgYear 
            Height          =   315
            Left            =   5370
            TabIndex        =   41
            TabStop         =   0   'False
            Top             =   1380
            Width           =   855
            _ExtentX        =   1508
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
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin VB.Label Label3 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "ปีงบประมาณที่จ่ายเงินยืม"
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
            Left            =   3360
            TabIndex        =   42
            Top             =   1440
            Width           =   1920
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "จำนวนเงินที่ค้างส่ง"
            Height          =   195
            Left            =   3990
            TabIndex        =   40
            Top             =   1800
            Width           =   1290
         End
         Begin VB.Label lblInvoice_Frame3 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "สัญญาเงินยืมเลขที่"
            ForeColor       =   &H000000FF&
            Height          =   195
            Left            =   300
            TabIndex        =   18
            Top             =   360
            Width           =   1275
         End
         Begin VB.Label lblDate_Frame3 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สัญญา"
            Height          =   195
            Left            =   4530
            TabIndex        =   17
            Top             =   360
            Width           =   750
         End
         Begin VB.Label lblMoney_Frame3 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "จำนวนเงินยืม"
            Height          =   195
            Left            =   600
            TabIndex        =   16
            Top             =   1800
            Width           =   975
         End
         Begin VB.Label lblUser_Frame3 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "ชื่อผู้ยืม"
            Height          =   195
            Left            =   1065
            TabIndex        =   15
            Top             =   720
            Width           =   510
         End
         Begin VB.Label lblSendMoney_Frame3 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "จำนวนเงินที่ส่งคืน"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   315
            TabIndex        =   14
            Top             =   2850
            Width           =   1260
         End
         Begin VB.Label lblBath 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "รายละเอียดการยืม"
            Height          =   195
            Index           =   10
            Left            =   285
            TabIndex        =   13
            Top             =   2100
            Width           =   1290
         End
         Begin VB.Label Label19 
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "กำหนดชำระคืนวันที่"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   180
            TabIndex        =   12
            Top             =   1440
            Width           =   1395
         End
         Begin VB.Label Label20 
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            Height          =   195
            Left            =   975
            TabIndex        =   11
            Top             =   1080
            Width           =   600
         End
      End
      Begin EMS.SmartTextBox txtDispenserName 
         Height          =   315
         Left            =   1140
         TabIndex        =   38
         Top             =   3900
         Width           =   10095
         _ExtentX        =   17806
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
         BackColor       =   &H00E8EFE0&
         Caption         =   "ได้รับเงินจาก"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Index           =   3
         Left            =   180
         TabIndex        =   19
         Top             =   3960
         Width           =   930
      End
   End
End
Attribute VB_Name = "ACCU224_8"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private mLock As ClsLockUI
Private Const MODULE_NAME = "ACCU224_8"
Private Const SCREEN_ID = "ACCU224_8"
Private Const TITLE_NAME = "ACCU224_8"
Private iMode  As Enum_ScrMode

Event InvlidPrecondition(ControlName As String)
Private mArrayBank As CgrdArray
Private mArrayBookBank As CgrdArray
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
Private mHavePermissionBankTransf As Boolean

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

   txtDocNO.Locked = Not bVal
   cmdDocNo.Enabled = bVal
   txtPayAmt.Locked = Not bVal
   optCheqe.Enabled = bVal
   optCash.Enabled = bVal
   optTransfer.Enabled = bVal And mHavePermissionBankTransf
   cboBookBank.Enabled = bVal
   txtTotCheque.Enabled = bVal
   txtDispenserName.Locked = Not bVal

   bVal = optCheqe.value And bVal
   
   cboRvChequeType.Enabled = bVal
   cboBank.Enabled = bVal
   txtRvChequeBrance.Locked = Not bVal
   txtRvChequeNo.Locked = Not bVal
   mskDate.Enabled = bVal
   cmdDate.Enabled = bVal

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

Public Function ClearField(Optional bClearHeader As Boolean = False)
On Error GoTo ErrHandle
   Dim ctrl As control

   For Each ctrl In UserControl.Controls
      If ctrl.name <> txtDocNO.name Then
         Call ClearControlData(ctrl)
      Else
         If bClearHeader Then
            Call ClearControlData(ctrl)
         End If
      End If
   Next ctrl
   
   txtDocNO.tag = ""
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

Private Sub cmdDocNo_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim frm As frmACCS224_8s
   Set frm = New frmACCS224_8s
   
   frm.pBudgetYear = mBudgetYear
   
   Load frm
   frm.Show vbModal
   
   If frm.pCancel Then GoTo BEFORE_EXIT
   
   txtDocNO.Text = frm.pDocNo
   txtDocNO.tag = frm.pBorrowId
   txtDocDate.Text = frm.pDocDate
   txtBorrowName.Text = frm.pBorrowName
   txtBorrowPos.Text = frm.pBorrowPos
   txtDueDate.Text = frm.pDuaDate
   txtApproveAmt.Text = frm.pApprAmt
   txtRemainAmt.Text = frm.pRemainAmt
   txtBorrowDesc.Text = frm.pBorrowDesc
   txtBorrowBgYear.Text = frm.pBorrowBgYear
   txtPayAmt.Text = txtRemainAmt.Text
   
   txtDispenserName.Text = txtBorrowName.Text
   
BEFORE_EXIT:
   Set frm = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   Set frm = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDocNo_Click")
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
      lblBookBank.ForeColor = sColor
   ElseIf optCheqe.value Then
      sColor = &HFF0000
      lblBookBank.ForeColor = vbBlack
   ElseIf optTransfer.value Then
      lblBookBank.ForeColor = &HFF0000
      sColor = vbBlack
   End If

   lblRvChequeBrance.ForeColor = sColor
   lblDate.ForeColor = sColor
   lblRvChequeType.ForeColor = sColor
   lblBank.ForeColor = sColor
   lblRvChequeNo.ForeColor = sColor
   lblDate.ForeColor = sColor

   cboBookBank.Enabled = optTransfer.value And bVal
   txtTotCheque.Enabled = optTransfer.value And bVal

   bVal = optCheqe.value And bVal

   cboRvChequeType.Enabled = bVal
   cboBank.Enabled = bVal
   txtRvChequeBrance.Locked = Not bVal
   txtRvChequeNo.Locked = Not bVal
   mskDate.Enabled = bVal
   cmdDate.Enabled = bVal
   Call CLearCashField
   Call CLearChequeField
   Call CLearTransferField
   Call OnMoneyChange

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OnOptMoneyTypeChange")
   err.Raise gErrhandler.LastErrNo, "OnOptMoneyTypeChange", gErrhandler.LastErrMsg
End Sub

Private Sub OntxtPayAmtChange()
On Error GoTo ErrHandle
   Call OnMoneyChange
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OntxtPayAmtChange")
   err.Raise gErrhandler.LastErrNo, "OntxtPayAmtChange", gErrhandler.LastErrMsg
End Sub

Private Sub optTransfer_Click()
On Error GoTo ErrHandle
   Call OnOptMoneyTypeChange(iMode = Add)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "optTransfer_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDocNo_Change()
On Error GoTo ErrHandle
   
   txtDocNO.tag = ""
   txtDocDate.Text = ""
   txtBorrowName.Text = ""
   txtBorrowPos.Text = ""
   txtDueDate.Text = ""
   txtApproveAmt.Text = ""
   txtRemainAmt.Text = ""
   txtBorrowDesc.Text = ""
   txtDispenserName.Text = ""
   txtBorrowBgYear.Text = ""
   txtPayAmt.Text = ""
   txtTotCash.Text = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDocNo_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If KeyAscii <> vbKeyReturn Then GoTo BEFORE_EXIT
   If Not AccValidate_Lengh(txtDocNO.Text, "สัญญาเงินยืมเลขที่", 1, 20, True) Then
      mLock.UnlockUI
      If ChkSetFocus(txtDocNO) Then txtDocNO.SetFocus
      GoTo BEFORE_EXIT
   End If
   Call A2_LstBorrowForRcp
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNo_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPayAmt_Change()
On Error GoTo ErrHandle
   Call OntxtPayAmtChange
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPayAmt_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtTotCheque_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call OnMoneyChange

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtTotCheque_Change")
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
   cboBookBank.listindex = -1
   cboRvChequeType.listindex = -1
   optCash.value = True

   Call OnOptMoneyTypeChange(False)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetDefaultControl")
   err.Raise gErrhandler.LastErrNo, "SetDefaultControl", gErrhandler.LastErrMsg
End Sub

Public Sub InitControl(cbo As ComboBox, mArray As CgrdArray, bHavePermissionBankTransf As Boolean)
On Error GoTo ErrHandle
Dim i As Long
   cboBank.Clear
      
   Call CloneCGridArray(mArray, mArrayBank)
   Call CopyCombo(cbo, cboBank)
   
   cboRvChequeType.Clear
   cboRvChequeType.AddItem "เช็คที่สั่งจ่ายคลัง"
   cboRvChequeType.AddItem "เช็คต่างธนาคาร / สาขา"
   mHavePermissionBankTransf = bHavePermissionBankTransf

   Call LoadCboBookBank(cboBookBank, mArrayBookBank, "W", gUser.ORG_ID, False, False)
   cboBookBank.Clear
   For i = 1 To mArrayBookBank.ItemCount
      cboBookBank.AddItem mArrayBookBank(i, COL_BOOK_BANK.BOOK_BANK_DESCRIPTION)
   Next i

   If AutoSizeBox(cboBookBank, False) Then
      GoTo BEFORE_EXIT
   End If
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
   Set mArrayBookBank = New CgrdArray

   i = 0
   Call SetCtrlProperty(cmdDocNo, i)
   
   i = 0
   Call SetSmartTextBoxProperty(txtDocNO, i, , , 20)
   Call SetCtrlProperty(cmdDocNo, i)
   Call SetSmartTextBoxProperty(txtDocDate, i, True, , , Align_Center)
   Call SetSmartTextBoxProperty(txtBorrowName, i, True, , , Align_Left)
   Call SetSmartTextBoxProperty(txtBorrowPos, i, True, , , Align_Left)
   Call SetSmartTextBoxProperty(txtDueDate, i, True, , , Align_Center)
   Call SetSmartTextBoxProperty(txtRemainAmt, i, True, , , Align_Right)
   Call SetSmartTextBoxProperty(txtApproveAmt, i, True, , , Align_Right)
   Call SetSmartTextBoxProperty(txtBorrowDesc, i, True, , , Align_Left)
   Call SetSmartTextBoxProperty(txtDocDate, i, True, , , Align_Center)
   Call SetSmartTextBoxProperty(txtPayAmt, i, True, eCurrency)

   Call SetCtrlProperty(optCash, i)
   Call SetCtrlProperty(optCheqe, i)
   Call SetCtrlProperty(optTransfer, i)
   txtTotCash.TabIndex = i: i = i + 1: txtTotCash.InputStyle = eNormal: txtTotCash.alignment = vbRightJustify: txtTotCash.MaxLength = 0
   Call SetCtrlProperty(cboRvChequeType, i)
   Call SetCtrlProperty(cboBank, i)
   Call SetCtrlProperty(cboBookBank, i)
   Call SetSmartTextBoxProperty(txtRvChequeBrance, i, , , 50)
   Call SetSmartTextBoxProperty(txtRvChequeNo, i, , eNumberOnly, 8, Align_Left)
   Call SetCtrlProperty(mskDate, i)
   Call SetCtrlProperty(cmdDate, i)
   Call SetSmartTextBoxProperty(txtTotCheque, i, , eCurrency)
'   txtTotCheque.TabIndex = i: i = i + 1: txtTotCheque.InputStyle = eNormal: txtTotCheque.alignment = vbRightJustify: txtTotCheque.MaxLength = 0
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
   Set mArrayBookBank = Nothing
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

   If Not A2_GetBorrowReceipt(rcode, pSASD) Then GoTo BEFORE_EXIT
   
   Rebine = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Rebine")
   err.Raise gErrhandler.LastErrNo, "Rebine", gErrhandler.LastErrMsg
End Function

Private Function A2_LstBorrowForRcp() As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long

   A2_LstBorrowForRcp = False
   pSASD = gSaSc.SASDAlloc
   
   If Not AddVar(pSASD) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A2_LstBorrowForRcp", pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then
      mLock.UnlockUI
      If txtDocNO.Enabled Then txtDocNO.SetFocus
      GoTo BEFORE_EXIT
   End If

   txtDocNO.Text = gSaSc.SASDGetValue(rcode, "DOC_NO")
   txtDocNO.tag = gSaSc.SASDGetValue(rcode, "BORROW_ID")
   txtDocDate.Text = ThaiDate(gSaSc.SASDGetValue(rcode, "DOC_DATE"))
   txtBorrowName.Text = gSaSc.SASDGetValue(rcode, "BORROW_NAME")
   txtBorrowPos.Text = gSaSc.SASDGetValue(rcode, "BORROW_POS")
   txtDueDate.Text = ThaiDate(gSaSc.SASDGetValue(rcode, "DUE_DATE"))
   txtApproveAmt.Text = Format_Money(gSaSc.SASDGetValue(rcode, "APPROVE_AMT"))
   txtRemainAmt.Text = Format_Money(gSaSc.SASDGetValue(rcode, "REMAIN_AMT"))
   txtBorrowDesc.Text = gSaSc.SASDGetValue(rcode, "BORROW_DESC")
   txtPayAmt.Text = txtRemainAmt.Text
   
   txtDispenserName.Text = txtBorrowName.Text
   
   A2_LstBorrowForRcp = True
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "A2_LstBorrowForRcp")
   err.Raise gErrhandler.LastErrNo, "A2_LstBorrowForRcp", gErrhandler.LastErrMsg
End Function

Private Function AddVar(pSASD As Long) As Boolean
On Error GoTo ErrHandle

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "OUTPUT_OPTION", "G") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_NO", txtDocNO.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mBudgetYear) Then GoTo BEFORE_EXIT
  
   AddVar = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddVar")
   err.Raise gErrhandler.LastErrNo, "AddVar", gErrhandler.LastErrMsg
End Function

Public Function ValidateData() As Boolean
On Error GoTo ErrHandle

   If Not AccValidate_Lengh(txtDocNO.Text, "สัญญาเงินยืมเลขที่", 1, 20, True) Then
      mLock.UnlockUI
      If ChkSetFocus(txtDocNO) Then txtDocNO.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If txtDocDate.Text = "" Then
      If Not A2_LstBorrowForRcp Then
         mLock.UnlockUI
         If ChkSetFocus(txtDocNO) Then txtDocNO.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If

   If Not AccValidate_Date_Compare(ThaiDate(mRcpDate), txtDocDate.Text, "วันที่(ใบเสร็จ) ", "วันที่สัญญา", DATECMP_LESSER) Then
      RaiseEvent InvlidPrecondition("mskDate")
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtPayAmt.Text, "จำนวนเงินที่ส่งคืน", 1, 50, True) Then
      mLock.UnlockUI
      If ChkSetFocus(txtPayAmt) Then txtPayAmt.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If StrToDbl(txtPayAmt.Text) <= 0 Then
      MsgBox "จำนวนเงินที่ส่งคืน ต้องมีค่ามากกว่า 0", vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If ChkSetFocus(txtPayAmt) Then txtPayAmt.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If StrToDbl(txtPayAmt.Text) > StrToDbl(txtRemainAmt.Text) Then
      MsgBox "จำนวนเงินที่ส่งคืน ต้องมีค่าไม่เกิน จำนวนเงินที่ค้างส่งคืน", vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If ChkSetFocus(txtPayAmt) Then txtPayAmt.SetFocus
      GoTo BEFORE_EXIT
   End If

   If optCash.value Then GoTo NEXT_STEP
   If optCheqe.value Then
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
   End If

   If optTransfer.value Then
         cboBookBank.listindex = GetListIndexByText(cboBookBank)
         If Not AccValidate_Lengh(cboBookBank.Text, "โอนเข้าบัญชี", 1, 250, True) Then
            mLock.UnlockUI
            cboBookBank.SetFocus
            GoTo BEFORE_EXIT
         End If

         If StrToDbl(txtTotCheque.Text) > 0 Then
            If val(Unformat_Money(txtPayAmt.Text)) <= val(Unformat_Money(txtTotCheque.Text)) Then
               MsgBox "ค่าธรรมเนียมธนาคาร ต้องไม่มากกว่าหรือเท่ากับจำนวนเงินที่ชำระ", vbExclamation, MSG_TITLE_EXCLAMATION
               mLock.UnlockUI
               txtTotCheque.SetFocus
               GoTo BEFORE_EXIT
            End If
         End If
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
   txtTotCash.Text = ""
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CLearChequeField")
   err.Raise gErrhandler.LastErrNo, "CLearChequeField", gErrhandler.LastErrMsg
End Sub

Private Sub CLearTransferField()
On Error GoTo ErrHandle
   cboBookBank.listindex = -1
   txtTotCheque.Text = ""
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CLearTransferField")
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
   ElseIf optTransfer.value Then
      sPayType = "BO"
   End If

   Set mClsJourna = New clsAccJournal

   Call mClsJourna.Initialize(A2_LstReceiptJR)
   Call mClsJourna.AddHeader(mBudgetYear, gUser.ORG_ID, mRcpDate, "", "EF18")

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "LST_OPTION", "1") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REVENUE_TYPE_ID", mRevenueTypeId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DEPENSER_NAME", Trim$(txtDispenserName.Text)) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "REF_DOC_NO", Trim$(txtDocNO.Text)) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "RCP_DATE", mRcpDate) Then GoTo BEFORE_EXIT
'   If Not SASDAddVar(gSaSc, pSASD, "RCP_AMT", Unformat_Money(txtPayAmt.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RCP_AMT", Unformat_Money(StrToDbl(txtPayAmt.Text) - StrToDbl(txtTotCheque.Text))) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mBudgetYear) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "PAY_TYPE", sPayType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BOOK_BANK_ID", mArrayBookBank(cboBookBank.listindex + 1, COL_BOOK_BANK.BOOK_BANK_ID)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DUES_AMT", Unformat_Money(Trim$(txtTotCheque.Text))) Then GoTo BEFORE_EXIT

   If Trim$(txtDocDate.Text) <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "REF_DOC_DATE", DateDMY2YMD(Trim$(txtDocDate.Text))) Then GoTo BEFORE_EXIT
   End If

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

   txtTotCash.Text = txtPayAmt.Text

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
   Dim i As Long
   Dim count As Long
'รูปแบบการชำระ
'CS = เงินสด
'CQ = เช็ค
'TF = เงินโอน

   If optCash.value Then
      sPayType = "CS"
   ElseIf optCheqe.value And cboRvChequeType.listindex <> 2 Then
      sPayType = "CQ"
   ElseIf optCheqe.value And cboRvChequeType.listindex = 2 Then
      sPayType = "TF"
   ElseIf optTransfer Then
      sPayType = "BO"
   End If

'SEND_FLAG สถานะการนำส่ง / นำฝาก
'r = รอนำส่ง / นำฝาก
's = นำส่ง / นำฝากแล้ว
'n = ไม่ต้องนำส่ง

' ประเภทเช็ค
'i = เช็คที่สั่งจ่ายกรมฯ
'O = เช็คที่ไม่ได้สั่งจ่ายกรมฯ
'T = เช็คเงินโอน
   Select Case cboRvChequeType.listindex
      Case 0: sRvChequeType = "I"
      Case 1: sRvChequeType = "O"
      Case 2: sRvChequeType = "T"
   End Select

   'Input Header เอาไว้ส่งให้ function acc_insert_receipt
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

   'Input Bank Transfer
   If Not SASDAddVar(gSaSc, pSASD, "BOOK_BANK_ID", mArrayBookBank(cboBookBank.listindex + 1, COL_BOOK_BANK.BOOK_BANK_ID)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DUES_AMT", Unformat_Money(Trim$(txtTotCheque.Text))) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "BORROW_ID", txtDocNO.tag) Then GoTo BEFORE_EXIT
     
   If Not mClsJourna.AddVar_InsAcc(pSASD) Then GoTo BEFORE_EXIT
   
   AddVar_Ins = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddVar_Ins")
   err.Raise gErrhandler.LastErrNo, "AddVar_Ins", gErrhandler.LastErrMsg
End Function

Public Function A2_InsBorrowReceipt(pSASD As Long) As Boolean
On Error GoTo ErrHandle
   Dim rcode As Long
   
   If Not ShowLookUPAcc Then GoTo BEFORE_EXIT
   If Not AddVar_Ins(pSASD) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A2_InsBorrowReceipt", pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   mRcpNo = gSaSc.SASDGetValue(rcode, "RCP_NO")
   
   A2_InsBorrowReceipt = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "A2_InsBorrowReceipt")
   err.Raise gErrhandler.LastErrNo, "A2_InsBorrowReceipt", gErrhandler.LastErrMsg
End Function

Private Function A2_GetBorrowReceipt(ByRef rcode As Long, ByRef pSASD As Long) As Boolean
On Error GoTo ErrHandle
   Dim Row As Long
   Dim rvChqType As String
   Dim sAddr As OrgAddressType
   Dim sFatType As String
   Dim RowCount As Long
   Dim cls As clsPipeData
   Dim bankName As String
   Dim i As Long

   Dim strBookBankName As String
   Dim strBookBankNo As String
   Dim strDepositExcqID As String

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CENTER", gUser.ORG_CENTER) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RCP_NO", mRcpNo) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A2_GetBorrowReceipt", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   mRCode = rcode
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   mRevenueTypeId = gSaSc.SASDGetValue(rcode, "REVENUE_TYPE_ID")
   mPayType = gSaSc.SASDGetValue(rcode, "PAY_TYPE")
   If mPayType = "CS" Then
      optCash.value = True
      Call CLearChequeField
      Call CLearTransferField
   ElseIf mPayType = "CQ" Then
      optCheqe.value = True
      Call CLearCashField
      Call CLearTransferField
   ElseIf mPayType = "TF" Then
      cboRvChequeType.Text = "เงินโอน"
      optCheqe.value = True
      Call CLearCashField
      Call CLearTransferField
   ElseIf mPayType = "BO" Then
      optTransfer.value = True
      Call CLearCashField
      Call CLearChequeField
   End If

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

   txtDocNO.Text = gSaSc.SASDGetValue(rcode, "DOC_NO")
   txtDocNO.tag = gSaSc.SASDGetValue(rcode, "BORROW_ID")
   txtDocDate.Text = ThaiDate(gSaSc.SASDGetValue(rcode, "DOC_DATE"))
   txtBorrowName.Text = gSaSc.SASDGetValue(rcode, "BORROW_NAME")
   txtBorrowPos.Text = gSaSc.SASDGetValue(rcode, "BORROW_POS")
   txtDueDate.Text = ThaiDate(gSaSc.SASDGetValue(rcode, "DUE_DATE"))
   txtApproveAmt.Text = Format_Money(gSaSc.SASDGetValue(rcode, "APPROVE_AMT"))
   txtRemainAmt.Text = Format_Money(gSaSc.SASDGetValue(rcode, "REMAIN_AMT"))
   txtBorrowDesc.Text = gSaSc.SASDGetValue(rcode, "BORROW_DESC")
   txtPayAmt.Text = Format_Money(gSaSc.SASDGetValue(rcode, "RCP_AMT"))
   txtDispenserName.Text = gSaSc.SASDGetValue(rcode, "DISPENSER_NAME")
   txtBorrowBgYear.Text = gSaSc.SASDGetValue(rcode, "BORROW_BG_YEAR")

   If mPayType = "BO" Then
      Row = mArrayBookBank.FindPattern(COL_BOOK_BANK.BOOK_BANK_ID, gSaSc.SASDGetValue(rcode, "BOOK_BANK_ID"))
      strBookBankName = gSaSc.SASDGetValue(rcode, "BOOK_BANK_NAME")
      strBookBankNo = gSaSc.SASDGetValue(rcode, "BOOK_BANK_NO")
      strDepositExcqID = gSaSc.SASDGetValue(rcode, "DEPOSIT_EXCQ_ID")

      cboBookBank.Text = strBookBankName & " " & "(" & Format_BookBankNo(IIf(strBookBankNo = "", strDepositExcqID, strBookBankNo)) & ")"

      cboBookBank.listindex = GetListIndexByText(cboBookBank)
   Else
      cboBookBank.listindex = -1
   End If

   If gSaSc.SASDGetValue(rcode, "BOOK_BANK_ID") <> "" Then
      txtTotCheque.Text = Format_Money(gSaSc.SASDGetValue(rcode, "DUES_AMT"))
   End If

   Call OnMoneyChange

   A2_GetBorrowReceipt = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "A2_GetBorrowReceipt")
   err.Raise gErrhandler.LastErrNo, "A2_GetBorrowReceipt", gErrhandler.LastErrMsg
End Function

