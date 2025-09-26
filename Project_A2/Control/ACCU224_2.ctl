VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.UserControl ACCU224_2 
   BackStyle       =   0  'Transparent
   ClientHeight    =   4935
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   12060
   LockControls    =   -1  'True
   ScaleHeight     =   4935
   ScaleWidth      =   12060
   Begin VB.Frame Frame 
      BackColor       =   &H00E8EFE0&
      Height          =   4525
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   11400
      Begin VB.Frame Frame5 
         BackColor       =   &H00E8EFE0&
         Caption         =   "ชำระด้วย"
         Height          =   3795
         Left            =   7260
         TabIndex        =   21
         Top             =   180
         Width           =   3945
         Begin VB.ComboBox cboBookBank 
            Height          =   315
            Left            =   1020
            Style           =   2  'Dropdown List
            TabIndex        =   49
            Top             =   1710
            Width           =   2820
         End
         Begin VB.OptionButton optTransfer 
            BackColor       =   &H00E8EFE0&
            Caption         =   "โอนเงิน"
            Height          =   255
            Left            =   2160
            TabIndex        =   48
            Top             =   675
            Width           =   855
         End
         Begin VB.ComboBox cboBank 
            Height          =   315
            Left            =   1020
            Style           =   2  'Dropdown List
            TabIndex        =   25
            Top             =   1350
            Width           =   2820
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Left            =   2190
            Style           =   1  'Graphical
            TabIndex        =   24
            TabStop         =   0   'False
            Top             =   2790
            Width           =   375
         End
         Begin VB.OptionButton optCash 
            BackColor       =   &H00E8EFE0&
            Caption         =   "เงินสด"
            Height          =   255
            Left            =   270
            TabIndex        =   23
            Top             =   675
            Width           =   855
         End
         Begin VB.OptionButton optCheqe 
            BackColor       =   &H00E8EFE0&
            Caption         =   " เช็ค"
            Height          =   255
            Left            =   1290
            TabIndex        =   22
            Top             =   675
            Value           =   -1  'True
            Width           =   825
         End
         Begin EMS.SmartTextBox txtRvChequeBrance 
            Height          =   315
            Left            =   1020
            TabIndex        =   27
            Top             =   2070
            Width           =   2790
            _ExtentX        =   4921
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
            TabIndex        =   28
            Top             =   2430
            Width           =   2400
            _ExtentX        =   4233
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
            TabIndex        =   29
            Top             =   2790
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
         Begin EMS.SmartTextBox txtDuesAmt 
            Height          =   315
            Left            =   1710
            TabIndex        =   30
            Top             =   3150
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
         Begin VB.ComboBox cboRvChequeType 
            Height          =   315
            Left            =   1020
            Style           =   2  'Dropdown List
            TabIndex        =   26
            Top             =   990
            Width           =   2445
         End
         Begin EMS.SmartTextBox txtTotCash 
            Height          =   315
            Left            =   1410
            TabIndex        =   39
            TabStop         =   0   'False
            Top             =   270
            Width           =   1860
            _ExtentX        =   3281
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
         Begin VB.Label lblBookBank 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "โอนเข้าบัญชี"
            Height          =   195
            Left            =   60
            TabIndex        =   50
            Top             =   1740
            Width           =   870
         End
         Begin VB.Label Label5 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "จำนวนเงินที่ชำระ"
            Height          =   195
            Left            =   120
            TabIndex        =   47
            Top             =   300
            Width           =   1215
         End
         Begin VB.Label lblRvChequeType 
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "ประเภทเช็ค"
            Height          =   195
            Left            =   75
            TabIndex        =   38
            Top             =   1050
            Width           =   855
         End
         Begin VB.Label lblRvChequeBrance 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "สาขา"
            Height          =   195
            Left            =   600
            TabIndex        =   37
            Top             =   2130
            Width           =   330
         End
         Begin VB.Label lblRvChequeNo 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่เช็ค"
            Height          =   195
            Left            =   165
            TabIndex        =   36
            Top             =   2490
            Width           =   765
         End
         Begin VB.Label lblDate 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "ลงวันที่"
            Height          =   195
            Left            =   450
            TabIndex        =   35
            Top             =   2850
            Width           =   480
         End
         Begin VB.Label lblDuesAmt 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "ค่าธรรมเนียมธนาคาร"
            Height          =   195
            Left            =   105
            TabIndex        =   34
            Top             =   3210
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
            TabIndex        =   33
            Top             =   3180
            Width           =   285
         End
         Begin VB.Label lblBank 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "เช็คธนาคาร"
            Height          =   195
            Left            =   105
            TabIndex        =   32
            Top             =   1410
            Width           =   825
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "บาท"
            Height          =   195
            Index           =   0
            Left            =   3405
            TabIndex        =   31
            Top             =   330
            Width           =   285
         End
      End
      Begin VB.Frame Frame3 
         BackColor       =   &H00E8EFE0&
         Caption         =   "รายละเอียดการชำระ"
         Height          =   3800
         Left            =   120
         TabIndex        =   1
         Top             =   180
         Width           =   7065
         Begin EMS.SmartTextBox txtDisposalDocDate 
            Height          =   315
            Left            =   5835
            TabIndex        =   44
            TabStop         =   0   'False
            Top             =   660
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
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
         Begin EMS.SmartTextBox txtDisposalDocNo 
            Height          =   315
            Left            =   2145
            TabIndex        =   42
            TabStop         =   0   'False
            Top             =   660
            Width           =   2475
            _ExtentX        =   4366
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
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
         Begin EMS.SmartTextBox txtP126DocNo 
            Height          =   315
            Left            =   2145
            TabIndex        =   40
            Top             =   270
            Width           =   2475
            _ExtentX        =   4366
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin VB.CommandButton cmdP126DocNo 
            Caption         =   "..."
            Height          =   320
            Left            =   4650
            TabIndex        =   2
            Top             =   270
            Width           =   375
         End
         Begin EMS.SmartTextBox txtRemainAmt 
            Height          =   315
            Left            =   2145
            TabIndex        =   3
            TabStop         =   0   'False
            Top             =   3300
            Width           =   2325
            _ExtentX        =   4101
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
               Size            =   8.25
               Charset         =   222
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin EMS.SmartTextBox txtBidderAddress 
            Height          =   645
            Left            =   2145
            TabIndex        =   4
            TabStop         =   0   'False
            Top             =   1410
            Width           =   4785
            _ExtentX        =   8440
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
         Begin EMS.SmartTextBox txtTotalPrice 
            Height          =   315
            Left            =   2145
            TabIndex        =   5
            TabStop         =   0   'False
            Top             =   2130
            Width           =   2325
            _ExtentX        =   4101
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
               Size            =   8.25
               Charset         =   222
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin EMS.SmartTextBox txtP126DocDate 
            Height          =   315
            Left            =   5835
            TabIndex        =   6
            TabStop         =   0   'False
            Top             =   270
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
         Begin EMS.SmartTextBox txtPayAmt 
            Height          =   315
            Left            =   2145
            TabIndex        =   7
            TabStop         =   0   'False
            Top             =   2910
            Width           =   2325
            _ExtentX        =   4101
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16711680
            Enabled         =   0   'False
            MaxValue        =   0
            MaxLength       =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
            Id              =   ""
            ForeColor       =   16711680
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
         Begin EMS.SmartTextBox txtPayPercent 
            Height          =   315
            Left            =   2145
            TabIndex        =   8
            TabStop         =   0   'False
            Top             =   2520
            Width           =   705
            _ExtentX        =   1244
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
         Begin EMS.SmartTextBox txtDocBgYear 
            Height          =   315
            Left            =   2145
            TabIndex        =   45
            TabStop         =   0   'False
            Top             =   1035
            Width           =   795
            _ExtentX        =   1402
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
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
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin VB.Label Label4 
            Alignment       =   1  'Right Justify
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
            Height          =   195
            Left            =   90
            TabIndex        =   46
            Top             =   1095
            Width           =   1980
         End
         Begin VB.Label Label3 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ลงวันที่"
            Height          =   195
            Left            =   5175
            TabIndex        =   43
            Top             =   720
            Width           =   525
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "อ้างอิงใบประกาศ เลขที่"
            Height          =   195
            Left            =   405
            TabIndex        =   41
            Top             =   720
            Width           =   1665
         End
         Begin VB.Label lblBath 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "บาท"
            Height          =   195
            Index           =   28
            Left            =   4530
            TabIndex        =   18
            Top             =   3360
            Width           =   285
         End
         Begin VB.Label lblInvoice_Frame1 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่ พ.1-26"
            ForeColor       =   &H000000FF&
            Height          =   195
            Left            =   1200
            TabIndex        =   17
            Top             =   330
            Width           =   870
         End
         Begin VB.Label lblDate_Frame1 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "ลงวันที่"
            Height          =   195
            Left            =   5220
            TabIndex        =   16
            Top             =   330
            Width           =   480
         End
         Begin VB.Label lblMoney_Frame1 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "ราคาประมูล"
            Height          =   195
            Left            =   1260
            TabIndex        =   15
            Top             =   2190
            Width           =   810
         End
         Begin VB.Label lblAddress_Frame1 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "ชื่อและที่อยู่ผู้ซื้อ"
            Height          =   195
            Left            =   990
            TabIndex        =   14
            Top             =   1440
            Width           =   1080
         End
         Begin VB.Label lblPaymentType 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "ร้อยละการชำระ"
            Height          =   195
            Left            =   1005
            TabIndex        =   13
            Top             =   2580
            Width           =   1065
         End
         Begin VB.Label lblTax_Frame1 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "จำนวนเงินที่ค้างชำระ  "
            Height          =   195
            Left            =   585
            TabIndex        =   12
            Top             =   3360
            Width           =   1485
         End
         Begin VB.Label lblTotal_Frame1 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "รวมเงินที่ต้องชำระทั้งสิ้น"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   222
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   180
            TabIndex        =   11
            Top             =   2970
            Width           =   1890
         End
         Begin VB.Label lblBath 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "บาท"
            Height          =   195
            Index           =   0
            Left            =   4530
            TabIndex        =   10
            Top             =   2190
            Width           =   285
         End
         Begin VB.Label lblBath 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "บาท"
            Height          =   195
            Index           =   4
            Left            =   4530
            TabIndex        =   9
            Top             =   2970
            Width           =   285
         End
      End
      Begin EMS.SmartTextBox txtDispenserName 
         Height          =   315
         Left            =   1275
         TabIndex        =   19
         Top             =   4065
         Width           =   9930
         _ExtentX        =   17515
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
         Index           =   1
         Left            =   225
         TabIndex        =   20
         Top             =   4120
         Width           =   930
      End
   End
End
Attribute VB_Name = "ACCU224_2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private mLock As ClsLockUI
Private Const MODULE_NAME = "ACCU224_2"
Private Const SCREEN_ID = "ACCU224_2"
Private Const TITLE_NAME = "ACCU224_2"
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
Private sE13P126Flag As String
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

   txtP126DocNo.Locked = Not bVal
   cmdP126DocNo.Enabled = bVal
   txtDispenserName.Locked = Not bVal
   optCash.Enabled = bVal
   optCheqe.Enabled = bVal
   optTransfer.Enabled = bVal And mHavePermissionBankTransf
   cboBookBank.Enabled = bVal
   txtDuesAmt.Enabled = bVal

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
      If ctrl.name <> txtP126DocNo.name Then
         Call ClearControlData(ctrl)
      Else
         If bClearHeader Then
            Call ClearControlData(ctrl)
         End If
      End If
   Next ctrl

   txtP126DocNo.tag = ""
   optCash.value = True

   If mRevenueTypeId = "19" Or mRevenueTypeId = "20" Or mRevenueTypeId = "24" Then
      txtP126DocNo.Enabled = False
      lblInvoice_Frame1.ForeColor = CONST_TEXT_BLUE
   Else
      txtP126DocNo.Enabled = True
      lblInvoice_Frame1.ForeColor = CONST_TEXT_RED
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

Private Sub cboBookBank_Click()
On Error GoTo ErrHandle
   If optTransfer.value And cboBookBank.listindex <> -1 Then
      txtRvChequeNo.Text = Format_BookBankNo(mArrayBookBank(cboBookBank.listindex + 1, COL_BOOK_BANK.BOOK_BANK_NO))
   Else
      txtRvChequeNo.Text = ""
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboBookBank_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdP126DocNo_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim frm As frmACCS224_2s
   Set frm = New frmACCS224_2s
   frm.pBudgetYear = mBudgetYear
   frm.pRevenueTypeId = mRevenueTypeId
    frm.Show vbModal

   If frm.pCancel Then GoTo BEFORE_EXIT

   If txtTotalPrice.Text <> "" Then Call ClearField

   txtP126DocNo.Text = frm.pP126DocNo
   mDocBudgetYear = frm.pBudgetYear
   sE13P126Flag = frm.pE13P126Flag
   Call A2_GetDisposalForRcp

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdP126DocNo_Click")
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
   lblRvChequeNo.Caption = "เลขที่เช็ค"
   txtRvChequeNo.MaxLength = 8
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
   lblRvChequeNo.Caption = "เลขที่เช็ค"
   txtRvChequeNo.MaxLength = 8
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

Private Sub optTransfer_Click()
On Error GoTo ErrHandle
   lblRvChequeNo.Caption = "เลขที่บัญชี"
   txtRvChequeNo.MaxLength = 20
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
   txtDuesAmt.Enabled = optTransfer.value And bVal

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

Private Sub txtP126DocNo_Change()
On Error GoTo ErrHandle

   If txtTotalPrice.Text = "" Then GoTo BEFORE_EXIT
   Call ClearField

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtP126DocNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtP126DocNo_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyAscii <> vbKeyReturn Then GoTo BEFORE_EXIT
   sE13P126Flag = "N"
   Call A2_GetDisposalForRcp

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   If txtP126DocNo.Enabled Then txtP126DocNo.SetFocus
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtP126DocNo_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDuesAmt_Change()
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
   Call gErrhandler.LogError(MODULE_NAME, "txtDuesAmt_Change")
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
Dim cboBookBankSrhOptionType As String

   cboBank.Clear

   Call CloneCGridArray(mArray, mArrayBank)
   Call CopyCombo(cbo, cboBank)

   cboRvChequeType.Clear
   cboRvChequeType.AddItem "เช็คที่สั่งจ่ายคลัง"
   cboRvChequeType.AddItem "เช็คต่างธนาคาร / สาขา"

   mHavePermissionBankTransf = bHavePermissionBankTransf
   If gUser.IsOrgCenter Then
      cboBookBankSrhOptionType = "T"
   Else
      cboBookBankSrhOptionType = "V"
   End If

   Call LoadCboBookBank(cboBookBank, mArrayBookBank, cboBookBankSrhOptionType, gUser.ORG_ID, False, False)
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
   Call SetCtrlProperty(cmdP126DocNo, i)
   i = 0

   Call SetSmartTextBoxProperty(txtP126DocNo, i, , , 40)
   Call SetCtrlProperty(cmdP126DocNo, i)

   Call SetSmartTextBoxProperty(txtP126DocDate, i, True)
   Call SetSmartTextBoxProperty(txtBidderAddress, i, True)

   Call SetSmartTextBoxProperty(txtTotalPrice, i, True)
   Call SetSmartTextBoxProperty(txtPayPercent, i, True)
   Call SetSmartTextBoxProperty(txtPayAmt, i, True)
   Call SetSmartTextBoxProperty(txtRemainAmt, i, True)

   Call SetCtrlProperty(optCash, i)
   Call SetCtrlProperty(optCheqe, i)
   Call SetCtrlProperty(optTransfer, i)
   txtTotCash.TabIndex = i: i = i + 1: txtTotCash.InputStyle = eNormal: txtTotCash.alignment = vbRightJustify: txtTotCash.MaxLength = 0

   Call SetCtrlProperty(cboRvChequeType, i)
   Call SetCtrlProperty(cboBank, i)
   Call SetCtrlProperty(cboBookBank, i)
   Call SetSmartTextBoxProperty(txtRvChequeBrance, i, , , 50)
   Call SetSmartTextBoxProperty(txtRvChequeNo, i, , eNumberOnly, 20, Align_Left)
   Call SetCtrlProperty(mskDate, i)
   Call SetCtrlProperty(cmdDate, i)
   Call SetSmartTextBoxProperty(txtDuesAmt, i, , eCurrency)
   txtDuesAmt.Visible = False
   lblDuesAmt.Visible = False
   Label2(1).Visible = False
   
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

   If Not A2_GetDisposalReceipt(rcode, pSASD) Then GoTo BEFORE_EXIT

   Rebine = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Rebine")
   err.Raise gErrhandler.LastErrNo, "Rebine", gErrhandler.LastErrMsg
End Function

Public Function ValidateData() As Boolean
On Error GoTo ErrHandle

   If Not AccValidate_Lengh(Trim$(txtP126DocNo.Text), "เลขที่ พ.1-26", 1, 40, True) Then
      mLock.UnlockUI
      txtP126DocNo.SetFocus
      GoTo BEFORE_EXIT
   End If

   If txtP126DocNo.tag = "" Then
      If Not A2_GetDisposalForRcp Then
         mLock.UnlockUI
         txtP126DocNo.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If

'   If Not AccValidate_Date_Compare(ThaiDate(mRcpDate), txtP126DocDate.Text, "วันที่(ใบเสร็จ) ", "ลงวันที่(พ.1-26)", DATECMP_LESSER) Then
'      RaiseEvent InvlidPrecondition("mskDate")
'      GoTo BEFORE_EXIT
'   End If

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

         If StrToDbl(txtDuesAmt.Text) > 0 Then
            If val(Unformat_Money(txtPayAmt.Text)) <= val(Unformat_Money(txtDuesAmt.Text)) Then
               MsgBox "ค่าธรรมเนียมธนาคาร ต้องไม่มากกว่าหรือเท่ากับจำนวนเงินที่ชำระ", vbExclamation, MSG_TITLE_EXCLAMATION
               mLock.UnlockUI
               txtDuesAmt.SetFocus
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
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CLearChequeField")
   err.Raise gErrhandler.LastErrNo, "CLearChequeField", gErrhandler.LastErrMsg
End Sub

Private Sub CLearTransferField()
On Error GoTo ErrHandle
   cboBookBank.listindex = -1
   txtDuesAmt.Text = ""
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
   If Not SASDAddVar(gSaSc, pSASD, "REF_DOC_NO", Trim$(txtP126DocNo.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RCP_DATE", mRcpDate) Then GoTo BEFORE_EXIT
'   If Not SASDAddVar(gSaSc, pSASD, "RCP_AMT", Unformat_Money(txtPayAmt.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RCP_AMT", Unformat_Money(StrToDbl(txtPayAmt.Text) - StrToDbl(txtDuesAmt.Text))) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "PAY_TYPE", sPayType) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "BOOK_BANK_ID", mArrayBookBank(cboBookBank.listindex + 1, COL_BOOK_BANK.BOOK_BANK_ID)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DUES_AMT", Unformat_Money(Trim$(txtDuesAmt.Text))) Then GoTo BEFORE_EXIT

   If Trim$(txtP126DocDate.Text) <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "REF_DOC_DATE", DateDMY2YMD(Trim$(txtP126DocDate.Text))) Then GoTo BEFORE_EXIT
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

Public Function OnListWarning(refDocNo As String, e13Flag As String) As Boolean
On Error GoTo ErrHandle

   Call SetMode(Add)
   txtP126DocNo.Text = refDocNo
   sE13P126Flag = e13Flag
   Call A2_GetDisposalForRcp

   OnListWarning = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OnListWarning")
   err.Raise gErrhandler.LastErrNo, "OnListWarning", gErrhandler.LastErrMsg
End Function

Private Function A2_GetDisposalForRcp() As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim sAddr As OrgAddressType

   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not AccValidate_Lengh(txtP126DocNo.Text, "เลขที่ พ.1-26", 1, 40, True) Then
      mLock.UnlockUI
      If ChkSetFocus(txtP126DocNo) Then txtP126DocNo.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "P126_DOC_NO", txtP126DocNo.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REVENUE_TYPE_ID", mRevenueTypeId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "E13_P126_FLAG", sE13P126Flag) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A2_GetDisposalForRcp", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_Get(gSaSc, rcode, , , , "เลขที่ พ.1-26") Then GoTo BEFORE_EXIT

   txtP126DocNo.Text = gSaSc.SASDGetValue(rcode, "P126_DOC_NO")
   If gSaSc.SASDGetValue(rcode, "P126_ID") <> "" Then
      sE13P126Flag = "N"
      txtP126DocNo.tag = gSaSc.SASDGetValue(rcode, "P126_ID")

   ElseIf gSaSc.SASDGetValue(rcode, "PART_P126_ID") <> "" Then
      sE13P126Flag = "N"
      txtP126DocNo.tag = gSaSc.SASDGetValue(rcode, "PART_P126_ID")

   ElseIf gSaSc.SASDGetValue(rcode, "CUT_OFF_EQ_DOC_ID") <> "" Then
      sE13P126Flag = "N"
      txtP126DocNo.tag = gSaSc.SASDGetValue(rcode, "CUT_OFF_EQ_DOC_ID")

   ElseIf gSaSc.SASDGetValue(rcode, "CUT_BUILD_DOC_ID") <> "" Then
      sE13P126Flag = "N"
      txtP126DocNo.tag = gSaSc.SASDGetValue(rcode, "CUT_BUILD_DOC_ID")

   ElseIf gSaSc.SASDGetValue(rcode, "CUT_SURVEY_DOC_ID") <> "" Then
      sE13P126Flag = "N"
      txtP126DocNo.tag = gSaSc.SASDGetValue(rcode, "CUT_SURVEY_DOC_ID")

   ElseIf gSaSc.SASDGetValue(rcode, "OFF_P126_ID") <> "" Then
      sE13P126Flag = "Y"
      txtP126DocNo.tag = gSaSc.SASDGetValue(rcode, "OFF_P126_ID")

    ElseIf gSaSc.SASDGetValue(rcode, "SURVEY_P126_ID") <> "" Then
      sE13P126Flag = "Y"
      txtP126DocNo.tag = gSaSc.SASDGetValue(rcode, "SURVEY_P126_ID")

   End If

   txtP126DocDate.Text = ThaiDate(gSaSc.SASDGetValue(rcode, "P126_DOC_DATE"))
   txtTotalPrice.Text = Format_Money(gSaSc.SASDGetValue(rcode, "TOTAL_PRICE"))
   txtPayPercent.Text = gSaSc.SASDGetValue(rcode, "PAY_PERCENT")
   txtPayAmt.Text = Format_Money(gSaSc.SASDGetValue(rcode, "PAY_AMT"))
   txtRemainAmt.Text = Format_Money(gSaSc.SASDGetValue(rcode, "REMAIN_AMT"))
   txtDispenserName.Text = gSaSc.SASDGetValue(rcode, "DISPENSER_NAME")
   txtDisposalDocNo.Text = gSaSc.SASDGetValue(rcode, "DISPOSAL_DOC_NO")
   txtDisposalDocDate.Text = ThaiDate(gSaSc.SASDGetValue(rcode, "DISPOSAL_DOC_DATE"))
   txtDocBgYear.Text = gSaSc.SASDGetValue(rcode, "DOC_BUDGET_YEAR")

   sAddr.addrNo = gSaSc.SASDGetValue(rcode, "BIDDER_NO")
   sAddr.addrMoo = gSaSc.SASDGetValue(rcode, "BIDDER_MOO")
   sAddr.addrBuilding = gSaSc.SASDGetValue(rcode, "BIDDER_BUILDING")
   sAddr.addrRoad = gSaSc.SASDGetValue(rcode, "BIDDER_ROAD")
   sAddr.addrSoi = gSaSc.SASDGetValue(rcode, "BIDDER_SOI")
   sAddr.addrTumbon = gSaSc.SASDGetValue(rcode, "BIDDER_TUMBON")
   sAddr.addrAmphur = gSaSc.SASDGetValue(rcode, "BIDDER_AMPHUR")
   sAddr.addrPrvName = gSaSc.SASDGetValue(rcode, "BIDDER_PROVINCE")

   If InStr(sAddr.addrPrvName, "กรุงเทพ") <> 0 Or InStr(sAddr.addrPrvName, "กทม.") <> 0 Then
      sAddr.addrPrvCode = "P2"
   Else
      sAddr.addrPrvCode = "-"
   End If

   txtBidderAddress.Text = txtDispenserName.Text & "  " & Format_Address(sAddr, SHORT_ADDR)
   Call OnMoneyChange

   A2_GetDisposalForRcp = True

BEFORE_EXIT:

   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "A2_GetDisposalForRcp")
   err.Raise gErrhandler.LastErrNo, "A2_GetDisposalForRcp", gErrhandler.LastErrMsg
End Function

Private Function AddVar_Ins(pSASD As Long) As Boolean
On Error GoTo ErrHandle
   Dim sPayType As String
   Dim sRvChequeType As String
   Dim sDisposalType As String
'รูปแบบการชำระ
'CS = เงินสด
'CQ = เช็ค
'TF = เช็ค - เงินโอน
'BO = โอนเงิน

   If optCash.value Then
      sPayType = "CS"
   ElseIf optCheqe.value And cboRvChequeType.listindex <> 2 Then
      sPayType = "CQ"
   ElseIf optCheqe.value And cboRvChequeType.listindex = 2 Then
      sPayType = "TF"
   ElseIf optTransfer.value Then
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

   Select Case mRevenueTypeId
      Case "3"
         sDisposalType = "EQ"
      Case "4"
         sDisposalType = "PT"
      Case "19"
         sDisposalType = "CE"
      Case "20"
         sDisposalType = "CB"
      Case "24"
         sDisposalType = "SV"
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
   If sPayType = "CQ" Then
      If Not SASDAddVar(gSaSc, pSASD, "RV_CHEQUE_NO", Trim$(txtRvChequeNo.Text)) Then GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, pSASD, "RV_CHEQUE_DATE", DateDMY2YMD(mskDate.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BANK_ID", mArrayBank(cboBank.listindex + 1, COL_BANK.C_BANK_ID)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RV_CHEQUE_BRANCE", Trim$(txtRvChequeBrance.Text)) Then GoTo BEFORE_EXIT

   'Input Bank Transfer
   If Not SASDAddVar(gSaSc, pSASD, "BOOK_BANK_ID", mArrayBookBank(cboBookBank.listindex + 1, COL_BOOK_BANK.BOOK_BANK_ID)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DUES_AMT", Unformat_Money(Trim$(txtDuesAmt.Text))) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "DISPOSAL_TYPE", sDisposalType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "P126_ID", IIf(mRevenueTypeId = "3", txtP126DocNo.tag, "")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "PART_P126_ID", IIf(mRevenueTypeId = "4", txtP126DocNo.tag, "")) Then GoTo BEFORE_EXIT

   If sE13P126Flag = "N" Then
      If Not SASDAddVar(gSaSc, pSASD, "CUT_OFF_EQ_DOC_ID", IIf(mRevenueTypeId = "19", txtP126DocNo.tag, "")) Then GoTo BEFORE_EXIT
   Else
      If Not SASDAddVar(gSaSc, pSASD, "OFF_P126_ID", IIf(mRevenueTypeId = "19", txtP126DocNo.tag, "")) Then GoTo BEFORE_EXIT
   End If

   If Not SASDAddVar(gSaSc, pSASD, "CUT_BUILD_DOC_ID", IIf(mRevenueTypeId = "20", txtP126DocNo.tag, "")) Then GoTo BEFORE_EXIT

   If sE13P126Flag = "N" Then
      If Not SASDAddVar(gSaSc, pSASD, "CUT_SURVEY_DOC_ID", IIf(mRevenueTypeId = "24", txtP126DocNo.tag, "")) Then GoTo BEFORE_EXIT
   Else
      If Not SASDAddVar(gSaSc, pSASD, "SURVEY_P126_ID", IIf(mRevenueTypeId = "24", txtP126DocNo.tag, "")) Then GoTo BEFORE_EXIT
   End If

   If Not SASDAddVar(gSaSc, pSASD, "PAY_PERCENT", Trim$(txtPayPercent.Text)) Then GoTo BEFORE_EXIT

   If Not mClsJourna.AddVar_InsAcc(pSASD) Then GoTo BEFORE_EXIT

   AddVar_Ins = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddVar_Ins")
   err.Raise gErrhandler.LastErrNo, "AddVar_Ins", gErrhandler.LastErrMsg
End Function

Public Function A2_InsDisposalReceipt(pSASD As Long) As Boolean
On Error GoTo ErrHandle
   Dim rcode As Long
   Dim completeFlag As String

   If Not ShowLookUPAcc Then GoTo BEFORE_EXIT
   If Not AddVar_Ins(pSASD) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A2_InsDisposalReceipt", pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT

   completeFlag = gSaSc.SASDGetValue(rcode, "COMPLETE_FLAG")
   mRcpNo = gSaSc.SASDGetValue(rcode, "RCP_NO")

   If completeFlag = FLAG_Y Then
      MsgBox "เอกสาร พ.1-26 เลขที่ " & txtP126DocNo.Text & " มีการจ่ายเงินครบแล้ว กรุณาทำการบันทึกคืนเงินหลักประกันสู้ราคาด้วย", vbOKOnly, "แจ้งเตือน"
   End If

   A2_InsDisposalReceipt = True
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "A2_InsDisposalReceipt")
   err.Raise gErrhandler.LastErrNo, "A2_InsDisposalReceipt", gErrhandler.LastErrMsg
End Function

Private Function A2_GetDisposalReceipt(ByRef rcode As Long, ByRef pSASD As Long) As Boolean
On Error GoTo ErrHandle
   Dim Row As Long
   Dim rvChqType As String
   Dim bankName As String
   Dim sRemainAmt As String
   Dim strBookBankName As String
   Dim strBookBankNo As String
   Dim strDepositExcqID As String

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CENTER", gUser.ORG_CENTER) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RCP_NO", mRcpNo) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A2_GetDisposalReceipt", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   mRCode = rcode
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   txtP126DocNo.Text = gSaSc.SASDGetValue(rcode, "P126_DOC_NO")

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

   txtP126DocDate.Text = ThaiDate(gSaSc.SASDGetValue(rcode, "P126_DOC_DATE"))
   txtTotalPrice.Text = Format_Money(gSaSc.SASDGetValue(rcode, "TOTAL_PRICE"))
   txtPayPercent.Text = gSaSc.SASDGetValue(rcode, "PAY_PERCENT")
   txtPayAmt.Text = Format_Money(gSaSc.SASDGetValue(rcode, "RCP_AMT"))

   sRemainAmt = gSaSc.SASDGetValue(rcode, "REMAIN_AMT")
   If sRemainAmt = "" Then sRemainAmt = "0"

   txtRemainAmt.Text = Format_Money(sRemainAmt)
   txtDisposalDocNo.Text = gSaSc.SASDGetValue(rcode, "DISPOSAL_DOC_NO")
   txtDisposalDocDate.Text = ThaiDate(gSaSc.SASDGetValue(rcode, "DISPOSAL_DOC_DATE"))
   txtDocBgYear.Text = gSaSc.SASDGetValue(rcode, "DOC_BUDGET_YEAR")
   txtBidderAddress.Text = gSaSc.SASDGetValue(rcode, "BIDDER_NANE")
   txtDispenserName.Text = gSaSc.SASDGetValue(rcode, "DISPENSER_NAME")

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

   mskDate.Text = IIf(gSaSc.SASDGetValue(rcode, "RV_CHEQUE_DATE") <> "", ThaiDate(gSaSc.SASDGetValue(rcode, "RV_CHEQUE_DATE")), gConstMskDate)

   If gSaSc.SASDGetValue(rcode, "BOOK_BANK_ID") <> "" Then
      txtDuesAmt.Text = Format_Money(gSaSc.SASDGetValue(rcode, "DUES_AMT"))
   End If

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

   If mPayType = "CQ" Then
      lblRvChequeNo.Caption = "เลขที่เช็ค"
      txtRvChequeNo.Text = gSaSc.SASDGetValue(rcode, "RV_CHEQUE_NO")
   ElseIf (mPayType = "TF" Or mPayType = "BO") Then
      lblRvChequeNo.Caption = "เลขที่บัญชี"
      txtRvChequeNo.Text = Format_BookBankNo(strBookBankNo)
   Else
      lblRvChequeNo.Caption = "เลขที่เช็ค"
   End If

   Call OnMoneyChange
   A2_GetDisposalReceipt = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "A2_GetDisposalReceipt")
   err.Raise gErrhandler.LastErrNo, "A2_GetDisposalReceipt", gErrhandler.LastErrMsg
End Function
