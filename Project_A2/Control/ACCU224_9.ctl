VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.UserControl ACCU224_9 
   BackStyle       =   0  'Transparent
   ClientHeight    =   8130
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   12705
   LockControls    =   -1  'True
   ScaleHeight     =   8130
   ScaleWidth      =   12705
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
         Height          =   3675
         Left            =   7710
         TabIndex        =   16
         Top             =   240
         Width           =   3555
         Begin VB.ComboBox cboBookBank 
            Height          =   315
            Left            =   990
            Style           =   2  'Dropdown List
            TabIndex        =   55
            Top             =   1680
            Width           =   2490
         End
         Begin VB.OptionButton optTransfer 
            BackColor       =   &H00E8EFE0&
            Caption         =   "โอนเงิน"
            Height          =   255
            Left            =   2370
            TabIndex        =   53
            Top             =   645
            Width           =   945
         End
         Begin VB.ComboBox cboRvChequeType 
            Height          =   315
            Left            =   990
            Style           =   2  'Dropdown List
            TabIndex        =   21
            Top             =   960
            Width           =   2145
         End
         Begin VB.OptionButton optCheqe 
            BackColor       =   &H00E8EFE0&
            Caption         =   " เช็ค"
            Height          =   255
            Left            =   1350
            TabIndex        =   20
            Top             =   645
            Width           =   825
         End
         Begin VB.OptionButton optCash 
            BackColor       =   &H00E8EFE0&
            Caption         =   "เงินสด"
            Height          =   255
            Left            =   210
            TabIndex        =   19
            Top             =   645
            Value           =   -1  'True
            Width           =   855
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Left            =   2160
            Style           =   1  'Graphical
            TabIndex        =   18
            TabStop         =   0   'False
            Top             =   2790
            Width           =   375
         End
         Begin VB.ComboBox cboBank 
            Height          =   315
            Left            =   990
            Style           =   2  'Dropdown List
            TabIndex        =   17
            Top             =   1320
            Width           =   2490
         End
         Begin EMS.SmartTextBox txtRvChequeBrance 
            Height          =   315
            Left            =   990
            TabIndex        =   22
            Top             =   2040
            Width           =   2460
            _ExtentX        =   4339
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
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
            Left            =   990
            TabIndex        =   23
            Top             =   2400
            Width           =   2100
            _ExtentX        =   3704
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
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
            Left            =   990
            TabIndex        =   24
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
            Left            =   1680
            TabIndex        =   25
            Top             =   3150
            Width           =   1410
            _ExtentX        =   2487
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16711680
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
            Id              =   ""
            ForeColor       =   16711680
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
         Begin EMS.SmartTextBox txtTotCash 
            Height          =   315
            Left            =   1350
            TabIndex        =   26
            TabStop         =   0   'False
            Top             =   270
            Width           =   1740
            _ExtentX        =   3069
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16711680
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
         Begin VB.Label lblBookBank 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "โอนเข้าบัญชี"
            Height          =   195
            Left            =   45
            TabIndex        =   56
            Top             =   1740
            Width           =   885
         End
         Begin VB.Label Label5 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "จำนวนเงินที่ชำระ"
            Height          =   195
            Left            =   60
            TabIndex        =   54
            Top             =   330
            Width           =   1215
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "บาท"
            Height          =   195
            Index           =   2
            Left            =   3165
            TabIndex        =   34
            Top             =   330
            Width           =   285
         End
         Begin VB.Label lblBank 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "เช็คธนาคาร"
            Height          =   195
            Left            =   105
            TabIndex        =   33
            Top             =   1380
            Width           =   825
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "บาท"
            Height          =   195
            Index           =   1
            Left            =   3165
            TabIndex        =   32
            Top             =   3210
            Width           =   285
         End
         Begin VB.Label lblDuesAmt 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "ค่าธรรมเนียมธนาคาร"
            Height          =   195
            Left            =   105
            TabIndex        =   31
            Top             =   3210
            Width           =   1515
         End
         Begin VB.Label lblDate 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "ลงวันที่"
            Height          =   195
            Left            =   450
            TabIndex        =   30
            Top             =   2850
            Width           =   480
         End
         Begin VB.Label lblRvChequeNo 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่เช็ค"
            Height          =   195
            Left            =   105
            TabIndex        =   29
            Top             =   2460
            Width           =   825
         End
         Begin VB.Label lblRvChequeBrance 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "สาขา"
            Height          =   195
            Left            =   600
            TabIndex        =   28
            Top             =   2100
            Width           =   330
         End
         Begin VB.Label lblRvChequeType 
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "ประเภทเช็ค"
            Height          =   195
            Left            =   75
            TabIndex        =   27
            Top             =   1020
            Width           =   855
         End
      End
      Begin VB.Frame Frame15 
         BackColor       =   &H00E8EFE0&
         Caption         =   "รายละเอียดการชำระ"
         Height          =   3675
         Left            =   75
         TabIndex        =   1
         Top             =   240
         Width           =   7605
         Begin VB.ComboBox cboReturnLivingType 
            Height          =   315
            Left            =   4635
            Style           =   2  'Dropdown List
            TabIndex        =   51
            Top             =   1320
            Width           =   2145
         End
         Begin VB.CheckBox chkRetLiving 
            BackColor       =   &H00E8EFE0&
            Caption         =   "ส่งคืนค่าครองชีพ"
            CausesValidation=   0   'False
            Height          =   225
            Left            =   5715
            TabIndex        =   50
            Top             =   1710
            Width           =   1455
         End
         Begin VB.CheckBox chkRetSalary 
            BackColor       =   &H00E8EFE0&
            Caption         =   "ส่งคืนค่าจ้าง"
            Height          =   225
            Left            =   1995
            TabIndex        =   49
            Top             =   1710
            Width           =   2685
         End
         Begin EMS.SmartTextBox txtTotalRcpAmt 
            Height          =   315
            Left            =   1995
            TabIndex        =   48
            Top             =   3120
            Width           =   1785
            _ExtentX        =   3149
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
            Id              =   ""
            ForeColor       =   16711680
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
         Begin EMS.SmartTextBox txtTotalLivingAmt 
            Height          =   315
            Left            =   5715
            TabIndex        =   46
            Top             =   2760
            Width           =   1785
            _ExtentX        =   3149
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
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
         Begin EMS.SmartTextBox txtLivingAmt 
            Height          =   315
            Left            =   5715
            TabIndex        =   44
            Top             =   2040
            Width           =   1785
            _ExtentX        =   3149
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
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
         Begin VB.CommandButton cmdReqNo 
            Caption         =   "..."
            Height          =   315
            Left            =   7140
            TabIndex        =   42
            Top             =   2400
            Width           =   375
         End
         Begin EMS.SmartTextBox txtReqNo 
            Height          =   315
            Left            =   5715
            TabIndex        =   41
            TabStop         =   0   'False
            Top             =   2400
            Width           =   1425
            _ExtentX        =   2514
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
            Locked          =   -1  'True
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
         Begin VB.ComboBox cboStpMonth 
            Height          =   315
            Left            =   1995
            Style           =   2  'Dropdown List
            TabIndex        =   5
            Top             =   240
            Width           =   1275
         End
         Begin EMS.SmartTextBox txtTotalSalaryAmt 
            Height          =   315
            Left            =   1995
            TabIndex        =   2
            Top             =   2760
            Width           =   1785
            _ExtentX        =   3149
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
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
         Begin EMS.SmartTextBox txtAbsenceQty 
            Height          =   315
            Left            =   1995
            TabIndex        =   3
            Top             =   2400
            Width           =   780
            _ExtentX        =   1376
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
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
         Begin EMS.SmartTextBox txtSalaryAmt 
            Height          =   315
            Left            =   1995
            TabIndex        =   4
            Top             =   2040
            Width           =   1785
            _ExtentX        =   3149
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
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
         Begin EMS.SmartTextBox txtStpYear 
            Height          =   315
            Left            =   3540
            TabIndex        =   6
            Top             =   240
            Width           =   750
            _ExtentX        =   1323
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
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
         Begin EMS.ComboSelect cboEmpName 
            Height          =   315
            Left            =   1995
            TabIndex        =   37
            Top             =   600
            Width           =   3510
            _ExtentX        =   6191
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
         Begin EMS.SmartTextBox txtEmpPos 
            Height          =   315
            Left            =   1995
            TabIndex        =   38
            Top             =   960
            Width           =   3510
            _ExtentX        =   6191
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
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
         Begin MSMask.MaskEdBox mskCardId 
            Height          =   315
            Left            =   1995
            TabIndex        =   39
            Top             =   1320
            Width           =   1695
            _ExtentX        =   2990
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   17
            Mask            =   "#-####-#####-##-#"
            PromptChar      =   "_"
         End
         Begin VB.Label lblLivingFlag 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ประเภท"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   3960
            TabIndex        =   52
            Top             =   1380
            Width           =   555
         End
         Begin VB.Label Label7 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "รวมจำนวนเงินที่ต้องชำระ"
            Height          =   195
            Left            =   165
            TabIndex        =   47
            Top             =   3180
            Width           =   1785
         End
         Begin VB.Label lblSendLivingMoney 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ค่าครองชีพที่ต้องส่งคืน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   4140
            TabIndex        =   45
            Top             =   2820
            Width           =   1530
         End
         Begin VB.Label lblLiving 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ฐานคำนวณค่าครองชีพ"
            ForeColor       =   &H00000000&
            Height          =   225
            Left            =   4095
            TabIndex        =   43
            Top             =   2100
            Width           =   1575
         End
         Begin VB.Label Label4 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "อ้างอิงฎีกาเลขที่"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   4605
            TabIndex        =   40
            Top             =   2460
            Width           =   1065
         End
         Begin VB.Label lblUser 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "ชื่อลูกจ้าง/พนักงานราชการ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   90
            TabIndex        =   15
            Top             =   660
            Width           =   1860
         End
         Begin VB.Label lblYear 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   " / "
            Height          =   195
            Left            =   3285
            TabIndex        =   14
            Top             =   300
            Width           =   135
         End
         Begin VB.Label lblMonth 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "เดือน / ปี"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   1290
            TabIndex        =   13
            Top             =   300
            Width           =   660
         End
         Begin VB.Label lblSalary 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "ฐานคำนวณค่าจ้าง"
            ForeColor       =   &H00000000&
            Height          =   200
            Left            =   720
            TabIndex        =   12
            Top             =   2100
            Width           =   1230
         End
         Begin VB.Label lblDay 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "จำนวนวันที่หยุดงาน"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   555
            TabIndex        =   11
            Top             =   2460
            Width           =   1395
         End
         Begin VB.Label lblSendMoney 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "เงินค่าจ้างที่ต้องส่งคืน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   495
            TabIndex        =   10
            Top             =   2820
            Width           =   1455
         End
         Begin VB.Label lblPosition 
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   1335
            TabIndex        =   9
            Top             =   1020
            Width           =   615
         End
         Begin VB.Label Label3 
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "วัน"
            Height          =   195
            Left            =   2865
            TabIndex        =   8
            Top             =   2460
            Width           =   255
         End
         Begin VB.Label lblPayment_Frame2 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "เลขประจำตัวประชาชน"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   390
            TabIndex        =   7
            Top             =   1380
            Width           =   1560
         End
      End
      Begin EMS.SmartTextBox txtDispenserName 
         Height          =   315
         Left            =   1230
         TabIndex        =   35
         Top             =   4020
         Width           =   9975
         _ExtentX        =   17595
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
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
         Left            =   210
         TabIndex        =   36
         Top             =   4020
         Width           =   930
      End
   End
End
Attribute VB_Name = "ACCU224_9"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private mLock As ClsLockUI
Private Const MODULE_NAME = "ACCU224_9"
Private Const SCREEN_ID = "ACCU224_9"
Private Const TITLE_NAME = "ACCU224_9"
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

Private mReturnSalaryAmt As String
Private mReturnLivingAmt As String
Private mLivingFlag As String
Private gReqAmt As String

Private sReqId As String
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

   cboStpMonth.Enabled = bVal
   cboEmpName.Enabled = bVal
   txtEmpPos.Locked = Not bVal
   mskCardId.Enabled = bVal

   chkRetLiving.Enabled = bVal
   chkRetSalary.Enabled = bVal


   txtSalaryAmt.Locked = Not (bVal And chkRetSalary.value)
   txtTotalSalaryAmt.Locked = Not (bVal And chkRetSalary.value)
   txtAbsenceQty.Locked = Not (bVal And (chkRetSalary.value Or chkRetLiving.value))
'   txtSalaryAmt.Locked = Not (bVal And chkRetLiving.value)
   txtLivingAmt.Locked = Not (bVal And chkRetLiving.value)
   txtTotalLivingAmt.Locked = Not (bVal And chkRetLiving.value)
   cboReturnLivingType.Enabled = bVal 'And chkRetLiving.value

'   txtReqNo.Locked = Not bVal
   cmdReqNo.Enabled = bVal

   txtDispenserName.Locked = Not bVal

   optCash.Enabled = bVal
   optCheqe.Enabled = bVal
   optTransfer.Enabled = bVal
   bVal = optCheqe.value And bVal
   cboRvChequeType.Enabled = bVal
   cboBank.Enabled = bVal
   cboBookBank.Enabled = bVal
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

Private Sub OncboStpMonthChange()
On Error GoTo ErrHandle
   
   Dim sMonth As String
   
   Call GetIndexOfCboBudgetMonth(cboStpMonth, sMonth)
   
   If val(sMonth) >= 10 Then
      txtStpYear.Text = val(mBudgetYear) - 1
   Else
      txtStpYear.Text = mBudgetYear
   End If
   
'   txtAbsenceQty.Text = ""
   txtReqNo.Text = ""
   Call OnMoneyChange
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OncboStpMonthChange")
   err.Raise gErrhandler.LastErrNo, "OncboStpMonthChange", gErrhandler.LastErrMsg
End Sub

Private Sub OncboReturnLivingTypeChange()
On Error GoTo ErrHandle
   
   If cboReturnLivingType.Text = "พนักงานทุนหมุนเวียน" Then
      chkRetSalary.Caption = "ส่งคืนค่าตอบแทนฯ"
      lblSalary.Caption = "ฐานคำนวณค่าตอบแทนฯ"
      lblSendMoney.Caption = "ค่าตอบแทนฯ ที่ต้องส่งคืน"
   Else
      chkRetSalary.Caption = "ส่งคืนค่าจ้าง"
      lblSalary.Caption = "ฐานคำนวณค่าจ้าง"
      lblSendMoney.Caption = "ค่าจ้างที่ต้องส่งคืน"
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OncboReturnLivingTypeChange")
   err.Raise gErrhandler.LastErrNo, "OncboReturnLivingTypeChange", gErrhandler.LastErrMsg
End Sub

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
   Call gErrhandler.LogError(MODULE_NAME, "cboBookbank_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboEmpName_Change()
On Error GoTo ErrHandle

   txtEmpPos.Text = cboEmpName.Position
   mskCardId.Text = IIf(cboEmpName.cardId <> "", Format_CardID(cboEmpName.cardId), gConstCardIDFormat)
   
   txtDispenserName.Text = cboEmpName.Text
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboEmpName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboEmpName_Click()
On Error GoTo ErrHandle
   
   txtEmpPos.Text = cboEmpName.Position
   mskCardId.Text = IIf(cboEmpName.cardId <> "", Format_CardID(cboEmpName.cardId), gConstCardIDFormat)
   
   txtDispenserName.Text = cboEmpName.Text
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboEmpName_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboReturnLivingType_Click()
On Error GoTo ErrHandle

   Call OncboReturnLivingTypeChange
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboReturnLivingType_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboStpMonth_Click()
On Error GoTo ErrHandle

   Call OncboStpMonthChange
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboStpMonth_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub chkRetLiving_Onclick()
On Error GoTo ErrHandle

   If chkRetLiving.value = 1 Then
      txtLivingAmt.Locked = False: txtLivingAmt.Enabled = True
      txtTotalLivingAmt.Locked = False: txtTotalLivingAmt.Enabled = True
      txtAbsenceQty.Locked = False: txtAbsenceQty.Enabled = True
      lblLiving.ForeColor = &HFF0000
      lblSendLivingMoney.ForeColor = &HFF0000
'      cboReturnLivingType.Enabled = True
'      If cboReturnLivingType.listindex < 0 And cboReturnLivingType.ListCount > 0 Then
'         cboReturnLivingType.listindex = 0
'      End If
   Else
      txtLivingAmt.Text = ""
      txtLivingAmt.Locked = True: txtLivingAmt.Enabled = False
      txtTotalLivingAmt.Text = ""
      txtTotalLivingAmt.Locked = True: txtLivingAmt.Enabled = False
      lblLiving.ForeColor = &H0&
      lblSendLivingMoney.ForeColor = &H0&
      If Not chkRetSalary.value = 1 Then
         txtAbsenceQty.Locked = True: txtAbsenceQty.Enabled = False
      End If
      
'      cboReturnLivingType.Enabled = False
'      If cboReturnLivingType.listindex >= 0 Then
'         cboReturnLivingType.listindex = -1
'      End If
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "chkRtLv_Onclick")
   err.Raise gErrhandler.LastErrNo, "chkRtLv_Onclick", gErrhandler.LastErrMsg
End Sub

Private Sub chkRetLiving_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call chkRetLiving_Onclick

BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "chkRtLv_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub chkRetSalary_OnClick()
On Error GoTo ErrHandle

   If chkRetSalary.value = 1 Then
      txtSalaryAmt.Locked = False: txtSalaryAmt.Enabled = True
      txtTotalSalaryAmt.Locked = False: txtTotalSalaryAmt.Enabled = True
      txtAbsenceQty.Locked = False: txtAbsenceQty.Enabled = True
      lblSalary.ForeColor = &HFF0000
      lblSendMoney.ForeColor = &HFF0000
   Else
      txtSalaryAmt.Text = ""
      txtSalaryAmt.Locked = True
      txtTotalSalaryAmt.Text = ""
      txtTotalSalaryAmt.Locked = True
      lblSalary.ForeColor = &H0&
      lblSendMoney.ForeColor = &H0&
      If Not chkRetLiving.value = 1 Then
         txtAbsenceQty.Locked = True: txtAbsenceQty.Enabled = False
      End If
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "chkRtRent_OnClick")
   err.Raise gErrhandler.LastErrNo, "chkRtRent_OnClick", gErrhandler.LastErrMsg
End Sub

Private Sub chkRetSalary_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call chkRetSalary_OnClick
   
BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "chkRtRent_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdReqNo_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
  If Not AccValidate_Lengh(cboStpMonth.Text, "เดือน / ปี", 1, 20, True) Then
      mLock.UnlockUI
      If ChkSetFocus(cboStpMonth) Then cboStpMonth.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   Dim sMonth As String
   Dim frm As frmACCS224_9s
   Set frm = New frmACCS224_9s
   Call GetIndexOfCboBudgetMonth(cboStpMonth, sMonth)
   frm.pReqMonth = sMonth
   frm.pReqYear = Trim$(txtStpYear.Text)
   frm.pBudgetYear = mBudgetYear
   
   Load frm

   frm.Show vbModal

   If frm.pCancel Then GoTo BEFORE_EXIT
   sReqId = frm.pReqId
   txtReqNo.Text = frm.pReqNo
   gReqAmt = frm.pReqAmt
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdReqNo_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskCardId_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskCardId)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskCardId_GotFocus")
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

Private Sub OnOptMoneyTypeChange(bVal As Boolean)
On Error GoTo ErrHandle
Dim sColor As String
   If optCash.value Then
      sColor = vbBlack
      lblBookBank.ForeColor = sColor
   ElseIf optCheqe.value Then
      sColor = &HFF0000
      lblBookBank.ForeColor = vbBlack
      lblRvChequeNo.Caption = "เลขที่เช็ค"
      txtRvChequeNo.MaxLength = 8
   ElseIf optTransfer.value Then
      sColor = vbBlack
      lblBookBank.ForeColor = &HFF0000
      lblRvChequeNo.Caption = "เลขที่บัญชี"
      txtRvChequeNo.MaxLength = 20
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

   txtTotCash.Text = txtTotalRcpAmt.Text

'   Call OnMoneyChange

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OnOptMoneyTypeChange")
   err.Raise gErrhandler.LastErrNo, "OnOptMoneyTypeChange", gErrhandler.LastErrMsg
End Sub

Private Sub txtAbsenceQty_Change()
On Error GoTo ErrHandle

   Call OnMoneyChange
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtAbsenceQty_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub txtLivingAmt_Change()
On Error GoTo ErrHandle

'   Call OnMoneyChange
   Dim sMonth As String
   Dim dblTotalRcpMoney As Double
   Dim dblLivingAmt As Double

   Dim dblAbsenseQty As Double
   Dim lngDaysInMonth As Long

   Call GetIndexOfCboBudgetMonth(cboStpMonth, sMonth)
   If sMonth = "" Then GoTo BEFORE_EXIT

   dblAbsenseQty = StrToDbl(txtAbsenceQty.Text)
   lngDaysInMonth = GetDayInMonth(sMonth)

   dblLivingAmt = Round(((StrToDbl(txtLivingAmt.Text) / lngDaysInMonth) * dblAbsenseQty), 2)
   dblTotalRcpMoney = Round((dblLivingAmt + val(Unformat_Money(txtTotalSalaryAmt.Text))), 2)
   txtTotalLivingAmt.Text = Format_Money(CStr(dblLivingAmt))
   txtTotalRcpAmt.Text = Format_Money(str(dblTotalRcpMoney))

   mReturnSalaryAmt = Unformat_Money(txtTotalSalaryAmt.Text)
   mReturnLivingAmt = Unformat_Money(txtTotalLivingAmt.Text)

   txtTotCash.Text = txtTotalRcpAmt.Text

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtLvExp_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtSalaryAmt_Change()
On Error GoTo ErrHandle
   
'   Call OnMoneyChange
   Dim sMonth As String
   Dim dblTotalRcpMoney As Double
   Dim dblSalaryAmt As Double
   
   Dim dblAbsenseQty As Double
   Dim lngDaysInMonth As Long
   
   Call GetIndexOfCboBudgetMonth(cboStpMonth, sMonth)
   If sMonth = "" Then GoTo BEFORE_EXIT

   dblAbsenseQty = StrToDbl(txtAbsenceQty.Text)
   lngDaysInMonth = GetDayInMonth(sMonth)
   
   dblSalaryAmt = Round(((StrToDbl(txtSalaryAmt.Text) / lngDaysInMonth) * dblAbsenseQty), 2)
   dblTotalRcpMoney = Round((dblSalaryAmt + val(Unformat_Money(txtTotalLivingAmt.Text))), 2)
   txtTotalSalaryAmt.Text = Format_Money(CStr(dblSalaryAmt))
   txtTotalRcpAmt.Text = Format_Money(str(dblTotalRcpMoney))
   
   mReturnSalaryAmt = Unformat_Money(txtTotalSalaryAmt.Text)
   mReturnLivingAmt = Unformat_Money(txtTotalLivingAmt.Text)

   txtTotCash.Text = txtTotalRcpAmt.Text

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtSalaryAmt_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtStpYear_KeyPress(KeyAscii As Integer)
   On Error GoTo ErrHandle
      txtReqNo.Text = ""
      Call OnMoneyChange

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtStpYear_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtTotalLivingAmt_Change()
On Error GoTo ErrHandle

   txtTotalRcpAmt.Text = Format_Money(str(val(Unformat_Money(txtTotalSalaryAmt.Text)) + val(Unformat_Money(txtTotalLivingAmt.Text))))

   mReturnLivingAmt = Unformat_Money(txtTotalLivingAmt.Text)

   txtTotCash.Text = txtTotalRcpAmt.Text

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtTotalSalaryAmt_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtTotalRcpAmt_Change()
On Error GoTo ErrHandle
'   Call OnMoneyChange
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtTotalRcpAmt_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtTotalSalaryAmt_Change()
On Error GoTo ErrHandle

   txtTotalRcpAmt.Text = Format_Money(str(val(Unformat_Money(txtTotalSalaryAmt.Text)) + val(Unformat_Money(txtTotalLivingAmt.Text))))

   mReturnSalaryAmt = Unformat_Money(txtTotalSalaryAmt.Text)

   txtTotCash.Text = txtTotalRcpAmt.Text

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtTotalSalaryAmt_Change")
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
   Call LoadComboBudgetMonth(cboStpMonth)

   Call AccLstOfficerComboSelect(cboEmpName, False)

   cboRvChequeType.Clear
   cboRvChequeType.AddItem "เช็คที่สั่งจ่ายคลัง"
   cboRvChequeType.AddItem "เช็คต่างธนาคาร / สาขา"

   cboReturnLivingType.Clear
   cboReturnLivingType.AddItem ("ลูกจ้าง") 'E = 0
   cboReturnLivingType.AddItem ("พนักงานทุนหมุนเวียน") 'C = 1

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
   Call SetCtrlProperty(cboStpMonth, i)
   Call SetSmartTextBoxProperty(txtStpYear, i, , eNumberOnly, 4)
   Call SetCtrlProperty(cboEmpName, i)
   Call SetSmartTextBoxProperty(txtEmpPos, i, , , 100)
   Call SetCtrlProperty(mskCardId, i)

   Call SetCtrlProperty(chkRetSalary, i)
   Call SetCtrlProperty(chkRetLiving, i)
   Call SetCtrlProperty(cboReturnLivingType, i)

   Call SetSmartTextBoxProperty(txtSalaryAmt, i, , eCurrency, , , , , True)
   Call SetSmartTextBoxProperty(txtLivingAmt, i, , eCurrency, , , , , True)
   Call SetSmartTextBoxProperty(txtAbsenceQty, i, , eCurrency, , , , , True)
   txtAbsenceQty.MaxLength = 5
   txtAbsenceQty.MaxValue = 99.99

'   Call SetSmartTextBoxProperty(txtReqNo, i, , , 20)
   Call SetCtrlProperty(cmdReqNo, i)
   Call SetSmartTextBoxProperty(txtTotalSalaryAmt, i, , eCurrency, , , , , True)
   Call SetSmartTextBoxProperty(txtTotalLivingAmt, i, , eCurrency, , , , , True)
   Call SetSmartTextBoxProperty(txtTotalRcpAmt, i, True, eCurrency, , Align_Right, , , True)

   txtSalaryAmt.Enabled = False
   txtAbsenceQty.Enabled = False
   txtLivingAmt.Enabled = False
   cboReturnLivingType.Enabled = False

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
   Call SetSmartTextBoxProperty(txtDuesAmt, i, , eCurrency, 0, Align_Right, , , True)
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

   If Not A2_GetStipendReceipt(rcode, pSASD) Then GoTo BEFORE_EXIT
   
   Rebine = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Rebine")
   err.Raise gErrhandler.LastErrNo, "Rebine", gErrhandler.LastErrMsg
End Function


Public Function ValidateData() As Boolean
On Error GoTo ErrHandle
   Dim sMonth As String
   Dim sRcpAmt As Double
   Dim sReqAmt As Double
   Dim bgYear As Integer
   Dim stpYear As Integer

   bgYear = val(mBudgetYear)
   stpYear = val(Trim$(txtStpYear.Text))

   If Not AccValidate_Lengh(cboStpMonth.Text, "เดือน / ปี", 1, 20, True) Then
      mLock.UnlockUI
      If ChkSetFocus(cboStpMonth) Then cboStpMonth.SetFocus
      GoTo BEFORE_EXIT
   End If

   If stpYear > bgYear Then
      MsgBox GetMsg(Invalid_Data, "ปีต้องไม่มากกว่าปีงบประมาณ"), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtStpYear.Visible And txtStpYear.Enabled Then
         txtStpYear.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

   If Not AccValidate_Lengh(cboEmpName.Text, lblUser.Caption, 1, 100, True) Then
      mLock.UnlockUI
      If ChkSetFocus(cboEmpName) Then cboEmpName.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not AccValidate_Lengh(txtEmpPos.Text, lblPosition.Caption, 1, 100, True) Then
      mLock.UnlockUI
      If ChkSetFocus(txtEmpPos) Then txtEmpPos.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not AccValidate_CardID(mskCardId.Text, "เลขประจำตัวประชาชน", True) Then
      mLock.UnlockUI
      If ChkSetFocus(mskCardId) Then mskCardId.SetFocus
      GoTo BEFORE_EXIT
   End If

   If cboReturnLivingType.listindex < 0 Then
      MsgBox GetMsg(Require_Data_Combo, "ประเภท"), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If cboReturnLivingType.Visible And cboReturnLivingType.Enabled Then
         cboReturnLivingType.SetFocus
      End If
      GoTo BEFORE_EXIT
    End If

   If chkRetSalary.value = 1 Then
      If StrToDbl(txtSalaryAmt.Text) <= 0 Then
         MsgBox GetMsg(Missing_Data, lblSalary.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
         mLock.UnlockUI
         txtSalaryAmt.SetFocus
         GoTo BEFORE_EXIT
      End If

      If StrToDbl(txtTotalSalaryAmt.Text) <= 0 Then
         MsgBox GetMsg(Missing_Data, lblSendMoney.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
         mLock.UnlockUI
         If txtTotalSalaryAmt.Visible And txtTotalSalaryAmt.Enabled Then
            txtTotalSalaryAmt.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If

   If chkRetLiving.value = 1 Then
      If StrToDbl(txtLivingAmt.Text) <= 0 Then
         MsgBox GetMsg(Missing_Data, lblLiving.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
         mLock.UnlockUI
         If txtLivingAmt.Visible And txtLivingAmt.Enabled Then
            txtLivingAmt.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If

      If StrToDbl(txtTotalLivingAmt.Text) <= 0 Then
         MsgBox GetMsg(Missing_Data, lblSendLivingMoney.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
         mLock.UnlockUI
         If txtTotalLivingAmt.Visible And txtTotalLivingAmt.Enabled Then
            txtTotalLivingAmt.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If

   If StrToDbl(txtAbsenceQty.Text) <= 0 Then
      MsgBox GetMsg(Missing_Data, "จำนวนวันที่หยุดงาน"), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      txtAbsenceQty.SetFocus
      GoTo BEFORE_EXIT
   End If

   Call GetIndexOfCboBudgetMonth(cboStpMonth, sMonth)
   If StrToDbl(txtAbsenceQty.Text) > GetDayInMonth(sMonth) Then
      MsgBox GetMsg(Invalid_Data, "จำนวนวันที่หยุดงาน", " [มากกว่าจำนวนวันต่อเดือน]"), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      txtAbsenceQty.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not AccValidate_Lengh(txtReqNo.Text, "อ้างอิงฎีกาเลขที่", 1, 20, True) Then
      mLock.UnlockUI
      If ChkSetFocus(cmdReqNo) Then cmdReqNo.SetFocus
      GoTo BEFORE_EXIT
   End If

   sRcpAmt = val(Unformat_Money(txtTotalRcpAmt.Text))
   sReqAmt = val(Unformat_Money(gReqAmt))
   If sRcpAmt > sReqAmt Then
      MsgBox "รวมจำนวนเงินที่ต้องชำระ ต้องไม่มากกว่าจำนวนเงินที่เบิกตามฏีกา (จำนวนเงินที่เบิกตามฏีกา คือ " & Format_Money(gReqAmt) & " บาท)", vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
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

         If StrToDbl(txtDuesAmt.Text) > 0 Then
            If val(Unformat_Money(txtTotalRcpAmt.Text)) <= val(Unformat_Money(txtDuesAmt.Text)) Then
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
   'txtTotCash.Text = ""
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
Dim sRtLvType As String

   If optCash.value Then
      sPayType = "CS"
   ElseIf optCheqe.value And cboRvChequeType.listindex <> 2 Then
      sPayType = "CQ"
   ElseIf optCheqe.value And cboRvChequeType.listindex = 2 Then
      sPayType = "TF"
   ElseIf optTransfer.value Then
      sPayType = "BO"
   End If

   Select Case cboReturnLivingType.listindex
      Case 0: sRtLvType = "E"
      Case 1: sRtLvType = "C"
   End Select

   Set mClsJourna = New clsAccJournal

   Call mClsJourna.Initialize(A2_LstReceiptJR)
   Call mClsJourna.AddHeader(mBudgetYear, gUser.ORG_ID, mRcpDate, "", "EF18")

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "LST_OPTION", "1") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REVENUE_TYPE_ID", mRevenueTypeId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DEPENSER_NAME", Trim$(txtDispenserName.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RCP_DATE", mRcpDate) Then GoTo BEFORE_EXIT
   'If Not SASDAddVar(gSaSc, pSASD, "RCP_AMT", Unformat_Money(txtTotalRcpAmt.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RCP_AMT", Unformat_Money(StrToDbl(txtTotalRcpAmt.Text) - StrToDbl(txtDuesAmt.Text))) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mBudgetYear) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "RETURN_SALARY_AMT", mReturnSalaryAmt) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RETURN_LIVING_AMT", mReturnLivingAmt) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "LIVING_FLAG", sRtLvType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "LIVING_AMT", Unformat_Money(txtLivingAmt.Text)) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "PAY_TYPE", sPayType) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "BOOK_BANK_ID", mArrayBookBank(cboBookBank.listindex + 1, COL_BOOK_BANK.BOOK_BANK_ID)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DUES_AMT", Unformat_Money(Trim$(txtDuesAmt.Text))) Then GoTo BEFORE_EXIT

   If Not mClsJourna.AddVar_A2_LstReceiptJR(pSASD) Then GoTo BEFORE_EXIT
   If Not mClsJourna.ShowLookUpAccJR Then GoTo BEFORE_EXIT

   ShowLookUPAcc = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowLookUPAcc")
   err.Raise gErrhandler.LastErrNo, "ShowLookUPAcc", gErrhandler.LastErrMsg
End Function

Private Function GetDayInMonth(lMonth As String) As Long
On Error GoTo ErrHandle

   Select Case val(lMonth)
   Case 1, 3, 5, 7, 8, 10, 12    'เดือนที่มี 31 วัน
      GetDayInMonth = 31
   Case 4, 6, 9, 11                   'เดือนที่มี 30 วัน
      GetDayInMonth = 30
   Case 2                                  'เดือนกุมภาพันธ์
      If val(mBudgetYear) Mod 4 = 3 Then
         GetDayInMonth = 29
      Else
         GetDayInMonth = 28
      End If
   End Select

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetDayInMonth")
   err.Raise gErrhandler.LastErrNo, "GetDayInMonth", gErrhandler.LastErrMsg
End Function

Private Sub OnMoneyChange()
On Error GoTo ErrHandle
   Dim sMonth As String
   Dim dblTotalRcpMoney As Double
   Dim dblSalaryAmt As Double
   Dim dblLivingAmt As Double
   
   Dim dblAbsenseQty As Double
   Dim lngDaysInMonth As Long
   
   Call GetIndexOfCboBudgetMonth(cboStpMonth, sMonth)
   If sMonth = "" Then GoTo BEFORE_EXIT

   dblAbsenseQty = StrToDbl(txtAbsenceQty.Text)
   lngDaysInMonth = GetDayInMonth(sMonth)
   
   dblSalaryAmt = Round(((StrToDbl(txtSalaryAmt.Text) / lngDaysInMonth) * dblAbsenseQty), 2)
   dblLivingAmt = Round(((StrToDbl(txtLivingAmt.Text) / lngDaysInMonth) * dblAbsenseQty), 2)
   dblTotalRcpMoney = Round((dblSalaryAmt + dblLivingAmt), 2)

   txtTotalSalaryAmt.Text = Format_Money(CStr(dblSalaryAmt))
   txtTotalLivingAmt.Text = Format_Money(CStr(dblLivingAmt))
   txtTotalRcpAmt.Text = Format_Money(CStr(dblTotalRcpMoney))
   
   mReturnSalaryAmt = Unformat_Money(txtTotalSalaryAmt.Text)
   mReturnLivingAmt = Unformat_Money(txtTotalLivingAmt.Text)

   txtTotCash.Text = txtTotalRcpAmt.Text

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
   Dim sMonth As String
   Dim sRtLvType As String

   If optCash.value Then
      sPayType = "CS"
   ElseIf optCheqe.value And cboRvChequeType.listindex <> 2 Then
      sPayType = "CQ"
   ElseIf optCheqe.value And cboRvChequeType.listindex = 2 Then
      sPayType = "TF"
   ElseIf optTransfer.value Then
      sPayType = "BO"
   End If

   Select Case cboRvChequeType.listindex
      Case 0: sRvChequeType = "I"
      Case 1: sRvChequeType = "O"
      Case 2: sRvChequeType = "T"
   End Select

   Select Case cboReturnLivingType.listindex
      Case 0: sRtLvType = "E"
      Case 1: sRtLvType = "C"
   End Select

   cboBank.listindex = GetListIndexByText(cboBank)

   If Not SASDAddVar(gSaSc, pSASD, "REVENUE_TYPE_ID", mRevenueTypeId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_BUDGET_YEAR", mDocBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "PAY_TYPE", sPayType) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "SALARY_AMT", Unformat_Money(txtSalaryAmt.Text, 2)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "LIVING_AMT", Unformat_Money(txtLivingAmt.Text, 2)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "LIVING_FLAG", sRtLvType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RETURN_SALARY_AMT", Unformat_Money(txtTotalSalaryAmt.Text, 2)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RETURN_LIVING_AMT", Unformat_Money(txtTotalLivingAmt.Text, 2)) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "RCP_AMT", Unformat_Money(txtTotalRcpAmt.Text)) Then GoTo BEFORE_EXIT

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

   Call GetIndexOfCboBudgetMonth(cboStpMonth, sMonth)
   If Not SASDAddVar(gSaSc, pSASD, "STP_MONTH", CLng(sMonth)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "STP_YEAR", Trim$(txtStpYear.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CARD_ID", UnFormat_CardID(mskCardId.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SALARY_AMT", Unformat_Money(txtSalaryAmt.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ABSENCE_QTY", Trim$(txtAbsenceQty.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EMP_NAME", Trim$(cboEmpName.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EMP_POS", Trim$(txtEmpPos.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REQ_ID", sReqId) Then GoTo BEFORE_EXIT

   If Not mClsJourna.AddVar_InsAcc(pSASD) Then GoTo BEFORE_EXIT

   AddVar_Ins = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddVar_Ins")
   err.Raise gErrhandler.LastErrNo, "AddVar_Ins", gErrhandler.LastErrMsg
End Function

Public Function A2_InsStipendReceipt(pSASD As Long) As Boolean
On Error GoTo ErrHandle
   Dim rcode As Long
   
   If Not ShowLookUPAcc Then GoTo BEFORE_EXIT
   If Not AddVar_Ins(pSASD) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A2_InsStipendReceipt", pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   mRcpNo = gSaSc.SASDGetValue(rcode, "RCP_NO")
   
   A2_InsStipendReceipt = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "A2_InsStipendReceipt")
   err.Raise gErrhandler.LastErrNo, "A2_InsStipendReceipt", gErrhandler.LastErrMsg
End Function

Private Function A2_GetStipendReceipt(ByRef rcode As Long, ByRef pSASD As Long) As Boolean
On Error GoTo ErrHandle
   Dim Row As Long
   Dim rvChqType As String
   Dim sAddr As OrgAddressType
   Dim bankName As String
   Dim sMonth As String
   Dim strBookBankId As String
   Dim strBookBankName As String
   Dim strBookBankNo As String
   Dim strDepositExcqID As String

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CENTER", gUser.ORG_CENTER) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RCP_NO", mRcpNo) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A2_GetStipendReceipt", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   mRCode = rcode
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   cboStpMonth.Text = LongMonthTH(val(gSaSc.SASDGetValue(rcode, "STP_MONTH")))
   txtStpYear.Text = gSaSc.SASDGetValue(rcode, "STP_YEAR")

   txtLivingAmt.Text = Format_Money(gSaSc.SASDGetValue(rcode, "LIVING_AMT"))
   txtSalaryAmt.Text = Format_Money(gSaSc.SASDGetValue(rcode, "SALARY_AMT"))

   mLivingFlag = gSaSc.SASDGetValue(rcode, "LIVING_FLAG")
   Select Case mLivingFlag
      Case "C"
         cboReturnLivingType.listindex = 1
      Case "E"
         cboReturnLivingType.listindex = 0
   End Select

   txtAbsenceQty.Text = gSaSc.SASDGetValue(rcode, "ABSENCE_QTY")

   cboEmpName.Text = gSaSc.SASDGetValue(rcode, "EMP_NAME")
   txtEmpPos.Text = gSaSc.SASDGetValue(rcode, "EMP_POS")
   mskCardId.Text = Format_CardID(gSaSc.SASDGetValue(rcode, "CARD_ID"))
   txtReqNo.Text = gSaSc.SASDGetValue(rcode, "REQ_NO")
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
      optCheqe.value = True
      cboRvChequeType.Text = "เงินโอน"
      Call CLearCashField
      Call CLearTransferField
   ElseIf mPayType = "BO" Then
      optTransfer.value = True
      Call CLearCashField
      Call CLearChequeField
   End If

   If StrToDbl(txtSalaryAmt.Text) > 0 Then
      chkRetSalary.value = 1
   End If
   If StrToDbl(txtLivingAmt.Text) > 0 Then
      chkRetLiving.value = 1
   End If

   txtRvChequeNo.Text = gSaSc.SASDGetValue(rcode, "RV_CHEQUE_NO")
   mskDate.Text = IIf(gSaSc.SASDGetValue(rcode, "RV_CHEQUE_DATE") <> "", ThaiDate(gSaSc.SASDGetValue(rcode, "RV_CHEQUE_DATE")), gConstMskDate)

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

   strBookBankId = gSaSc.SASDGetValue(rcode, "BOOK_BANK_ID")
   If strBookBankId <> "" Then
      txtDuesAmt.Text = Format_Money(gSaSc.SASDGetValue(rcode, "DUES_AMT"))
   End If

   If mPayType = "BO" Then
      Row = mArrayBookBank.FindPattern(COL_BOOK_BANK.BOOK_BANK_ID, strBookBankId)
      strBookBankName = gSaSc.SASDGetValue(rcode, "BOOK_BANK_NAME")
      strBookBankNo = gSaSc.SASDGetValue(rcode, "BOOK_BANK_NO")
      strDepositExcqID = gSaSc.SASDGetValue(rcode, "DEPOSIT_EXCQ_ID")

      cboBookBank.Text = strBookBankName & " " & "(" & Format_BookBankNo(IIf(strBookBankNo = "", strDepositExcqID, strBookBankNo)) & ")"

      cboBookBank.listindex = GetListIndexByText(cboBookBank)
   Else
      cboBookBank.listindex = -1
   End If

'   Call OnMoneyChange
   Call GetIndexOfCboBudgetMonth(cboStpMonth, sMonth)
   txtTotalSalaryAmt.Text = Format_Money(gSaSc.SASDGetValue(rcode, "RETURN_SALARY_AMT"))
   txtTotalLivingAmt.Text = Format_Money(gSaSc.SASDGetValue(rcode, "RETURN_LIVING_AMT"))
   txtTotalRcpAmt.Text = Format_Money(str(val(Unformat_Money(txtTotalSalaryAmt.Text)) + val(Unformat_Money(txtTotalLivingAmt.Text))))

   mReturnSalaryAmt = Unformat_Money(txtTotalSalaryAmt.Text)
   mReturnLivingAmt = Unformat_Money(txtTotalLivingAmt.Text)

   txtTotCash.Text = Format_Money(str(val(Unformat_Money(txtTotalSalaryAmt.Text)) + val(Unformat_Money(txtTotalLivingAmt.Text))))

   A2_GetStipendReceipt = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "A2_GetStipendReceipt")
   err.Raise gErrhandler.LastErrNo, "A2_GetStipendReceipt", gErrhandler.LastErrMsg
End Function

Public Function GetCboOfficer(ByRef cls As clsValidateCboOfficer) As Boolean
On Error GoTo ErrHandle
   Call cls.AddCombo(cboEmpName)
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetCboOfficer")
   err.Raise gErrhandler.LastErrNo, "GetCboOfficer", gErrhandler.LastErrMsg
End Function
