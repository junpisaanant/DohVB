VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.UserControl ACCU224_10 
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
         Left            =   75
         TabIndex        =   20
         Top             =   180
         Width           =   7575
         Begin EMS.SmartTextBox txtBudgetType 
            Height          =   315
            Left            =   2145
            TabIndex        =   45
            TabStop         =   0   'False
            Top             =   1485
            Width           =   2565
            _ExtentX        =   4524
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
         Begin EMS.SmartTextBox txtExpName 
            Height          =   315
            Left            =   2145
            TabIndex        =   44
            TabStop         =   0   'False
            Top             =   1110
            Width           =   5280
            _ExtentX        =   9313
            _ExtentY        =   556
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
         Begin EMS.SmartTextBox txtReqName 
            Height          =   630
            Left            =   2145
            TabIndex        =   40
            TabStop         =   0   'False
            Top             =   2985
            Width           =   5265
            _ExtentX        =   9287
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
         Begin EMS.SmartTextBox txtReqAmt 
            Height          =   315
            Left            =   2145
            TabIndex        =   38
            TabStop         =   0   'False
            Top             =   2610
            Width           =   1965
            _ExtentX        =   3466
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
         Begin EMS.SmartTextBox txtDocNo 
            Height          =   315
            Left            =   2145
            TabIndex        =   36
            TabStop         =   0   'False
            Top             =   2235
            Width           =   1965
            _ExtentX        =   3466
            _ExtentY        =   556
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
         Begin EMS.SmartTextBox txtReqDate 
            Height          =   315
            Left            =   5340
            TabIndex        =   34
            TabStop         =   0   'False
            Top             =   1860
            Width           =   1035
            _ExtentX        =   1826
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
         Begin VB.CommandButton cmdRequest 
            Caption         =   "..."
            Height          =   315
            Left            =   3700
            TabIndex        =   32
            Top             =   1860
            Width           =   405
         End
         Begin EMS.SmartTextBox txtRequestNo 
            Height          =   315
            Left            =   2145
            TabIndex        =   31
            TabStop         =   0   'False
            Top             =   1860
            Width           =   1515
            _ExtentX        =   2672
            _ExtentY        =   556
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
         Begin EMS.SmartTextBox txtCrAccName 
            Height          =   315
            Left            =   3510
            TabIndex        =   29
            TabStop         =   0   'False
            Top             =   735
            Width           =   3915
            _ExtentX        =   6906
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
         Begin VB.CommandButton cmdAcc 
            Caption         =   "..."
            Height          =   315
            Left            =   3060
            TabIndex        =   28
            Top             =   735
            Width           =   435
         End
         Begin EMS.SmartTextBox txtCrAccCode 
            Height          =   315
            Left            =   2145
            TabIndex        =   27
            Top             =   735
            Width           =   900
            _ExtentX        =   1588
            _ExtentY        =   556
            Alignment       =   2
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
         Begin EMS.SmartTextBox txtPayAmt 
            Height          =   315
            Left            =   2145
            TabIndex        =   21
            Top             =   360
            Width           =   2025
            _ExtentX        =   3572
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
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin EMS.SmartTextBox txtRequestBgYear 
            Height          =   315
            Left            =   6555
            TabIndex        =   46
            TabStop         =   0   'False
            Top             =   2235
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
         Begin VB.Label Label8 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "ปีงบฯ ที่ได้รับเงินโอนจากฏีกา"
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
            Left            =   4230
            TabIndex        =   47
            Top             =   2295
            Width           =   2235
         End
         Begin VB.Label lblBudgetType 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ประเภทงบประมาณ"
            Height          =   195
            Left            =   765
            TabIndex        =   43
            Top             =   1545
            Width           =   1320
         End
         Begin VB.Label lblType 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "รายการค่าใช้จ่าย"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   900
            TabIndex        =   42
            Top             =   1170
            Width           =   1185
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "บาท"
            Height          =   195
            Index           =   2
            Left            =   4245
            TabIndex        =   41
            Top             =   2670
            Width           =   285
         End
         Begin VB.Label Label7 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "จ่ายให้"
            Height          =   195
            Left            =   1620
            TabIndex        =   39
            Top             =   3030
            Width           =   465
         End
         Begin VB.Label Label6 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "จำนวนเงินขอเบิก"
            Height          =   195
            Left            =   855
            TabIndex        =   37
            Top             =   2670
            Width           =   1230
         End
         Begin VB.Label Label5 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่เอกสารอ้างอิงการทำฏีกา"
            Height          =   195
            Left            =   60
            TabIndex        =   35
            Top             =   2295
            Width           =   2025
         End
         Begin VB.Label Label4 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ลงวันที่"
            Height          =   195
            Left            =   4755
            TabIndex        =   33
            Top             =   1920
            Width           =   480
         End
         Begin VB.Label Label3 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "อ้างอิงฏีกาเลขที่"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   1035
            TabIndex        =   30
            Top             =   1920
            Width           =   1050
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "รหัสบัญชีค่าใช้จ่ายที่รับคืน"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   285
            TabIndex        =   26
            Top             =   795
            Width           =   1800
         End
         Begin VB.Label lblPayment_Frame5 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "จำนวนเงินที่ชำระ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Index           =   8
            Left            =   870
            TabIndex        =   23
            Top             =   420
            Width           =   1215
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "บาท"
            Height          =   195
            Index           =   12
            Left            =   4245
            TabIndex        =   22
            Top             =   420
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
         Begin VB.OptionButton optTransfer 
            BackColor       =   &H00E8EFE0&
            Caption         =   "โอนเงิน"
            Height          =   255
            Left            =   2190
            TabIndex        =   50
            Top             =   675
            Width           =   855
         End
         Begin VB.ComboBox cboBookBank 
            Height          =   315
            Left            =   1020
            Style           =   2  'Dropdown List
            TabIndex        =   48
            Top             =   1800
            Width           =   2520
         End
         Begin VB.ComboBox cboBank 
            Height          =   315
            Left            =   1020
            Style           =   2  'Dropdown List
            TabIndex        =   6
            Top             =   1440
            Width           =   2520
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Left            =   2160
            Style           =   1  'Graphical
            TabIndex        =   5
            TabStop         =   0   'False
            Top             =   2940
            Width           =   375
         End
         Begin VB.OptionButton optCash 
            BackColor       =   &H00E8EFE0&
            Caption         =   "เงินสด"
            Height          =   255
            Left            =   210
            TabIndex        =   4
            Top             =   675
            Value           =   -1  'True
            Width           =   855
         End
         Begin VB.OptionButton optCheqe 
            BackColor       =   &H00E8EFE0&
            Caption         =   " เช็ค"
            Height          =   255
            Left            =   1260
            TabIndex        =   3
            Top             =   675
            Width           =   825
         End
         Begin VB.ComboBox cboRvChequeType 
            Height          =   315
            Left            =   1020
            Style           =   2  'Dropdown List
            TabIndex        =   2
            Top             =   1050
            Width           =   2175
         End
         Begin EMS.SmartTextBox txtRvChequeBrance 
            Height          =   315
            Left            =   1020
            TabIndex        =   7
            Top             =   2160
            Width           =   2490
            _ExtentX        =   4392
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
            TabIndex        =   8
            Top             =   2550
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
            TabIndex        =   9
            Top             =   2940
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
            TabIndex        =   10
            Top             =   3300
            Width           =   1440
            _ExtentX        =   2540
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   12582912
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
            Left            =   1320
            TabIndex        =   11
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
         Begin VB.Label Label9 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "จำนวนเงินที่ชำระ"
            Height          =   195
            Left            =   60
            TabIndex        =   51
            Top             =   330
            Width           =   1215
         End
         Begin VB.Label lblBookBank 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "โอนเข้าบัญชี"
            Height          =   195
            Left            =   75
            TabIndex        =   49
            Top             =   1860
            Width           =   870
         End
         Begin VB.Label lblRvChequeType 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "ประเภทเช็ค"
            Height          =   195
            Left            =   105
            TabIndex        =   19
            Top             =   1110
            Width           =   840
         End
         Begin VB.Label lblRvChequeBrance 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "สาขา"
            Height          =   195
            Left            =   615
            TabIndex        =   18
            Top             =   2220
            Width           =   330
         End
         Begin VB.Label lblRvChequeNo 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่เช็ค"
            Height          =   195
            Left            =   60
            TabIndex        =   17
            Top             =   2610
            Width           =   885
         End
         Begin VB.Label lblDate 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "ลงวันที่"
            Height          =   195
            Left            =   465
            TabIndex        =   16
            Top             =   3000
            Width           =   480
         End
         Begin VB.Label lblDuesAmt 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "ค่าธรรมเนียมธนาคาร"
            Height          =   195
            Left            =   135
            TabIndex        =   15
            Top             =   3360
            Width           =   1515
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
            Top             =   3360
            Width           =   285
         End
         Begin VB.Label lblBank 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "เช็คธนาคาร"
            Height          =   195
            Left            =   105
            TabIndex        =   13
            Top             =   1500
            Width           =   840
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "บาท"
            Height          =   195
            Index           =   0
            Left            =   3225
            TabIndex        =   12
            Top             =   330
            Width           =   285
         End
      End
      Begin EMS.SmartTextBox txtDispenserName 
         Height          =   315
         Left            =   1260
         TabIndex        =   24
         Top             =   4065
         Width           =   9855
         _ExtentX        =   17383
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
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ได้รับเงินจาก"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Index           =   5
         Left            =   240
         TabIndex        =   25
         Top             =   4125
         Width           =   930
      End
   End
End
Attribute VB_Name = "ACCU224_10"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private mLock As ClsLockUI
Private Const MODULE_NAME = "ACCU224_10"
Private Const SCREEN_ID = "ACCU224_10"
Private Const TITLE_NAME = "ACCU224_10"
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
Private mCrAccId As String
Private sReqId As String
Private mExpSelectedRow As Long
Private mExpDId As String
Private mExpId As String
Private mHavePermissionBankTransf As Boolean

Private Enum COL_EXP
   C_EXP_NAME = 0
   C_AVI_MONEY
   C_EXP_ID
   C_EXP_D_ID
   C_BUDGET_TYPE
   C_COUNT
End Enum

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

   txtDispenserName.Locked = Not bVal
   txtPayAmt.Locked = Not bVal
   txtCrAccCode.Locked = Not bVal
   cmdAcc.Enabled = bVal
   cmdRequest.Enabled = bVal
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

Private Sub cmdAcc_Click()
On Error GoTo ErrHandle
Dim frm As frmACCS522
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not AccValidate_BudgetYear(mBudgetYear, , True) Then
      mLock.UnlockUI
      GoTo BEFORE_EXIT
   End If
   
   Set frm = New frmACCS522
   frm.gOPTION_STATUS = True
   frm.BUDGET_YEAR = mBudgetYear
   frm.ACC_GROUP = 5
   Load frm
   frm.Show vbModal
   
   If Not frm.SelectCancel Then
      txtCrAccCode.Text = frm.gAcc_code
      txtCrAccName.Text = frm.gAcc_name
      mCrAccId = frm.gAcc_id
      txtCrAccCode.tag = mCrAccId
      
      If Not LoadGetExp(True) Then GoTo BEFORE_EXIT
      
      If txtBudgetType.Text = CONST_BUDGET_TYPE_P Then
         txtBudgetType.Text = CONST_TEXT_BUDGET_TYPE_P
      ElseIf txtBudgetType.Text = CONST_BUDGET_TYPE_O Then
         txtBudgetType.Text = CONST_TEXT_BUDGET_TYPE_O
      ElseIf txtBudgetType.Text = CONST_BUDGET_TYPE_I Then
         txtBudgetType.Text = CONST_TEXT_BUDGET_TYPE_I
      ElseIf txtBudgetType.Text = CONST_BUDGET_TYPE_H Then
         txtBudgetType.Text = CONST_TEXT_BUDGET_TYPE_H
      ElseIf txtBudgetType.Text = CONST_BUDGET_TYPE_E Then
         txtBudgetType.Text = CONST_TEXT_BUDGET_TYPE_E
      End If
   End If

   Unload frm

BEFORE_EXIT:
   Set frm = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAcc_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdRequest_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim frm As frmACCS224_10s
   Set frm = New frmACCS224_10s
   frm.budgetYear = mBudgetYear
   Load frm

   frm.Show vbModal

   If frm.SelectCancel Then GoTo BEFORE_EXIT
   sReqId = frm.ReqId
   txtRequestNo.Text = frm.ReqNo
   txtReqDate.Text = frm.ReqDate
   txtDocNO.Text = frm.docNo
   txtReqName.Text = frm.ReqName
   txtReqAmt.Text = frm.ReqAmt
   txtRequestBgYear.Text = frm.RequestBgYear
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdRequest_Click")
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
   Call OnMoneyChange

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OnOptMoneyTypeChange")
   err.Raise gErrhandler.LastErrNo, "OnOptMoneyTypeChange", gErrhandler.LastErrMsg
End Sub

Private Sub txtCrAccCode_Change()
On Error GoTo ErrHandle

   txtCrAccName.Text = ""
   mCrAccId = ""
   txtCrAccCode.tag = ""
   txtExpName.Text = ""
   txtBudgetType.Text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtCrAccCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtCrAccCode_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtCrAccCode)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtCrAccCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtCrAccCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   Dim sAcc_code As String
   Dim sAcc_name As String
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   
   If Not AccValidate_BudgetYear(mBudgetYear, , True) Then
      mLock.UnlockUI
      GoTo BEFORE_EXIT
   End If

   If Not GetAccountLookup(mBudgetYear, Trim$(txtCrAccCode.Text), mCrAccId, sAcc_code, sAcc_name) Then
      mLock.UnlockUI
      If txtCrAccCode.Visible And txtCrAccCode.Enabled Then txtCrAccCode.SetFocus
      GoTo BEFORE_EXIT
   Else
      txtCrAccCode.Text = sAcc_code
      txtCrAccName.Text = sAcc_name
      txtCrAccCode.tag = mCrAccId
   End If
   
    If Not LoadGetExp(True) Then
      mLock.UnlockUI
      If txtCrAccCode.Visible And txtCrAccCode.Enabled Then
         txtCrAccCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

   If txtBudgetType.Text = CONST_BUDGET_TYPE_P Then
      txtBudgetType.Text = CONST_TEXT_BUDGET_TYPE_P
   ElseIf txtBudgetType.Text = CONST_BUDGET_TYPE_O Then
      txtBudgetType.Text = CONST_TEXT_BUDGET_TYPE_O
   ElseIf txtBudgetType.Text = CONST_BUDGET_TYPE_I Then
      txtBudgetType.Text = CONST_TEXT_BUDGET_TYPE_I
   ElseIf txtBudgetType.Text = CONST_BUDGET_TYPE_H Then
      txtBudgetType.Text = CONST_TEXT_BUDGET_TYPE_H
   ElseIf txtBudgetType.Text = CONST_BUDGET_TYPE_E Then
      txtBudgetType.Text = CONST_TEXT_BUDGET_TYPE_E
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtCrAccCode_KeyPress")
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
   Call SetCtrlProperty(optCash, i)

   i = 0

   Call SetSmartTextBoxProperty(txtPayAmt, i, , eCurrency, 20)
   Call SetSmartTextBoxProperty(txtCrAccCode, i, , eNormal, 20)
   Call SetCtrlProperty(cmdAcc, i)
   Call SetCtrlProperty(cmdRequest, i)
   Call SetCtrlProperty(optCash, i)
   Call SetCtrlProperty(optCheqe, i)
   txtTotCash.TabIndex = i: i = i + 1: txtTotCash.InputStyle = eNormal: txtTotCash.alignment = vbRightJustify: txtTotCash.MaxLength = 0


   Call SetCtrlProperty(cboRvChequeType, i)
   Call SetCtrlProperty(cboBank, i)
   Call SetSmartTextBoxProperty(txtRvChequeBrance, i, , , 50)
   Call SetSmartTextBoxProperty(txtRvChequeNo, i, , eNumberOnly, 8, Align_Left)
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

   If Not A2_GetReturnReceipt(rcode, pSASD) Then GoTo BEFORE_EXIT
   
   Rebine = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Rebine")
   err.Raise gErrhandler.LastErrNo, "Rebine", gErrhandler.LastErrMsg
End Function

Public Function ValidateData() As Boolean
On Error GoTo ErrHandle

   If StrToDbl(txtPayAmt.Text) <= 0 Then
      MsgBox GetMsg(Missing_Data, "จำนวนเงินที่ชำระ"), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtPayAmt.Enabled = True Then txtPayAmt.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Trim(txtCrAccCode.Text) = "" Then
      MsgBox GetMsg(Missing_Data, "รหัสบัญชีค่าใช้จ่ายที่รับคืน"), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtCrAccCode.Enabled = True Then txtCrAccCode.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Trim(txtRequestNo.Text) = "" Then
      MsgBox GetMsg(Missing_Data, "อ้างอิงฏีกาเลขที่"), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtRequestNo.Enabled = True Then txtRequestNo.SetFocus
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
   If Not SASDAddVar(gSaSc, pSASD, "CR_ACC_ID", mCrAccId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RCP_DATE", mRcpDate) Then GoTo BEFORE_EXIT
   'If Not SASDAddVar(gSaSc, pSASD, "RCP_AMT", Unformat_Money(txtPayAmt.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RCP_AMT", Unformat_Money(StrToDbl(txtPayAmt.Text) - StrToDbl(txtDuesAmt.Text))) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mBudgetYear) Then GoTo BEFORE_EXIT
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
   cboBank.listindex = GetListIndexByText(cboBank)

   If Not SASDAddVar(gSaSc, pSASD, "REVENUE_TYPE_ID", mRevenueTypeId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CENTER", gUser.ORG_CENTER) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_BUDGET_YEAR", mDocBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "PAY_TYPE", sPayType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RCP_AMT", Unformat_Money(txtPayAmt.Text)) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "RCP_VAT_AMT", "0") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "STATUS", "Y") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CR_ACC_ID", mCrAccId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REQ_ID", sReqId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EXP_ID", mExpId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REQ_NAME", Trim(txtReqName.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_NO", Trim(txtDocNO.Text)) Then GoTo BEFORE_EXIT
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

   If Not mClsJourna.AddVar_InsAcc(pSASD) Then GoTo BEFORE_EXIT

   AddVar_Ins = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddVar_Ins")
   err.Raise gErrhandler.LastErrNo, "AddVar_Ins", gErrhandler.LastErrMsg
End Function

Public Function A2_InsReturnReceipt(pSASD As Long) As Boolean
On Error GoTo ErrHandle
   Dim rcode As Long
   
   If Not ShowLookUPAcc Then GoTo BEFORE_EXIT
   If Not AddVar_Ins(pSASD) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A2_InsReturnReceipt", pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   mRcpNo = gSaSc.SASDGetValue(rcode, "RCP_NO")
   
   A2_InsReturnReceipt = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "A2_InsReturnReceipt")
   err.Raise gErrhandler.LastErrNo, "A2_InsReturnReceipt", gErrhandler.LastErrMsg
End Function

Private Function A2_GetReturnReceipt(ByRef rcode As Long, ByRef pSASD As Long) As Boolean
On Error GoTo ErrHandle
   Dim Row As Long
   Dim rvChqType As String
   Dim sAddr As OrgAddressType
   Dim bankName As String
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
   If Not CallService(gSaSc, "A2_GetReturnReceipt", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   mRCode = rcode
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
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

   txtPayAmt.Text = Format_Money(gSaSc.SASDGetValue(rcode, "RCP_AMT"))
   mCrAccId = gSaSc.SASDGetValue(rcode, "CR_ACC_ID")
   txtCrAccCode.Text = gSaSc.SASDGetValue(rcode, "CR_ACC_CODE")
   txtCrAccName.Text = gSaSc.SASDGetValue(rcode, "CR_ACC_NAME")
   txtCrAccCode.tag = mCrAccId

   sReqId = gSaSc.SASDGetValue(rcode, "REQ_ID")
   txtRequestNo.Text = gSaSc.SASDGetValue(rcode, "REQ_NO")
   txtReqDate.Text = ThaiDate(gSaSc.SASDGetValue(rcode, "REQ_DATE"))
   txtDocNO.Text = gSaSc.SASDGetValue(rcode, "DOC_NO")
   txtReqName.Text = gSaSc.SASDGetValue(rcode, "REQ_NAME")
   txtReqAmt.Text = Format_Money(gSaSc.SASDGetValue(rcode, "REQ_AMT"))
   txtRequestNo.tag = sReqId

   mExpId = gSaSc.SASDGetValue(rcode, "EXP_ID")
   txtExpName.Text = gSaSc.SASDGetValue(rcode, "EXP_NAME")
   txtBudgetType.Text = gSaSc.SASDGetValue(rcode, "EXP_TYPE")
   txtExpName.tag = mExpId
   If txtBudgetType.Text = CONST_BUDGET_TYPE_P Then
      txtBudgetType.Text = CONST_TEXT_BUDGET_TYPE_P
   ElseIf txtBudgetType.Text = CONST_BUDGET_TYPE_O Then
      txtBudgetType.Text = CONST_TEXT_BUDGET_TYPE_O
   ElseIf txtBudgetType.Text = CONST_BUDGET_TYPE_I Then
      txtBudgetType.Text = CONST_TEXT_BUDGET_TYPE_I
   ElseIf txtBudgetType.Text = CONST_BUDGET_TYPE_H Then
      txtBudgetType.Text = CONST_TEXT_BUDGET_TYPE_H
   ElseIf txtBudgetType.Text = CONST_BUDGET_TYPE_E Then
      txtBudgetType.Text = CONST_TEXT_BUDGET_TYPE_E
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
   txtRequestBgYear.Text = gSaSc.SASDGetValue(rcode, "TRANSFERRED_BG_YEAR")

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

   Call OnMoneyChange

   A2_GetReturnReceipt = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "A2_GetReturnReceipt")
   err.Raise gErrhandler.LastErrNo, "A2_GetReturnReceipt", gErrhandler.LastErrMsg
End Function

Private Function LoadGetExp(Optional bShowLookup As Boolean) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim sData As String
Dim i As Long
Dim pCode As String
Dim pMsg As String
Dim cls As clsPipeData

Dim frm As frmACCS184
Dim lngSelectedRow As Long

   LoadGetExp = False

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTIONS", "B") Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "ACC_ID", mCrAccId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BRANCH_BUDGET_FLAG", CStr(IIf(gUser.ORG_CENTER = FLAG_N, FLAG_Y, ""))) Then GoTo BEFORE_EXIT

   If Not modUtil.CallService(gSaSc, "A1_LstExpenseMoney", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   RowCount = val(SASDGetValue(gSaSc, rcode, "ROW_COUNT"))

   If mExpSelectedRow = 0 Then
      lngSelectedRow = 1
   Else
      lngSelectedRow = mExpSelectedRow
   End If

   If bShowLookup Or (Trim$(mExpDId) = "") Then
      If RowCount > 1 Then
         Set frm = New frmACCS184
         Load frm

         frm.Init (rcode)
         frm.Show vbModal

         If Not frm.P_SELECTED Then GoTo BEFORE_EXIT

         lngSelectedRow = frm.P_SELECTED_ROW
         mExpSelectedRow = lngSelectedRow

         Unload frm
      Else
         lngSelectedRow = RowCount
         mExpSelectedRow = lngSelectedRow
      End If
   End If

   Set cls = New clsPipeData
   Call cls.Init(gSaSc, ColumnPipe, RowCount, COL_EXP.C_COUNT, rcode)
   Call cls.SetValue(COL_EXP.C_EXP_NAME, "EXP_NAME")
   Call cls.SetValue(COL_EXP.C_AVI_MONEY, "AVAILABLE_BALANCE")
   Call cls.SetValue(COL_EXP.C_EXP_ID, "EXP_ID")
   Call cls.SetValue(COL_EXP.C_EXP_D_ID, "EXP_D_ID")
   Call cls.SetValue(COL_EXP.C_BUDGET_TYPE, "BUDGET_TYPE")
   If bShowLookup Or mExpSelectedRow > 0 Then
      For i = 0 To lngSelectedRow - 1
         txtExpName.Text = cls.GetValue(COL_EXP.C_EXP_NAME)
         txtBudgetType.Text = cls.GetValue(COL_EXP.C_BUDGET_TYPE)
         mExpId = cls.GetValue(COL_EXP.C_EXP_ID)
         mExpDId = cls.GetValue(COL_EXP.C_EXP_D_ID)
         txtExpName.id = mExpId
      Next i
   Else
      If RowCount > 1 Then
         For i = 0 To RowCount
            txtExpName.Text = cls.GetValue(COL_EXP.C_EXP_NAME)
            txtBudgetType.Text = cls.GetValue(COL_EXP.C_BUDGET_TYPE)
            mExpId = cls.GetValue(COL_EXP.C_EXP_ID)
            mExpDId = cls.GetValue(COL_EXP.C_EXP_D_ID)
            txtExpName.id = mExpId
'            If mExpDId = mCArray(grdData.row, COL.C_EXP_D_ID) Then Exit For
         Next i
      Else
            txtExpName.Text = cls.GetValue(COL_EXP.C_EXP_NAME)
            txtBudgetType.Text = cls.GetValue(COL_EXP.C_BUDGET_TYPE)
            mExpId = cls.GetValue(COL_EXP.C_EXP_ID)
            mExpDId = cls.GetValue(COL_EXP.C_EXP_D_ID)
            txtExpName.id = mExpId
      End If
   End If
   
   LoadGetExp = True

BEFORE_EXIT:
   Set frm = Nothing
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Set frm = Nothing
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadGetExp")
   err.Raise gErrhandler.LastErrNo, "LoadGetExp", gErrhandler.LastErrMsg
End Function

