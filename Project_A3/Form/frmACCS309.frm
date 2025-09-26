VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmACCS309 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   8400
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   15360
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   8400
   ScaleWidth      =   15360
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdDetailAccount 
      Caption         =   "รายละเอียดการลงบัญชี"
      Height          =   375
      Left            =   5550
      TabIndex        =   69
      Top             =   6705
      Width           =   1905
   End
   Begin VB.CommandButton cmdFind 
      Caption         =   "..."
      Enabled         =   0   'False
      Height          =   315
      Left            =   3270
      TabIndex        =   1
      TabStop         =   0   'False
      Top             =   180
      Width           =   375
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6795
      Left            =   0
      TabIndex        =   30
      Top             =   -120
      Width           =   11715
      Begin VB.Frame FrameCheque 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   2655
         Left            =   990
         TabIndex        =   48
         Top             =   3450
         Width           =   9525
         Begin VB.CommandButton CmdFindCheque 
            Caption         =   "..."
            Height          =   315
            Left            =   3300
            TabIndex        =   16
            Top             =   90
            Width           =   375
         End
         Begin EMS.SmartTextBox txtChequeNO 
            Height          =   315
            Left            =   1530
            TabIndex        =   15
            Top             =   105
            Width           =   1695
            _ExtentX        =   2990
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
            InputStyle      =   1
            MaxLength       =   8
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
            Height          =   975
            Left            =   1545
            TabIndex        =   22
            Top             =   1350
            Width           =   7125
            _ExtentX        =   12568
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
            MaxLength       =   250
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
         Begin EMS.SmartTextBox txtBank 
            Height          =   315
            Left            =   1545
            TabIndex        =   18
            TabStop         =   0   'False
            Top             =   510
            Width           =   4035
            _ExtentX        =   7117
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
         Begin EMS.SmartTextBox txtBranch 
            Height          =   315
            Left            =   6525
            TabIndex        =   19
            TabStop         =   0   'False
            Top             =   510
            Width           =   2145
            _ExtentX        =   3784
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
         Begin EMS.SmartTextBox txtChequeAmt 
            Height          =   315
            Left            =   6525
            TabIndex        =   21
            TabStop         =   0   'False
            Top             =   930
            Width           =   2145
            _ExtentX        =   3784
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
         Begin EMS.SmartTextBox txtPayee 
            Height          =   315
            Left            =   1545
            TabIndex        =   20
            TabStop         =   0   'False
            Top             =   930
            Width           =   4035
            _ExtentX        =   7117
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
         Begin EMS.SmartTextBox txtChequeDate 
            Height          =   315
            Left            =   4440
            TabIndex        =   17
            TabStop         =   0   'False
            Top             =   100
            Width           =   1140
            _ExtentX        =   2011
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
         Begin VB.Label lblChequeDate 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "วันที่ "
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   4020
            TabIndex        =   55
            Top             =   150
            Width           =   375
         End
         Begin VB.Label lblPayee 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "สั่งจ่าย"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   960
            TabIndex        =   54
            Top             =   990
            Width           =   435
         End
         Begin VB.Label lblTransAmt 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "จำนวนเงิน "
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   5490
            TabIndex        =   53
            Top             =   990
            Width           =   975
         End
         Begin VB.Label lblBranch 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "สาขา "
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   6090
            TabIndex        =   52
            Top             =   570
            Width           =   375
         End
         Begin VB.Label lblBank 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "ธนาคาร"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   420
            TabIndex        =   51
            Top             =   570
            Width           =   975
         End
         Begin VB.Label lblChequeNO 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "เลขที่"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   420
            TabIndex        =   50
            Top             =   150
            Width           =   975
         End
         Begin VB.Label lblComment 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "หมายเหตุ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   630
            TabIndex        =   49
            Top             =   1350
            Width           =   765
         End
      End
      Begin VB.Frame FrameCash 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   2580
         Left            =   990
         TabIndex        =   36
         Top             =   3450
         Width           =   9135
         Begin EMS.SmartTextBox txtCashAmt 
            Height          =   315
            Left            =   1530
            TabIndex        =   13
            Top             =   105
            Width           =   1695
            _ExtentX        =   2990
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
            InputStyle      =   2
            MaxValue        =   9999999999999.99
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
            DisableBorderColor=   14737632
         End
         Begin EMS.SmartTextBox txtCashRemark 
            Height          =   975
            Left            =   1530
            TabIndex        =   14
            Top             =   540
            Width           =   7035
            _ExtentX        =   12409
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
            MaxLength       =   250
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
         Begin VB.Label lblCashComment 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "หมายเหตุ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   630
            TabIndex        =   38
            Top             =   540
            Width           =   765
         End
         Begin VB.Label lblCash 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "จำนวนเงิน"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   420
            TabIndex        =   37
            Top             =   120
            Width           =   975
         End
      End
      Begin VB.Frame Frame3 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   525
         Left            =   990
         TabIndex        =   56
         Top             =   2910
         Width           =   4635
         Begin VB.OptionButton optCheque 
            BackColor       =   &H00FFFFFF&
            Caption         =   "เช็ค"
            Height          =   375
            Left            =   2655
            TabIndex        =   12
            Top             =   120
            Width           =   855
         End
         Begin VB.OptionButton optCash 
            BackColor       =   &H00FFFFFF&
            Caption         =   "เงินสด"
            Height          =   375
            Left            =   1515
            TabIndex        =   11
            Top             =   120
            Value           =   -1  'True
            Width           =   1065
         End
         Begin VB.Label lvlMoneyType 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "ประเภท"
            ForeColor       =   &H00FF0000&
            Height          =   225
            Left            =   180
            TabIndex        =   57
            Top             =   180
            Width           =   1215
         End
      End
      Begin VB.Frame Frame4 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "ข้อมูลผู้ใช้"
         Height          =   495
         Left            =   60
         TabIndex        =   39
         Top             =   6240
         Width           =   11535
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   600
            TabIndex        =   40
            TabStop         =   0   'False
            Top             =   135
            Width           =   1995
            _ExtentX        =   3519
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   14737632
            DisableForeColor=   0
            Enabled         =   0   'False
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
         Begin EMS.SmartTextBox txtCreateDate 
            Height          =   315
            Left            =   3300
            TabIndex        =   41
            TabStop         =   0   'False
            Top             =   135
            Width           =   2055
            _ExtentX        =   3625
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   14737632
            DisableForeColor=   0
            Enabled         =   0   'False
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
         Begin EMS.SmartTextBox txtUpdateUser 
            Height          =   315
            Left            =   6240
            TabIndex        =   42
            TabStop         =   0   'False
            Top             =   135
            Width           =   1995
            _ExtentX        =   3519
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   14737632
            DisableForeColor=   0
            Enabled         =   0   'False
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
         Begin EMS.SmartTextBox txtUpdateDate 
            Height          =   315
            Left            =   9300
            TabIndex        =   43
            TabStop         =   0   'False
            Top             =   135
            Width           =   2175
            _ExtentX        =   3836
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   14737632
            DisableForeColor=   0
            Enabled         =   0   'False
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
         Begin VB.Label lblUpdateUser 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            Height          =   255
            Left            =   5520
            TabIndex        =   47
            Top             =   180
            Width           =   735
         End
         Begin VB.Label lblUpdateDate 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   255
            Left            =   8340
            TabIndex        =   46
            Top             =   180
            Width           =   915
         End
         Begin VB.Label lblCreateDate 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   255
            Left            =   2640
            TabIndex        =   45
            Top             =   180
            Width           =   855
         End
         Begin VB.Label lblCreateUser 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   255
            Left            =   60
            TabIndex        =   44
            Top             =   180
            Width           =   555
         End
      End
      Begin VB.Frame Frame1 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "เงื่อนไขการค้นหา"
         Height          =   2775
         Left            =   990
         TabIndex        =   31
         Top             =   180
         Width           =   10635
         Begin VB.CommandButton cmdRefNo 
            Caption         =   "..."
            Height          =   315
            Left            =   9630
            TabIndex        =   72
            Top             =   2310
            Width           =   375
         End
         Begin VB.ComboBox cboRefNoType 
            Height          =   315
            ItemData        =   "frmACCS309.frx":0000
            Left            =   3990
            List            =   "frmACCS309.frx":0002
            Style           =   2  'Dropdown List
            TabIndex        =   71
            Top             =   2340
            Width           =   2310
         End
         Begin VB.OptionButton optBankTransf 
            BackColor       =   &H00FFFFFF&
            Caption         =   "โอนเงิน"
            Height          =   200
            Left            =   1500
            TabIndex        =   70
            Top             =   2370
            Width           =   855
         End
         Begin VB.CommandButton cmdTranChequeDate 
            Height          =   315
            Left            =   6360
            Style           =   1  'Graphical
            TabIndex        =   66
            Top             =   960
            Width           =   375
         End
         Begin VB.CommandButton cmdDeposit 
            Caption         =   "..."
            Height          =   315
            Left            =   9210
            TabIndex        =   65
            Top             =   1620
            Width           =   375
         End
         Begin EMS.SmartTextBox txtDepositRcp 
            Height          =   315
            Left            =   7470
            TabIndex        =   64
            TabStop         =   0   'False
            Top             =   1620
            Width           =   1695
            _ExtentX        =   2990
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
         Begin VB.Frame fraInsSeqNo 
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   0  'None
            Height          =   420
            Left            =   3390
            TabIndex        =   59
            Top             =   1560
            Width           =   2055
            Begin VB.OptionButton optSeqNo2 
               BackColor       =   &H00FFFFFF&
               Caption         =   "2"
               Enabled         =   0   'False
               Height          =   195
               Left            =   1350
               TabIndex        =   62
               Top             =   120
               Width           =   465
            End
            Begin VB.OptionButton optSeqNo1 
               BackColor       =   &H00FFFFFF&
               Caption         =   "1"
               Enabled         =   0   'False
               Height          =   195
               Left            =   720
               TabIndex        =   61
               Top             =   120
               Width           =   495
            End
            Begin VB.Label labSeqNo 
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "งวดที่"
               Height          =   195
               Left            =   120
               TabIndex        =   60
               Top             =   120
               Width           =   405
            End
         End
         Begin VB.OptionButton optIncrease 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ถอนรายได้ดอกเบี้ย"
            Height          =   200
            Left            =   1515
            TabIndex        =   58
            Top             =   1680
            Width           =   1725
         End
         Begin EMS.SmartTextBox txtReceiptNo 
            Height          =   315
            Left            =   7890
            TabIndex        =   9
            TabStop         =   0   'False
            Top             =   1290
            Width           =   1695
            _ExtentX        =   2990
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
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
         Begin VB.CheckBox chkReceipt 
            BackColor       =   &H00FFFFFF&
            Caption         =   "เงินหลักประกันสู้ราคา/เงินประกันสัญญา/เงินยืมทดรองจ่าย ใบเสร็จเลขที่"
            Height          =   200
            Left            =   2400
            TabIndex        =   8
            Top             =   1347
            Width           =   5385
         End
         Begin VB.ComboBox cboBookBank 
            Height          =   315
            Left            =   1515
            Style           =   2  'Dropdown List
            TabIndex        =   3
            Top             =   540
            Width           =   8100
         End
         Begin VB.CommandButton cmdCalen 
            Height          =   315
            Left            =   2730
            Style           =   1  'Graphical
            TabIndex        =   5
            Top             =   930
            Width           =   375
         End
         Begin VB.OptionButton optWithdraw 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ถอน"
            Height          =   200
            Left            =   1515
            TabIndex        =   7
            Top             =   2010
            Width           =   705
         End
         Begin VB.OptionButton optDeposite 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ฝาก"
            Height          =   200
            Left            =   1515
            TabIndex        =   6
            Top             =   1347
            Width           =   705
         End
         Begin EMS.SmartTextBox txtOrg 
            Height          =   315
            Left            =   2700
            TabIndex        =   2
            TabStop         =   0   'False
            Top             =   135
            Width           =   6890
            _ExtentX        =   12144
            _ExtentY        =   556
            BackColor       =   14737632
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
         Begin MSMask.MaskEdBox mskOrg 
            Height          =   315
            Left            =   1515
            TabIndex        =   0
            Top             =   135
            Width           =   720
            _ExtentX        =   1270
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            Enabled         =   0   'False
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskTransDate 
            Height          =   315
            Left            =   1515
            TabIndex        =   4
            Top             =   930
            Width           =   1140
            _ExtentX        =   2011
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            Enabled         =   0   'False
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox MskTranChequeDate 
            Height          =   315
            Left            =   5130
            TabIndex        =   67
            Top             =   960
            Width           =   1140
            _ExtentX        =   2011
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtRefNo 
            Height          =   315
            Left            =   7830
            TabIndex        =   73
            TabStop         =   0   'False
            Top             =   2310
            Width           =   1755
            _ExtentX        =   3096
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
         Begin VB.CommandButton cmdReceipt 
            Caption         =   "..."
            Height          =   315
            Left            =   9630
            TabIndex        =   10
            Top             =   1290
            Width           =   375
         End
         Begin VB.Label lblRefNoType 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ประเภทเอกสารอ้างอิง"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   2430
            TabIndex        =   75
            Top             =   2370
            Width           =   1515
         End
         Begin VB.Label lblRefNo 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "เอกสารอ้างอิงเลขที่"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   6420
            TabIndex        =   74
            Top             =   2370
            Width           =   1335
         End
         Begin VB.Label lblTranChequeDate 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่เงินเข้าบัญชี"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   222
               Weight          =   400
               Underline       =   -1  'True
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   3720
            TabIndex        =   68
            Top             =   1020
            Width           =   1290
         End
         Begin VB.Label labDeposit 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "อ้างอิงใบเสร็จรับเงินเลขที่"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   5580
            TabIndex        =   63
            Top             =   1680
            Width           =   1785
         End
         Begin VB.Label lblDate 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ฝาก/ถอน"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   222
               Weight          =   400
               Underline       =   -1  'True
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   105
            TabIndex        =   35
            Top             =   990
            Width           =   1290
         End
         Begin VB.Label lblOrg 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "หน่วยงาน"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   675
            TabIndex        =   34
            Top             =   195
            Width           =   720
         End
         Begin VB.Label lblBookBank 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "บัญชีธนาคาร"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   420
            TabIndex        =   33
            Top             =   600
            Width           =   975
         End
         Begin VB.Label lblTransType 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "ประเภทรายการ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   180
            TabIndex        =   32
            Top             =   1320
            Width           =   1215
         End
      End
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   9000
      TabIndex        =   27
      Top             =   6705
      Width           =   1335
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   4170
      TabIndex        =   26
      Top             =   6705
      Width           =   1335
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1410
      TabIndex        =   24
      Top             =   6705
      Width           =   1335
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   30
      TabIndex        =   23
      Top             =   6705
      Width           =   1335
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2790
      TabIndex        =   25
      Top             =   6705
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10380
      TabIndex        =   29
      Top             =   6705
      Width           =   1335
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10380
      TabIndex        =   28
      Top             =   6705
      Width           =   1335
   End
End
Attribute VB_Name = "frmACCS309"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS309"
Private Const SCREEN_ID = "ACCS309"
Private Const TITLE_NAME = "บันทึกนำฝากเงิน - ถอนเงิน"

Public Event UnloadForm()

Private CountAct As Long
'Private Const FIRST_COMBO_INDEX = 0
Private Const FIRST_COMBO_INDEX = -1

Private Const MONEY_TYPE_CASH As String = "C"
Private Const MONEY_TYPE_CHEQUE As String = "Q"
Private Const MONEY_TYPE_BANK_TRANSF As String = "T"

Private Const TRANS_TYPE_DEPOSIT As String = "D"
Private Const TRANS_TYPE_INCREASE As String = "I"
Private Const TRANS_TYPE_WITHDRAW As String = "W"
Private Const TRANS_TYPE_BANK_TRANSF As String = "T"

Private Const INS_SEQ_NO_1 As String = "1"
Private Const INS_SEQ_NO_2 As String = "2"

Private Const BANK_TRANSF_REF_NO_TYPE_RECEIPT As String = "R"
Private Const BANK_TRANSF_REF_NO_TYPE_BORROW As String = "B"

Private Const IDX_BANK_TRANSF_REF_NO_TYPE_RECEIPT = 0
Private Const IDX_BANK_TRANSF_REF_NO_TYPE_BORROW = 1

Private Const BANK_TRANSF_TYPE_IN As String = "I"
Private Const BANK_TRANSF_TYPE_OUT As String = "O"

Private engine As String
Private iMode As Enum_ScrMode
Private mClsJr As clsAccJournal
Private sOrgId As String
Private sReceiptNo As String
Private sReceiptId As String
Private sReceiptDate As String
Private sCheque_ID As String
Private sA2_Cheque_ID As String
Private sChequeNO As String
Private sChequeDate As String
Private sPayee As String
Private sChequeAmt As String
Private sBankName As String
Private sBranchName As String
Private sCash As String
Private sComment As String
Private sCashComment As String
Private sBankTransID As String
Private sBookBankNo As String
Private sBookBankName As String
Private sBookBankID As String
Private sTransDate As String
Private sTransType As String
Private sMoneyType As String
Private sInsSeqNo As String
Private sTransAmt As String
Private sBookBankType As String
Private sCreateUser As String
Private sCreateDateTime As String
Private sUpdateUser As String
Private sUpdateDateTime As String
Private mBudgetYear As String
Private sMode As Boolean

Private sRefNoType As String
Private sBankTransfType As String
Private sRVBankTransfId As String
Private sBorrowId As String
Private sRefDocNo As String
Private sRefDocDate As String
Private mHavePermissionBankTransf As Boolean

Private Enum COL
   C_ACC_ID = 0
   C_EF_TYPE
   C_JR_FLAG
   C_JR_DESC
   count
End Enum

Private sAdd As Boolean
Private sUpdate As Boolean

Private mClsOrg As clsOrg
Private mCGridEX As CGridEX
Private mCArray_BookBank As CgrdArray
Private mCArray As CgrdArray
Dim blnEOF As Boolean
Private mFlagForWarning As Boolean
Private mTask As String
Private mDocNo As String

Public Property Let P_FLAG_FOR_WARNING(value As Boolean)
   mFlagForWarning = value
End Property

Public Property Let P_TASK(value As String)
   mTask = value
End Property

Public Property Let P_DOC_NO(value As String)
   mDocNo = value
End Property

Private Sub cboBookBank_Click()
On Error GoTo ErrHandle
   
   sBookBankID = mCArray_BookBank(cboBookBank.listindex + 1, COL_BOOK_BANK.BOOK_BANK_ID)
   sBookBankType = mCArray_BookBank(cboBookBank.listindex + 1, COL_BOOK_BANK.BOOK_BANK_TYPE)
  
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboBookBank_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboRefNoType_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then Exit Sub

   If cboRefNoType.listindex <> -1 And cboRefNoType.Text <> "" Then
      If sAdd Then
         cmdRefNo.Enabled = True
         ClearBankTransfText
      End If
   Else
      cmdRefNo.Enabled = False
      ClearBankTransfText
   End If
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboRefNoType_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboRefNoType_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then Exit Sub
   If cboRefNoType.listindex <> -1 And cboRefNoType.Text <> "" Then
      If sAdd Then
         cmdRefNo.Enabled = True
         ClearBankTransfText
      End If
   Else
      cmdRefNo.Enabled = False
      ClearBankTransfText
   End If
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboRefNoType_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub chkReceipt_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Call SetReceipt(True, chkReceipt.value)
   If sAdd Then
      ClearChequeText
      txtChequeNo.Text = ""
      ClearCashText
      SetBookBank
   End If
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "chkReceipt_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle
'   FrameCheque.Visible = False
'   FrameCash.Visible = True
   If Not mLock.LockUI Then
      Exit Sub
   End If

   optDeposite.value = True
   Call SetReceipt(optDeposite.value, False)
   Call SetMoneyType(MONEY_TYPE_CASH, True)
   Call ClearText
   
   Call SetLockUI(True, True)
   Call SetButton(Add)
   
   If gUser.ORG_CENTER = "Y" Then
      mskOrg.Enabled = False
      cmdFind.Enabled = False
   End If
   
   cmdDetailAccount.Visible = False
   cmdDetailAccount.Enabled = False
   cmdCalen.Enabled = True
   cboBookBank.Enabled = True
   mskTransDate.Enabled = True
   cmdTranChequeDate.Enabled = True
   MskTranChequeDate.Enabled = True
   Call LoadComboData
   cboBookBank.listindex = FIRST_COMBO_INDEX
   If cboBookBank.Enabled And cboBookBank.Visible Then cboBookBank.SetFocus
   sAdd = True
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAdd_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   
   If sUpdate Then
      SetButton (Ready)
      If sBankTransID <> "" Then
         cmdDetailAccount.Visible = True
         cmdDetailAccount.Enabled = True
      Else
         cmdDetailAccount.Visible = False
         cmdDetailAccount.Enabled = False
      End If
      
      
      Call LoadGetBankTrans
   End If
   If sAdd = True Then
      Call ClearText
      Call SetInitialData
      Call SetButton(Initial)
   End If
   Call SetLockUI(False, False)
   sAdd = False
   sUpdate = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDelete_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   If MsgBox(GetMsg(Delete_Data_Confirm, "นำฝากเงิน-ถอนเงิน"), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
   If DeleteData Then
      Call SetInitialData
      Call SetButton(Initial)
      cmdDetailAccount.Visible = False
      cmdDetailAccount.Enabled = False
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDelete_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If

End Sub

Private Sub cmdDeposit_Click()
On Error GoTo ErrHandle
Dim frm As frmACCS309_2
Dim insSeqNo As String
Dim i As Integer
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set frm = New frmACCS309_2
   frm.pRevenueTypeId = "14"
   frm.Show vbModal
   
   
   If Not frm.P_CANCEL Then
         Call ClearChequeText
         txtDepositRcp.Text = frm.P_RCP_NO
         sReceiptId = frm.P_RCP_ID
         sReceiptDate = frm.P_RCP_DATE
         optCash.value = True
         sChequeAmt = frm.P_RCP_AMT
         txtCashAmt.Text = Format_Number(frm.P_RCP_AMT)
         
         insSeqNo = frm.P_DPS_SEQ_NO
         If insSeqNo = "1" Then
            optSeqNo1.value = True
            optSeqNo2.value = False
         Else
            optSeqNo1.value = False
            optSeqNo2.value = True
         End If
         
         sBookBankNo = frm.P_DPS_BOOK_BANK_NO
         sBookBankName = frm.P_DPS_BOOK_BANK_NAME
         sBookBankID = frm.P_DPS_BOOK_BANK_ID
         
         For i = 0 To cboBookBank.ListCount - 1
            If sBookBankID = mCArray_BookBank(i + 1, COL_BOOK_BANK.BOOK_BANK_ID) Then
               cboBookBank.listindex = i
               Exit For
            End If
         Next i
      
         cboBookBank.Enabled = False
      Call SetLockUI(False, False)
      txtRemark.Enabled = FrameCheque.Visible
      txtCashRemark.Enabled = FrameCash.Visible
      txtCashAmt.Enabled = False
   End If

BEFORE_EXIT:
   Unload frm
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDeposit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDetailAccount_Click()
On Error GoTo ErrHandle
Dim frm2 As frmJournalTracking
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Set frm2 = New frmJournalTracking
  If Not frm2.SelectCancel Then
      
         frm2.P_ORG_ID = gUser.ORG_ID
         frm2.P_ORG_CENTER = gUser.ORG_CENTER
         frm2.P_DOC_TYPE = "A302"
         frm2.P_DOC_ID = sBankTransID
         frm2.P_SERVICE_OPTION = "T"
         frm2.P_APP_CODE = "A3"
         Load frm2
         Call Openform_Child(frm2, frmMain.hWnd, True)
   End If
 
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDetailAccount_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle
   cmdDetailAccount.Visible = False
   cmdDetailAccount.Enabled = False
   Call SetLockUI(False, True)
   Call SetButton(edit)
   If optCash.value Then
      If optIncrease.value = True Then
         txtCashAmt.Enabled = False
      Else
         txtCashAmt.Enabled = IIf(Len(txtReceiptNo.Text) = 0, True, False)
      End If
      If txtCashAmt.Enabled Then
         txtCashAmt.SetFocus
      Else
         If txtRemark.Enabled And txtRemark.Visible Then txtRemark.SetFocus
      End If
   ElseIf optCheque.value Then
      If txtRemark.Enabled Then txtRemark.SetFocus
   ElseIf optBankTransf.value Then
      txtCashAmt.Enabled = False
   End If
   sUpdate = True
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle

   Call DoExit
   RaiseEvent UnloadForm
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdFind_Click()
On Error GoTo ErrHandle

   Call OnCmdOrgClick(mskOrg, txtOrg, mClsOrg)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdFind_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function LookUpAccJR() As Boolean
On Error GoTo ErrHandle
   Dim i As Long
   Dim jrAmt As String

   LookUpAccJR = False
   Set mClsJr = New clsAccJournal
   Call mClsJr.Initialize
   Call mClsJr.AddHeader(mBudgetYear, gUser.ORG_ID, DateDMY2YMD(mskTransDate.Text), mCArray(1, COL.C_JR_DESC), mCArray(1, COL.C_EF_TYPE))

   For i = 1 To mCArray.ItemCount
      jrAmt = "0.00"
      If optCash.value Then
         jrAmt = txtCashAmt.Text
      ElseIf optCheque.value Then
         jrAmt = txtChequeAmt.Text
      ElseIf optBankTransf.value Then
         jrAmt = txtCashAmt.Text
      End If

      Call mClsJr.AddJrDetail(mCArray(i, COL.C_JR_FLAG), Unformat_Money(jrAmt), mCArray(i, COL.C_ACC_ID), "", "", "")
   Next i

   If Not mClsJr.ShowLookUpAccJR Then GoTo BEFORE_EXIT
   LookUpAccJR = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LookUpAccJR")
   Err.Raise gErrhandler.LastErrNo, "LookUpAccJR", gErrhandler.LastErrMsg
End Function

Private Sub cmdReceipt_Click()
On Error GoTo ErrHandle
Dim frm As frmACCS309_2
Dim i As Integer
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set frm = New frmACCS309_2
   frm.Show vbModal

   If Not frm.P_CANCEL Then
      Call ClearChequeText
      txtReceiptNo.Text = frm.P_RCP_NO
      sReceiptId = frm.P_RCP_ID
      sReceiptDate = frm.P_RCP_DATE
      sComment = frm.P_REMARK
      
      If frm.P_PAY_TYPE = "CS" Then
         optCash.value = True
         Call SetCanEditCash(True)
         sChequeAmt = frm.P_RCP_AMT
         txtCashAmt.Text = Format_Number(frm.P_RCP_AMT)
      Else
         optCheque.value = True
         Call SetCanEditCheque(True)
         txtChequeNo.Text = frm.P_RV_CHEQUE_NO
         sA2_Cheque_ID = frm.P_RV_CHEQUE_ID
         txtChequeDate.Text = frm.P_RV_CHEQUE_DATE
         txtBank.Text = frm.P_BANK_NAME
         txtBranch.Text = frm.P_RV_CHEQUE_BRANCH
         txtPayee.Text = frm.P_PAYEE_NAME
         txtChequeAmt.Text = Format_Number(frm.P_RCP_AMT)
      End If
      
         sBookBankNo = frm.P_DPS_BOOK_BANK_NO
         sBookBankName = frm.P_DPS_BOOK_BANK_NAME
         sBookBankID = frm.P_DPS_BOOK_BANK_ID
         
         For i = 0 To cboBookBank.ListCount - 1
            If sBookBankID = mCArray_BookBank(i + 1, COL_BOOK_BANK.BOOK_BANK_ID) Then
               cboBookBank.listindex = i
               Exit For
            End If
         Next i
         
      Call SetLockUI(False, False)
      txtCashRemark.Text = sComment
      txtRemark.Text = sComment
      txtRemark.Enabled = FrameCheque.Visible
      txtCashRemark.Enabled = FrameCash.Visible
   End If

BEFORE_EXIT:
   Unload frm
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdReceipt_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdRefNo_Click()
On Error GoTo ErrHandle
Dim frm As frmACCS309_3
Dim i As Integer
   If Not mLock.LockUI Then Exit Sub

   If optBankTransf.value = True And cboRefNoType.listindex <> -1 And cboRefNoType.Text <> "" Then
      If gUser.IsOrgCenter Then
         If cboRefNoType.listindex = IDX_BANK_TRANSF_REF_NO_TYPE_RECEIPT Then
            sRefNoType = BANK_TRANSF_REF_NO_TYPE_RECEIPT
         End If
   
         If cboRefNoType.listindex = IDX_BANK_TRANSF_REF_NO_TYPE_BORROW Then
            sRefNoType = BANK_TRANSF_REF_NO_TYPE_BORROW
         End If
      Else
         If cboRefNoType.listindex = IDX_BANK_TRANSF_REF_NO_TYPE_BORROW Then
            sRefNoType = BANK_TRANSF_REF_NO_TYPE_BORROW
         End If
      End If
   Else
      sRefNoType = ""
   End If

   Set frm = New frmACCS309_3
   frm.pRefDocType = sRefNoType
   frm.Show vbModal

   If Not frm.P_CANCEL Then
      Call ClearChequeText
      If sRefNoType = BANK_TRANSF_REF_NO_TYPE_RECEIPT Then
         sRVBankTransfId = frm.P_DOC_REF_ID
         sBankTransfType = BANK_TRANSF_TYPE_IN
      End If

      If sRefNoType = BANK_TRANSF_REF_NO_TYPE_BORROW Then
         sBorrowId = frm.P_DOC_REF_ID
         sBankTransfType = BANK_TRANSF_TYPE_OUT
      End If

      sRefDocNo = frm.P_DOC_REF_NO
      sRefDocDate = frm.P_DOC_REF_DATE
      sComment = frm.P_REMARK
      sBookBankNo = frm.P_DPS_BOOK_BANK_NO
      sBookBankName = frm.P_DPS_BOOK_BANK_NAME
      sBookBankID = frm.P_DPS_BOOK_BANK_ID

      For i = 0 To cboBookBank.ListCount - 1
         If sBookBankID = mCArray_BookBank(i + 1, COL_BOOK_BANK.BOOK_BANK_ID) Then
            cboBookBank.listindex = i
            Exit For
         End If
      Next i

      Call SetLockUI(False, False)
      txtRefNo.Text = frm.P_DOC_REF_NO
      txtCashAmt.Text = Format_Number(frm.P_BANK_TRANSF_AMT)
      txtCashRemark.Text = sComment
      txtCashRemark.Enabled = FrameCash.Visible
   End If

BEFORE_EXIT:
   Unload frm
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdRefNo_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSave_Click()
On Error GoTo ErrHandle
   Dim sData As String
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not ValidateData Then GoTo BEFORE_EXIT
   If sAdd Then
      If chkReceipt.value = CHK_TRUE Then
         If Not GetReceipt Then
            GoTo BEFORE_EXIT
         End If
      End If
      If optCheque.value Then
         If sCheque_ID = "" And sA2_Cheque_ID = "" Then
            If Not GetCheque Then GoTo BEFORE_EXIT
         End If
      End If
      If Not GetInsertDetail Then GoTo BEFORE_EXIT
      If Not LookUpAccJR Then GoTo BEFORE_EXIT
      If Not SaveData Then GoTo BEFORE_EXIT
   End If


   If sUpdate Then
      If Not GetInsertDetail Then GoTo BEFORE_EXIT
      If Not LookUpAccJR Then GoTo BEFORE_EXIT
      If Not UpdateData Then
         'Call LoadGetBankTrans
         GoTo BEFORE_EXIT
      End If
   End If

   sAdd = False
   sUpdate = False
   Call LoadGetBankTrans
   Call SetLockUI(False, False)
   Call SetButton(Ready)
   cboBookBank.Enabled = False
   mskTransDate.Enabled = False
   cmdCalen.Enabled = False


BEFORE_EXIT:

   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSave_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If

End Sub

Private Sub cmdFindCheque_Click()
On Error GoTo ErrHandle
Dim frm As frmACCS309_1
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim gBookBankType As String
   
   Set frm = New frmACCS309_1
   frm.Show vbModal
   gBookBankType = ""
    
   If Not frm.SelectCancel Then
      Call ClearChequeText
      sChequeNO = frm.gcheque_NO
      txtChequeNo.Text = sChequeNO
      sCheque_ID = frm.gCheque_ID
      sA2_Cheque_ID = frm.gA2_Cheque_ID
      sChequeDate = frm.gChequeDate
      sPayee = frm.gPayee
      sChequeAmt = frm.gChequeAmt
      sReceiptDate = frm.gRcpDate
      gBookBankType = frm.gBookBankType
      
      Call GetCheque
      If Not mLock Is Nothing Then mLock.UnlockUI
      If txtChequeNo.Enabled Then txtChequeNo.SetFocus
      
     Call LoadComboData(, gBookBankType)

      
   End If

BEFORE_EXIT:
   Unload frm
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdFindCheque_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle

   Dim frm As frmACCS309s
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set frm = New frmACCS309s
   frm.Show vbModal

   If Not frm.SelectCancel Then
      sOrgId = frm.gOrgID
      sBankTransID = frm.gBankTransID
      If Not LoadGetBankTrans Then GoTo BEFORE_EXIT
      Call SetButton(Ready)
      Call SetLockUI(False, False)
   End If

BEFORE_EXIT:
   Unload frm
   If Not frm Is Nothing Then Set frm = Nothing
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

Private Sub LoadSaveData()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not GetInsertDetail Then GoTo BEFORE_EXIT

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "LoadSaveData")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCalen_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskTransDate)
   If Not mLock Is Nothing Then mLock.UnlockUI
   If mskTransDate.Enabled Then mskTransDate.SetFocus

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCalen_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdTranChequeDate_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClickCalendar(MskTranChequeDate)
   If Not mLock Is Nothing Then mLock.UnlockUI
   If MskTranChequeDate.Enabled Then MskTranChequeDate.SetFocus

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdTranChequeDate_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Activate()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If


   frmMain.lblScreenName.Caption = TITLE_NAME
   frmMain.cStatusBar1.FormNo = SCREEN_ID

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Form_Activate")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.Init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray
   Set mClsOrg = New clsOrg

   Me.tag = SCREEN_ID

   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   cmdSearch.tag = "SEARCH"
   mHavePermissionBankTransf = CheckHavePermission(Me.tag, "BANK_TRANSF")

   Call InitForm_Style(Me, True, True)
   Call LoadComboData(False)
   Call SetButton(Initial)
   Call SetInitialData
   cmdDetailAccount.Visible = False
   cmdDetailAccount.Enabled = False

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

Private Sub SetInitialData()
On Error GoTo ErrHandle
   sAdd = False
   sUpdate = False
   cboBookBank.Enabled = False
   Call ClearText
   mskOrg.Text = Format_Org(gUser.ORG_FULLCODE)
   txtOrg.Text = gUser.ORG_NAME
   mskTransDate.Text = gConstMskDate
   MskTranChequeDate.Text = gConstMskDate
   cmdFind.Enabled = False
   cmdCalen.Picture = LoadResPicture("CALENDAR", 0)
   cmdTranChequeDate.Picture = LoadResPicture("CALENDAR", 0)
   cmdCalen.Visible = True
   cmdCalen.Enabled = False
   lblTranChequeDate.Visible = False
   MskTranChequeDate.Visible = False
   cmdTranChequeDate.Visible = False
   txtCashAmt.Text = ""
   txtChequeNo.Text = ""

   txtChequeDate.Enabled = False
   txtChequeAmt.Enabled = False
   txtBank.Enabled = False
   txtBranch.Enabled = False
   txtPayee.Enabled = False

   optDeposite.value = True
   Call SetReceipt(False, False)
   Call SetMoneyType(MONEY_TYPE_CASH, True)
   cboBookBank.listindex = FIRST_COMBO_INDEX

   cboRefNoType.listindex = -1
   cboRefNoType.Clear
   If gUser.IsOrgCenter Then
      cboRefNoType.AddItem "ใบเสร็จรับเงิน"
      cboRefNoType.AddItem "สัญญาเงินยืมทดรองจ่าย"
   Else
      cboRefNoType.AddItem ""
      cboRefNoType.AddItem "สัญญาเงินยืมทดรองจ่าย"
   End If

   Call SetLockUI(False, False)
   
   If mFlagForWarning Then
      optDeposite.value = True
      Call SetReceipt(optDeposite.value, False)
      Call SetMoneyType(MONEY_TYPE_CASH, True)
      Call ClearText
      
      Call SetLockUI(True, True)
      Call SetButton(Add)
      
      If gUser.ORG_CENTER = "Y" Then
         mskOrg.Enabled = False
         cmdFind.Enabled = False
      End If
      
      cmdCalen.Enabled = True
      cboBookBank.Enabled = True
      mskTransDate.Enabled = True
      Call LoadComboData
      cboBookBank.listindex = FIRST_COMBO_INDEX
      sAdd = True
   
      Select Case mTask
         Case TASK_RECEIPT
            Call SetMoneyType(MONEY_TYPE_CASH)
            Call SetCanEditCash(True)
            chkReceipt.value = CHECKED
            Call SetReceipt(True, chkReceipt.value)
            
            txtReceiptNo.Text = mDocNo
            If Not GetReceipt Then
               GoTo BEFORE_EXIT
            End If
            
         Case TASK_CHEQUE
            optCheque.value = True
            Call SetReceipt(False, False)
            Call SetMoneyType(MONEY_TYPE_CHEQUE)
            Call SetCanEditCheque(True)
            
            txtChequeNo.Text = mDocNo
            If Not GetCheque Then
               GoTo BEFORE_EXIT
            End If
            
      End Select
      Call SetBookBank
   End If
   
   mFlagForWarning = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetInitialData")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function LoadData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim pData() As String
Dim i As Long
Dim pCode As String
Dim pMsg As String
Dim cls As clsPipeData
Dim sflag As String

   LoadData = False

   Call LoadComboData

   LoadData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function GetReceipt() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim pData() As String
Dim retCode As String
Dim i As Long
Dim pCode As String
Dim pMsg As String
Dim cls As clsPipeData
Dim bailType As String

   GetReceipt = False
   
   sOrgId = gUser.ORG_ID
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "OUTPUT_OPTION", "C") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", sOrgId) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "RCP_NO_FROM", Trim$(txtReceiptNo.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RCP_NO_TO", Trim$(txtReceiptNo.Text)) Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSaSc, "A3_LstReceiptForBankTrans", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

'   rowCount = val(SASDGetValue(gSaSc, rcode, ROW_COUNT))
'   If rowCount <= 0 Then
'      GetReceipt = False
'      GoTo BEFORE_EXIT
'   End If
   sReceiptId = SASDGetValue(gSaSc, rcode, "RCP_ID")
   sReceiptNo = SASDGetValue(gSaSc, rcode, "RCP_NO")
   sMoneyType = SASDGetValue(gSaSc, rcode, "PAY_TYPE")
   sComment = SASDGetValue(gSaSc, rcode, "REMARK")
   If sMoneyType = "CS" Then
      sMoneyType = MONEY_TYPE_CASH
      optCash.value = True
      Call SetCanEditCash(True)
      txtCashAmt.Text = Format_Number(SASDGetValue(gSaSc, rcode, "RCP_AMT"))
   ElseIf sMoneyType = "CQ" Then
      sMoneyType = MONEY_TYPE_CHEQUE
      optCheque.value = True
      Call SetCanEditCheque(True)
      txtChequeAmt.Text = Format_Number(SASDGetValue(gSaSc, rcode, "RCP_AMT"))
      txtChequeNo.Text = SASDGetValue(gSaSc, rcode, "RV_CHEQUE_NO")
      sA2_Cheque_ID = SASDGetValue(gSaSc, rcode, "RV_CHEQUE_ID")
      txtChequeDate.Text = ThaiDate(SASDGetValue(gSaSc, rcode, "RV_CHEQUE_DATE"))
      txtBranch.Text = SASDGetValue(gSaSc, rcode, "RV_CHEQUE_BRANCH")
      txtBank.Text = SASDGetValue(gSaSc, rcode, "BANK_NAME")
      txtPayee.Text = SASDGetValue(gSaSc, rcode, "PAYEE_NAME")
   End If

   Call SetLockUI(False, False)
   txtCashRemark.Text = sComment
   txtRemark.Text = sComment
   txtRemark.Enabled = FrameCheque.Visible
   txtCashRemark.Enabled = FrameCash.Visible

   GetReceipt = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetReceipt")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function UpdateData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim pData() As String
Dim i As Long
Dim pCode As String
Dim pMsg As String
Dim cls As clsPipeData
Dim sflag As String
   UpdateData = False

   If optCash.value = True Then
      sMoneyType = MONEY_TYPE_CASH
   ElseIf optCheque.value = True Then
      sMoneyType = MONEY_TYPE_CHEQUE
   ElseIf optBankTransf.value = True Then
      sMoneyType = MONEY_TYPE_BANK_TRANSF
   End If

   If optDeposite.value = True Then
      sTransType = TRANS_TYPE_DEPOSIT
   ElseIf optIncrease.value = True Then
      sTransType = TRANS_TYPE_INCREASE
   ElseIf optWithdraw.value = True Then
      sTransType = TRANS_TYPE_WITHDRAW
   ElseIf optBankTransf.value = True Then
      sTransType = TRANS_TYPE_BANK_TRANSF
   End If

   If optIncrease.value = True Then
      If optSeqNo1.value = True Then
          sInsSeqNo = INS_SEQ_NO_1
      ElseIf optSeqNo2.value = True Then
          sInsSeqNo = INS_SEQ_NO_2
      End If
   Else
      sInsSeqNo = ""
   End If

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BANK_TRANS_ID", sBankTransID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BOOK_BANK_ID", sBookBankID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TRANS_DATE", DateDMY2YMD(mskTransDate.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TRANS_TYPE", sTransType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "MONEY_TYPE", sMoneyType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "INS_SEQ_NO", sInsSeqNo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RCP_ID", sReceiptId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CHEQUE_ID", sCheque_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "A2_CHEQUE_ID", sA2_Cheque_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CHEQUE_NO", sChequeNO) Then GoTo BEFORE_EXIT
   If Not mClsJr.AddVar_InsAcc(pSASD) Then GoTo BEFORE_EXIT
   If sMoneyType = MONEY_TYPE_CASH Or sMoneyType = MONEY_TYPE_BANK_TRANSF Then
      If Not SASDAddVar(gSaSc, pSASD, "TRANS_AMT", UnFormat_Number(Trim$(txtCashAmt.Text))) Then GoTo BEFORE_EXIT
   ElseIf sMoneyType = MONEY_TYPE_CHEQUE Then
      If Not SASDAddVar(gSaSc, pSASD, "TRANS_AMT", UnFormat_Number(Trim$(txtChequeAmt.Text))) Then GoTo BEFORE_EXIT
   End If

   If sMoneyType = MONEY_TYPE_CASH Or sMoneyType = MONEY_TYPE_BANK_TRANSF Then
      If Not SASDAddVar(gSaSc, pSASD, "REMARK", Trim$(txtCashRemark.Text)) Then GoTo BEFORE_EXIT
   ElseIf sMoneyType = MONEY_TYPE_CHEQUE Then
      If Not SASDAddVar(gSaSc, pSASD, "REMARK", Trim$(txtRemark.Text)) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "CASHED_DATE", DateDMY2YMD(MskTranChequeDate.Text)) Then GoTo BEFORE_EXIT
   End If

   If sTransType = TRANS_TYPE_BANK_TRANSF Then
      If Not SASDAddVar(gSaSc, pSASD, "BANK_TRANSF_TYPE", sBankTransfType) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "RV_BANK_TRANSF_ID", sRVBankTransfId) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "BORROW_ID", sBorrowId) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "REF_DOC_NO", sRefDocNo) Then GoTo BEFORE_EXIT
   End If

   If Not SASDAddVar(gSaSc, pSASD, "USER_NAME", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "USER_FULLNAME", "") Then GoTo BEFORE_EXIT
   If Not modUtil.CallService(gSaSc, "A3_UpdBankTrans", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   UpdateData = True
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "UpdateData")
   Err.Raise gErrhandler.LastErrNo, "UpdateData", gErrhandler.LastErrMsg
End Function

Private Function SaveData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim pData() As String
Dim i As Long
Dim pCode As String
Dim pMsg As String
Dim cls As clsPipeData
Dim sflag As String

   SaveData = False
   mCArray.Clear

   If optCash.value = True Then
      sMoneyType = MONEY_TYPE_CASH
   ElseIf optCheque.value = True Then
      sMoneyType = MONEY_TYPE_CHEQUE
   ElseIf optBankTransf.value = True Then
      sMoneyType = MONEY_TYPE_BANK_TRANSF
   End If

   If optDeposite.value = True Then
      sTransType = TRANS_TYPE_DEPOSIT
   ElseIf optIncrease.value = True Then
      sTransType = TRANS_TYPE_INCREASE
   ElseIf optWithdraw.value = True Then
      sTransType = TRANS_TYPE_WITHDRAW
   ElseIf optBankTransf.value = True Then
      sTransType = TRANS_TYPE_BANK_TRANSF
   End If
   
   If optIncrease.value = True = True Then
      If optSeqNo1 = True Then
          sInsSeqNo = INS_SEQ_NO_1
      ElseIf optSeqNo2.value = True = True Then
          sInsSeqNo = INS_SEQ_NO_2
      End If
   Else
      sInsSeqNo = ""
   End If

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BOOK_BANK_ID", sBookBankID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TRANS_DATE", DateDMY2YMD(mskTransDate.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TRANS_TYPE", sTransType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "MONEY_TYPE", sMoneyType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "INS_SEQ_NO", sInsSeqNo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CHEQUE_ID", sCheque_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "A2_CHEQUE_ID", sA2_Cheque_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RCP_ID", sReceiptId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CHEQUE_NO", sChequeNO) Then GoTo BEFORE_EXIT
   If sMoneyType = MONEY_TYPE_CASH Or sMoneyType = MONEY_TYPE_BANK_TRANSF Then
      If Not SASDAddVar(gSaSc, pSASD, "TRANS_AMT", UnFormat_Number(Trim$(txtCashAmt.Text))) Then GoTo BEFORE_EXIT
   ElseIf sMoneyType = MONEY_TYPE_CHEQUE Then
      If Not SASDAddVar(gSaSc, pSASD, "TRANS_AMT", UnFormat_Number(Trim$(txtChequeAmt.Text))) Then GoTo BEFORE_EXIT
   End If

   If sMoneyType = MONEY_TYPE_CASH Or sMoneyType = MONEY_TYPE_BANK_TRANSF Then
      If Not SASDAddVar(gSaSc, pSASD, "REMARK", Trim$(txtCashRemark.Text)) Then GoTo BEFORE_EXIT
   ElseIf sMoneyType = MONEY_TYPE_CHEQUE Then
      If Not SASDAddVar(gSaSc, pSASD, "REMARK", Trim$(txtRemark.Text)) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "CASHED_DATE", DateDMY2YMD(MskTranChequeDate.Text)) Then GoTo BEFORE_EXIT
   End If

   If sTransType = TRANS_TYPE_BANK_TRANSF Then
      If Not SASDAddVar(gSaSc, pSASD, "BANK_TRANSF_TYPE", sBankTransfType) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "RV_BANK_TRANSF_ID", sRVBankTransfId) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "BORROW_ID", sBorrowId) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "REF_DOC_NO", sRefDocNo) Then GoTo BEFORE_EXIT
   End If

   If Not SASDAddVar(gSaSc, pSASD, "USER_NAME", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "USER_FULLNAME", "") Then GoTo BEFORE_EXIT
   If Not mClsJr.AddVar_InsAcc(pSASD) Then GoTo BEFORE_EXIT
   If Not modUtil.CallService(gSaSc, "A3_InsBankTrans", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT

   sBankTransID = SASDGetValue(gSaSc, rcode, "BANK_TRANS_ID")

   SaveData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "SaveData")
   Err.Raise gErrhandler.LastErrNo, "SaveData", gErrhandler.LastErrMsg
End Function

Private Function DeleteData() As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim Rowcount As Long
   Dim sData As String
   Dim pData() As String
   Dim i As Long
   Dim pCode As String
   Dim pMsg As String
   Dim cls As clsPipeData
   Dim sflag As String
   
   DeleteData = False
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "BANK_TRANS_ID", sBankTransID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", sOrgId) Then GoTo BEFORE_EXIT
   If optCheque.value Then
       If Not SASDAddVar(gSaSc, pSASD, "CHEQUE_NO", Trim$(txtChequeNo.Text)) Then GoTo BEFORE_EXIT
   End If

   If Not modUtil.CallService(gSaSc, "A3_DelBankTrans", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_Delete(gSaSc, rcode) Then GoTo BEFORE_EXIT

   DeleteData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "deleteData")
   Err.Raise gErrhandler.LastErrNo, "deleteData", gErrhandler.LastErrMsg
End Function

Private Function LoadComboData(Optional isShowMsg As Boolean = True, Optional mBookBankType As String = "") As Boolean
On Error GoTo ErrHandle

   LoadComboData = False
   Call LoadCboBookBank(cboBookBank, mCArray_BookBank, "", sOrgId, True, isShowMsg, , , , mBookBankType)
   sBookBankID = mCArray_BookBank(cboBookBank.listindex + 1, COL_BOOK_BANK.BOOK_BANK_ID)
   sBookBankType = mCArray_BookBank(cboBookBank.listindex + 1, COL_BOOK_BANK.BOOK_BANK_TYPE)

   LoadComboData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub DoExit()
On Error GoTo ErrHandle

   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   Err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set frmACCS309 = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SetButton(iMode As Enum_ScrMode)
   Call SetMode(Me, iMode)
End Sub

Private Function LoadGetBankTrans() As Boolean
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim pData() As String
Dim retCode As String
Dim i As Long
Dim pCode As String
Dim pMsg As String
Dim cls As clsPipeData
Dim sCashedDate As String

   LoadGetBankTrans = False
   sMode = True

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "BANK_TRANS_ID", sBankTransID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT

   If Not modUtil.CallService(gSaSc, "A3_GetBankTrans", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   
   sMoneyType = SASDGetValue(gSaSc, rcode, "MONEY_TYPE")
   sTransType = SASDGetValue(gSaSc, rcode, "TRANS_TYPE")
   sInsSeqNo = SASDGetValue(gSaSc, rcode, "INS_SEQ_NO")

   If sMoneyType = MONEY_TYPE_CASH Then
      optCheque.value = False

      FrameCheque.Visible = False
      optCash.value = True
      FrameCash.Visible = True
   ElseIf sMoneyType = MONEY_TYPE_CHEQUE Then
      optCash.value = False
      FrameCash.Visible = False
      optCheque.value = True
      FrameCheque.Visible = True
      sCashedDate = ThaiDate(SASDGetValue(gSaSc, rcode, "CASHED_DATE"))
      If sCashedDate <> "" Then
         MskTranChequeDate.Text = sCashedDate
      Else
         MskTranChequeDate.Text = gConstMskDate
      End If
   ElseIf sMoneyType = MONEY_TYPE_BANK_TRANSF Then
      optCash.value = False
      optCheque.value = False

      optCash.Enabled = False
      optCheque.Enabled = False

      FrameCheque.Visible = False
      FrameCash.Visible = True
   End If

   If sTransType = TRANS_TYPE_DEPOSIT Then
      optDeposite.value = True
   ElseIf sTransType = TRANS_TYPE_INCREASE Then
      optIncrease.value = True
   ElseIf sTransType = TRANS_TYPE_WITHDRAW Then
      optWithdraw.value = True
   ElseIf sTransType = TRANS_TYPE_BANK_TRANSF Then
      optBankTransf.value = True
   End If
     
  If sInsSeqNo = INS_SEQ_NO_1 Then
      optSeqNo1.value = True
  ElseIf sInsSeqNo = INS_SEQ_NO_2 Then
      optSeqNo2.value = True
  Else
      optSeqNo1.value = False
      optSeqNo2.value = False
  End If
  
   sBankTransID = SASDGetValue(gSaSc, rcode, "BANK_TRANS_ID")
   sOrgId = SASDGetValue(gSaSc, rcode, "ORG_ID")
   sBookBankNo = SASDGetValue(gSaSc, rcode, "BOOK_BANK_NO")
   sBookBankName = SASDGetValue(gSaSc, rcode, "BOOK_BANK_NAME")
   mskTransDate.Text = ThaiDate(SASDGetValue(gSaSc, rcode, "TRANS_DATE"))
   sCheque_ID = SASDGetValue(gSaSc, rcode, "CHEQUE_ID")
   sA2_Cheque_ID = SASDGetValue(gSaSc, rcode, "A2_CHEQUE_ID")
   sChequeNO = SASDGetValue(gSaSc, rcode, "CHEQUE_NO")
   sChequeDate = UserDateToThai(SASDGetValue(gSaSc, rcode, "CHEQUE_DATE"))
   sBankName = SASDGetValue(gSaSc, rcode, "CQ_BANK_NAME_TH")
   sBranchName = SASDGetValue(gSaSc, rcode, "CQ_BRANCH_NAME")
   sPayee = SASDGetValue(gSaSc, rcode, "CQ_PAYER")
   sTransAmt = Format_Money(SASDGetValue(gSaSc, rcode, "TRANS_AMT"))
   sComment = SASDGetValue(gSaSc, rcode, "REMARK")
   sCreateUser = SASDGetValue(gSaSc, rcode, "CREATE_USER")
   sCreateDateTime = ThaiDate(SASDGetValue(gSaSc, rcode, "CREATE_DATETIME"))
   sUpdateUser = SASDGetValue(gSaSc, rcode, "UPDATE_USER")
   sUpdateDateTime = ThaiDate(SASDGetValue(gSaSc, rcode, "UPDATE_DATETIME"))
   sBookBankID = SASDGetValue(gSaSc, rcode, "BOOK_BANK_ID")
   sReceiptNo = SASDGetValue(gSaSc, rcode, "RCP_NO")
   sReceiptId = SASDGetValue(gSaSc, rcode, "RCP_ID")

   sBankTransfType = SASDGetValue(gSaSc, rcode, "BANK_TRANSF_TYPE")
   sRVBankTransfId = SASDGetValue(gSaSc, rcode, "RV_BANK_TRANSF_ID")
   sBorrowId = SASDGetValue(gSaSc, rcode, "BORROW_ID")
   sRefDocNo = SASDGetValue(gSaSc, rcode, "BANK_TRANSF_REF_DOC_NO")

   Call SetText
   If Len(sReceiptNo) <> 0 And optIncrease.value <> True Then
      chkReceipt.value = 1
   End If

   If optBankTransf.value Then
      txtRefNo.Text = sRefDocNo
      If cboRefNoType.ListCount <> 0 Then
         If gUser.IsOrgCenter Then
            If sRVBankTransfId <> "" Then
               cboRefNoType.listindex = IDX_BANK_TRANSF_REF_NO_TYPE_RECEIPT
            End If
   
            If sBorrowId <> "" Then
               cboRefNoType.listindex = IDX_BANK_TRANSF_REF_NO_TYPE_BORROW
            End If
         Else
            If sBorrowId <> "" Then
               cboRefNoType.listindex = IDX_BANK_TRANSF_REF_NO_TYPE_BORROW
            End If
         End If
      End If
   Else
      cboRefNoType.listindex = -1
   End If

   If Not sUpdate Then
      For i = 0 To cboBookBank.ListCount - 1
         If sBookBankID = mCArray_BookBank(i + 1, COL_BOOK_BANK.BOOK_BANK_ID) Then
            cboBookBank.listindex = i
            Exit For
         End If
      Next i
   End If

   If sBankTransID <> "" Then
      cmdDetailAccount.Visible = True
      cmdDetailAccount.Enabled = True
   Else
      cmdDetailAccount.Visible = False
      cmdDetailAccount.Enabled = False
   End If
      
   LoadGetBankTrans = True
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadGetBankTrans")
   Err.Raise gErrhandler.LastErrNo, "LoadGetBankTrans", gErrhandler.LastErrMsg

End Function

Private Function GetInsertDetail() As Boolean
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim pData() As String
Dim retCode As String
Dim i As Long
Dim pCode As String
Dim pMsg As String
Dim cls As clsPipeData

   GetInsertDetail = False

   If optDeposite.value = True Then
      sTransType = TRANS_TYPE_DEPOSIT
   ElseIf optIncrease.value = True Then
       sTransType = TRANS_TYPE_INCREASE
   ElseIf optWithdraw.value = True Then
      sTransType = TRANS_TYPE_WITHDRAW
   ElseIf optBankTransf.value = True Then
      sTransType = TRANS_TYPE_BANK_TRANSF
   End If
   
   If optIncrease.value = True Then
      If optSeqNo1 = True Then
          sInsSeqNo = INS_SEQ_NO_1
      ElseIf optSeqNo2 = True Then
          sInsSeqNo = INS_SEQ_NO_2
      End If
   Else
      sInsSeqNo = ""
   End If

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BOOK_BANK_ID", sBookBankID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TRANS_DATE", DateDMY2YMD(mskTransDate.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TRANS_TYPE", sTransType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "INS_SEQ_NO", sInsSeqNo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "MONEY_TYPE", sMoneyType) Then GoTo BEFORE_EXIT
   If sMoneyType = MONEY_TYPE_CHEQUE Then
      If Not SASDAddVar(gSaSc, pSASD, "CHEQUE_ID", sCheque_ID) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "A2_CHEQUE_ID", sA2_Cheque_ID) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "CASHED_DATE", DateDMY2YMD(MskTranChequeDate.Text)) Then GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, pSASD, "RCP_ID", sReceiptId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BANK_TRANSF_TYPE", sBankTransfType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RV_BANK_TRANSF_ID", sRVBankTransfId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BORROW_ID", sBorrowId) Then GoTo BEFORE_EXIT

   If Not modUtil.CallService(gSaSc, "A3_LstBankTransForJournal", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   Rowcount = val(SASDGetValue(gSaSc, rcode, row_count))
   mBudgetYear = SASDGetValue(gSaSc, rcode, "BUDGET_YEAR")
   Set cls = New clsPipeData
   Call cls.Init(gSaSc, columnpipe, Rowcount, COL.count, rcode)
   Call cls.SetValue(COL.C_ACC_ID, "ACC_ID")
   Call cls.SetValue(COL.C_JR_FLAG, "JR_FLAG")
   Call cls.SetValue(COL.C_JR_DESC, "JOURNAL_DESC")
   Call cls.SetValue(COL.C_EF_TYPE, "EF_TYPE")
   Call mCArray.Init(COL.count)
   mCArray.Clear
   For i = 0 To Rowcount - 1
      ReDim pData(COL.count) As String
      pData(COL.C_ACC_ID) = cls.GetValue(COL.C_ACC_ID)
      pData(COL.C_JR_FLAG) = cls.GetValue(COL.C_JR_FLAG)
      pData(COL.C_JR_DESC) = cls.GetValue(COL.C_JR_DESC)
      pData(COL.C_EF_TYPE) = cls.GetValue(COL.C_EF_TYPE)
      mCArray.Add pData
   Next i


   GetInsertDetail = True
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetInsertDetail")
   Err.Raise gErrhandler.LastErrNo, "GetInsertDetail", gErrhandler.LastErrMsg

End Function

Private Sub SetLockUI(pOptData As Boolean, pTxtData As Boolean)
   txtCashAmt.Enabled = pTxtData
   txtCashRemark.Enabled = pTxtData
   txtRemark.Enabled = pTxtData
   optCash.Enabled = pOptData
   optCheque.Enabled = pOptData
   txtChequeNo.Enabled = pOptData
   CmdFindCheque.Enabled = pOptData
   If sAdd Then
      optDeposite.Enabled = True
      optIncrease.Enabled = True
      optWithdraw.Enabled = True
      optBankTransf.Enabled = True And mHavePermissionBankTransf
      mskTransDate.Enabled = True
      cmdCalen.Enabled = True
      MskTranChequeDate.Enabled = True
      cmdTranChequeDate.Enabled = True
      chkReceipt.Enabled = optDeposite.value
      txtReceiptNo.Enabled = chkReceipt.value
      cmdReceipt.Enabled = chkReceipt.value
      If optIncrease.value = True Then
         fraInsSeqNo.Visible = True
         fraInsSeqNo.Enabled = False
         labDeposit.Visible = True
         txtDepositRcp.Visible = True
         cmdDeposit.Visible = True
'         optSeqNo1.Enabled = optIncrease.value
'         optSeqNo2.Enabled = optIncrease.value
      Else
         fraInsSeqNo.Visible = False
         labDeposit.Visible = False
         txtDepositRcp.Visible = False
         cmdDeposit.Visible = False
'         optSeqNo1.Enabled = False
'         optSeqNo2.Enabled = False
      End If

      If optBankTransf.value = True Then
         lblRefNoType.Visible = True
         cboRefNoType.Visible = True
         lblRefNo.Visible = True
         txtRefNo.Visible = True
         cmdRefNo.Visible = True
      Else
         lblRefNoType.Visible = False
         cboRefNoType.Visible = False
         lblRefNo.Visible = False
         txtRefNo.Visible = False
         cmdRefNo.Visible = False
      End If
   Else
      optDeposite.Enabled = pOptData
      optIncrease.Enabled = pOptData
      optWithdraw.Enabled = pOptData
      optBankTransf.Enabled = pOptData And mHavePermissionBankTransf

      mskTransDate.Enabled = False
      cmdCalen.Enabled = False
      MskTranChequeDate.Enabled = False
      cmdTranChequeDate.Enabled = False
      chkReceipt.Enabled = pOptData

      If optIncrease.value = True Then
         fraInsSeqNo.Visible = True
         labDeposit.Visible = True
         txtDepositRcp.Visible = True
         cmdDeposit.Visible = True
         cmdDeposit.Enabled = False
         fraInsSeqNo.Enabled = False
'         optSeqNo1.Enabled = False
'         optSeqNo2.Enabled = False
      Else
         fraInsSeqNo.Visible = False
         labDeposit.Visible = False
         txtDepositRcp.Visible = False
         cmdDeposit.Visible = False
'         optSeqNo1.Enabled = False
'         optSeqNo2.Enabled = False
      End If

      If optBankTransf.value = True Then
         lblRefNoType.Visible = True
         cboRefNoType.Visible = True
         lblRefNo.Visible = True
         txtRefNo.Visible = True
         cmdRefNo.Visible = True
         cboRefNoType.Enabled = False
         cmdRefNo.Enabled = False
      Else
         lblRefNoType.Visible = False
         cboRefNoType.Visible = False
         lblRefNo.Visible = False
         txtRefNo.Visible = False
         cmdRefNo.Visible = False
      End If

      txtReceiptNo.Enabled = False
      cmdReceipt.Enabled = False
   End If
End Sub

Private Sub SetCanEditCash(pValue As Boolean)
   txtCashAmt.Enabled = pValue
   txtCashRemark.Enabled = pValue
End Sub

Private Sub SetCanEditCheque(pValue As Boolean)
   txtChequeNo.Enabled = pValue
   CmdFindCheque.Enabled = pValue
   txtRemark.Enabled = pValue
End Sub

Private Function GetCheque() As Boolean
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim pData() As String
Dim retCode As String
Dim i As Long
Dim pCode As String
Dim pMsg As String
Dim cls As clsPipeData

   GetCheque = False

   FrameCheque.Visible = True
   FrameCash.Visible = False


   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CHEQUE_NO", Trim$(txtChequeNo.Text)) Then GoTo BEFORE_EXIT

   If Len(sCheque_ID) > 0 Then
      If Not SASDAddVar(gSaSc, pSASD, "CHEQUE_ID", sCheque_ID) Then GoTo BEFORE_EXIT
   End If
   If Len(sA2_Cheque_ID) > 0 Then
      If Not SASDAddVar(gSaSc, pSASD, "A2_CHEQUE_ID", sA2_Cheque_ID) Then GoTo BEFORE_EXIT
   End If

   If Not modUtil.CallService(gSaSc, "A3_GetChequeForBankTrans", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT


   sCheque_ID = SASDGetValue(gSaSc, rcode, "CHEQUE_ID")
   sA2_Cheque_ID = SASDGetValue(gSaSc, rcode, "A2_CHEQUE_ID")
   sChequeDate = ThaiDate(SASDGetValue(gSaSc, rcode, "CHEQUE_DATE"))
   sChequeNO = SASDGetValue(gSaSc, rcode, "CHEQUE_NO")
   sPayee = SASDGetValue(gSaSc, rcode, "PAYEE")
   sChequeAmt = Format_Money(SASDGetValue(gSaSc, rcode, "CHEQUE_AMT"))
   sBankName = SASDGetValue(gSaSc, rcode, "BANK_NAME")
   sBranchName = SASDGetValue(gSaSc, rcode, "BRANCH_NAME")
   sBookBankType = SASDGetValue(gSaSc, rcode, "BOOK_BANK_TYPE")
   sTransAmt = sChequeAmt
   Call SetText
   Call SetBookBank


   GetCheque = True
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "getCheque")
   Err.Raise gErrhandler.LastErrNo, "getCheque", gErrhandler.LastErrMsg

End Function

Private Sub SetText()
   txtChequeDate.Text = sChequeDate
   txtChequeAmt.Text = sTransAmt
   txtBank.Text = sBankName
   txtBranch.Text = sBranchName
   txtPayee.Text = sPayee
   txtCashAmt.Text = sTransAmt
   txtRemark.Text = sComment
   txtCashRemark.Text = sComment
   txtCreateUser.Text = sCreateUser
   txtCreateDate.Text = sCreateDateTime
   txtUpdateUser.Text = sUpdateUser
   txtUpdateDate.Text = sUpdateDateTime
   txtChequeNo.Text = sChequeNO
   
   If optIncrease.value = True Then
      txtDepositRcp.Text = sReceiptNo
      txtReceiptNo.Text = ""
   Else
      txtDepositRcp.Text = ""
      txtReceiptNo.Text = sReceiptNo
   End If
      
End Sub

Private Sub mskTransDate_GotFocus()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call SetHighLightMaskEdBox(mskTransDate)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskTransDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub optCash_Click()
   Call SetMoneyType(MONEY_TYPE_CASH)
   Call SetCanEditCash(True)
   lblDate.FontUnderline = True
   lblDate.Caption = "วันที่ฝาก/ถอน"
   lblTranChequeDate.Visible = False
   MskTranChequeDate.Visible = False
   cmdTranChequeDate.Visible = False
   MskTranChequeDate.Text = gConstMskDate
End Sub

Private Sub optCheque_Click()
   Call SetMoneyType(MONEY_TYPE_CHEQUE)
   Call SetCanEditCheque(True)
   lblDate.FontUnderline = False
   lblDate.Caption = "วันที่นำฝาก"
   lblTranChequeDate.Visible = True
   MskTranChequeDate.Visible = True
   cmdTranChequeDate.Visible = True
End Sub

Private Sub optDeposite_Click()
   Call SetReceipt(optDeposite.value, False)
   Call SetIncrease(False, False)
   Call SetMoneyType(MONEY_TYPE_CASH)
   Call SetBankTransf(False, False)
   Call SetCanEditCash(True)
   lblDate.Caption = "วันที่ฝาก/ถอน"
End Sub

Private Sub optIncrease_Click()
   Call SetMoneyType(MONEY_TYPE_CASH, True)
   Call SetReceipt(False, False)
   Call SetIncrease(optIncrease.value, False)
   Call SetBankTransf(False, False)
   Call SetCanEditCash(True)
   optCheque.Enabled = False
End Sub

Private Sub optWithdraw_Click()
   Call SetMoneyType(MONEY_TYPE_CASH, True)
   Call SetReceipt(False, False)
   Call SetIncrease(False, False)
   Call SetBankTransf(False, False)
   Call SetCanEditCash(True)
   optCheque.Enabled = False
End Sub

Private Sub optBankTransf_Click()
   Call SetMoneyType(MONEY_TYPE_CASH, True, True)
   lblDate.FontUnderline = True
   lblDate.Caption = "วันที่โอนเงิน"
   lblTranChequeDate.Visible = False
   MskTranChequeDate.Visible = False

   Call SetReceipt(False, False)
   Call SetIncrease(False, False)
   Call SetBankTransf(True, False)
   Call SetCanEditCash(False)
   optCash.Enabled = False
   optCheque.Enabled = False
End Sub

Private Sub SetIncrease(pEnable As Boolean, pValue As Boolean)
   Call SetBankTransf(False, False)
   fraInsSeqNo.Visible = pEnable
   fraInsSeqNo.Enabled = pEnable
   labDeposit.Visible = pEnable
   txtDepositRcp.Visible = pEnable
   cmdDeposit.Visible = pEnable
   cmdDeposit.Enabled = pEnable
         
'   optSeqNo1.Enabled = pEnable
'   optSeqNo2.Enabled = pEnable
   
'   If sInsSeqNo = "" And pEnable Then
'      optSeqNo1.value = True
'      optSeqNo2.value = False
'   End If
   
   If pValue Then
'      labSeqNo.ForeColor = &H80000012
      Call SetLockUI(False, False)
   Else
'      labSeqNo.ForeColor = &HFF0000
      Call SetLockUI(True, Not pValue)
   End If

End Sub

Private Sub SetReceipt(pEnable As Boolean, pValue As Boolean)
   chkReceipt.Enabled = pEnable
   chkReceipt.value = IIf(pValue, 1, 0)
   txtReceiptNo.Enabled = pValue
   If Not pValue Then txtReceiptNo.Text = "": sReceiptNo = ""
   cmdReceipt.Enabled = pValue
   If pValue Then
      Call SetLockUI(False, False)
   Else
      Call SetLockUI(True, Not pValue)
   End If
End Sub

Private Sub SetBankTransf(pEnable As Boolean, pValue As Boolean)
   cboRefNoType.Enabled = pEnable
   If Not pValue Then
      cboRefNoType.listindex = -1
      txtRefNo.Text = ""
      sRefDocNo = ""
      sRefDocDate = ""
      cmdRefNo.Enabled = False
   End If

   If pValue Then
      Call SetLockUI(False, False)
   Else
      Call SetLockUI(True, Not pValue)
   End If
End Sub

Private Sub SetMoneyType(pMoneyType As String, Optional pCashOnly As Boolean = False, Optional pBankTransf As Boolean = False)
   sMoneyType = pMoneyType
'   If pCashOnly Then
'      optCash.value = True
'      optCheque.Enabled = False
'   Else
'      optCheque.Enabled = True
'   End If

   If pBankTransf Then
      optCash.value = False
      optCheque.value = False
      optCash.Enabled = False
      optCheque.Enabled = False
   ElseIf pCashOnly Then
      optCash.value = True
      optCheque.Enabled = False
   Else
      optCheque.Enabled = True
   End If

   If pMoneyType = MONEY_TYPE_CASH Then
      ClearCashText
      ClearChequeText
      FrameCash.Visible = True
      FrameCheque.Visible = False
   ElseIf pMoneyType = MONEY_TYPE_CHEQUE Then
      ClearCashText
      ClearChequeText
      FrameCash.Visible = False
      FrameCheque.Visible = True
   End If
End Sub


Private Sub ClearText()
      sTransAmt = ""
      mskTransDate.Text = gConstMskDate
      sChequeNO = ""
      sChequeDate = ""
      sPayee = ""
      sChequeAmt = ""
      sBankName = ""
      sBranchName = ""
      sComment = ""
      sCreateDateTime = ""
      sCreateUser = ""
      sUpdateDateTime = ""
      sUpdateUser = ""
      sA2_Cheque_ID = ""
      sCheque_ID = ""
      sReceiptNo = ""
      sReceiptId = ""
      sInsSeqNo = ""

      sRefNoType = ""
      sBankTransfType = ""
      sRVBankTransfId = ""
      sBorrowId = ""

      Call SetText
End Sub

Private Sub ClearTextCashAndCheque()
   ClearCashText
   ClearChequeText
End Sub

Private Sub ClearChequeText()
   sTransAmt = ""
   sChequeDate = ""
   sPayee = ""
   sChequeAmt = ""
   sBankName = ""
   sBranchName = ""
   sA2_Cheque_ID = ""
   sCheque_ID = ""
   txtChequeDate.Text = sChequeDate
   txtPayee.Text = sPayee
   txtChequeAmt.Text = sTransAmt
   txtBank.Text = ""
   txtBranch.Text = ""
   txtChequeNo.Text = sChequeNO
End Sub

Private Sub ClearCashText()
   sTransAmt = ""
   sChequeNO = ""
   txtCashAmt.Text = ""
   txtCashRemark.Text = ""
End Sub

Private Sub ClearBankTransfText()
   sRefNoType = ""
   sBankTransfType = ""
   sRVBankTransfId = ""
   sBorrowId = ""
   sRefDocNo = ""
   sRefDocDate = ""
   txtRefNo.Text = ""
   ClearCashText
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

   ValidateData = False

   If Not AccValidate_Org_Ex(mskOrg, txtOrg, lblOrg.Caption, True) Then
      mLock.UnlockUI
      If mskOrg.Visible And mskOrg.Enabled Then mskOrg.SetFocus
      GoTo BEFORE_EXIT
   End If

   If cboBookBank.listindex < 1 Then
      Call GetResMsg(0, GetMsg(Reguire_OptionButton, lblBookBank.Caption, ""), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboBookBank.Visible And cboBookBank.Enabled Then cboBookBank.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not AccValidate_Date(mskTransDate.Text, lblDate.Caption, True, True) Then
      mLock.UnlockUI
      If mskTransDate.Visible And mskTransDate.Enabled Then mskTransDate.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If optCheque.value Then
      If Not AccValidate_Date(MskTranChequeDate.Text, lblTranChequeDate.Caption, True, True) Then
         mLock.UnlockUI
         If MskTranChequeDate.Visible And MskTranChequeDate.Enabled Then MskTranChequeDate.SetFocus
         GoTo BEFORE_EXIT
      End If
      
      If Not AccValidate_Date_Compare(MskTranChequeDate.Text, mskTransDate.Text, "วันที่เงินเข้าบัญชี", lblDate.Caption, DATECMP_LESSER) Then
         mLock.UnlockUI
         If MskTranChequeDate.Enabled Then
            MskTranChequeDate.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not AccValidate_Date_Compare(mskTransDate.Text, txtChequeDate.Text, "วันที่นำฝาก/ถอนเงิน", "วันที่เช็ค", DATECMP_LESSER) Then
      mLock.UnlockUI
      If mskTransDate.Enabled Then
         mskTransDate.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

   If sReceiptDate <> "" Then
      If Not AccValidate_Date_Compare(mskTransDate.Text, sReceiptDate, "วันที่นำฝาก/ถอนเงิน", "วันที่รับชำระ", DATECMP_LESSER) Then
         mLock.UnlockUI
         If mskTransDate.Enabled Then
            mskTransDate.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If

   If (optCash.value = False And optCheque.value = False) And optBankTransf.value = False Then
      Call GetResMsg(0, GetMsg(Missing_Data, lvlMoneyType.Caption, "โปรดระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If optCash.Visible And optCash.Enabled Then optCash.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Trim$(txtCashAmt.Text) = "" And optCash.value = True Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblCash.Caption, "โปรดระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtCashAmt.Visible And txtCashAmt.Enabled Then txtCashAmt.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Trim$(txtChequeNo.Text) = "" And optCheque.value = True Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblChequeNO.Caption, "โปรดระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtChequeNo.Visible And txtChequeNo.Enabled Then txtChequeNo.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If optIncrease.value = True Then
      If Trim$(txtDepositRcp.Text) = "" Then
         Call GetResMsg(0, GetMsg(Reguire_OptionButton, labDeposit.Caption, ""), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If cmdDeposit.Visible And cmdDeposit.Enabled Then cmdDeposit.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If

   If optBankTransf.value Then
      If cboRefNoType.listindex = -1 And cboRefNoType.Text <> "" Then
         Call GetResMsg(0, GetMsg(Reguire_OptionButton, lblRefNoType.Caption, ""), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If cboRefNoType.Visible And cboRefNoType.Enabled Then cboRefNoType.SetFocus
         GoTo BEFORE_EXIT
      End If

      If Trim$(txtRefNo.Text) = "" Then
         Call GetResMsg(0, GetMsg(Reguire_OptionButton, lblRefNo.Caption, ""), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If cmdRefNo.Visible And cmdRefNo.Enabled Then cmdRefNo.SetFocus
         GoTo BEFORE_EXIT
      End If

      If sRefDocDate <> "" Then
         If Not AccValidate_Date_Compare(mskTransDate.Text, sRefDocDate, "วันที่โอนเงิน", IIf(sRVBankTransfId <> "", "วันที่ใบเสร็จรับเงิน", "วันที่สัญญาเงินยืมทดรองจ่าย"), DATECMP_LESSER) Then
            mLock.UnlockUI
            If mskTransDate.Enabled Then
               mskTransDate.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
      End If
   End If

'  ภูมิภาคไม่มีสิทธิ์ถอนเงินสดออกจากบัญชีเงินฝากคลังจังหวัด
   If gUser.ORG_CENTER = "N" And optWithdraw.value = True And sBookBankType = "T" Then
      Call GetResMsg(0, GetMsg(Invalid_Data, lblBookBank.Caption, " ไม่สามารถถอนเงินสดออกจากบัญชีเงินฝากคลังจังหวัดได้ "), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboBookBank.Visible And cboBookBank.Enabled Then cboBookBank.SetFocus
      GoTo BEFORE_EXIT
  End If
  
   ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub SetBookBank()
On Error GoTo ErrHandle
   Dim i As Integer
   If chkReceipt.value = CHK_TRUE Then
      For i = 1 To mCArray_BookBank.ItemCount
         If mCArray_BookBank(i, COL_BOOK_BANK.BOOK_BANK_TYPE) = IIf(gUser.ORG_CENTER = "Y", BOOK_BANK_TYPE_E, BOOK_BANK_TYPE_T) Then
            cboBookBank.listindex = i - 1
         End If
      Next i
   Else
'  แก้ไขล่าสุด ไม่มีบังคับเลือก สมุดบัญชี หากฝากด้วยเช็ค ...
'      If optCash = False And sBookBankType <> "" Then ' ฝากเช็ค
''         For i = 1 To mCArray_BookBank.ItemCount
''            If mCArray_BookBank(i, COL_BOOK_BANK.BOOK_BANK_TYPE) = sBookBankType Then
''               'cboBookBank.listindex = i - 1
''            End If
''         Next i
'      End If
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetBookBank")
   Err.Raise gErrhandler.LastErrNo, "SetBookBank", gErrhandler.LastErrMsg
End Sub

Private Sub txtChequeNo_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   sChequeNO = txtChequeNo.Text
'   If Not sUpdate Or Not sAdd Then
'      GoTo BEFORE_EXIT
'   End If

   If sA2_Cheque_ID <> "" Or sCheque_ID <> "" Then
      ClearChequeText
   End If
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtChequeNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtChequeNo_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   
   If Not AccValidate_Lengh(txtChequeNo.Text, lblChequeNO.Caption, 1, 10, True, False) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not GetCheque Then
      GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtChequeNo_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtReceiptNo_Change()
   If sAdd Then
      ClearTextCashAndCheque
      sReceiptId = ""
   End If
End Sub

Private Sub txtReceiptNo_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   
   If Not AccValidate_Lengh(txtReceiptNo.Text, "ใบเสร็จเลขที่", 1, 20, True, True) Then
      mLock.UnlockUI
      If txtReceiptNo.Enabled Then
         txtReceiptNo.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not GetReceipt Then
      GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtReceiptNo_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
